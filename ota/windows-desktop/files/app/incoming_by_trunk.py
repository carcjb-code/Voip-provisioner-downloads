# -*- coding: utf-8 -*-
"""Isolated inbound DID rules. Never modifies trunk endpoints or Issabel SQL."""
import base64
import json
import re
import shlex

REMOTE = r'''
import base64
import fcntl
import json
import os
import re
import shutil
import stat
import subprocess
import tempfile

PATH = '/etc/asterisk/extensions_custom.conf'
START = '; BEGIN VP INCOMING BY TRUNK V1'
END = '; END VP INCOMING BY TRUNK V1'
META = '; VP-INCOMING-DATA '
PREFIX = 'vp-entrada-troncal-'
FALLBACKS = ('from-trunk', 'from-pstn', 'from-pstn-toheader', 'from-pstn-e164-us')

def valid(value, pattern, error):
    value = str(value or '').strip()
    if not re.fullmatch(pattern, value):
        raise ValueError(error)
    return value

def trunk_id(value):
    return valid(value, r'(?:0|[1-9][0-9]{0,8})', 'Elegí una troncal con ID válido.')

def did_value(value):
    return valid(value, r'\+?[0-9]{1,24}', 'Ingresá el DID exacto como lo recibe Asterisk, con + si corresponde.')

def destination(value):
    return valid(value, r'(?:(?:ext-local|ext-group|ext-queues|timeconditions),[0-9]{1,12}|ivr-[0-9]{1,12},s),1',
                 'Elegí un interno, grupo, cola, IVR o condición horaria existente.')

def validate(config):
    if not isinstance(config, dict) or len(config) > 200:
        raise ValueError('El bloque administrado de entradas por troncal no es válido.')
    total = 0
    for tid, item in config.items():
        trunk_id(tid)
        if item['fallback'] not in FALLBACKS or not isinstance(item['rules'], dict):
            raise ValueError('Configuración de contexto entrante no válida.')
        for did, dest in item['rules'].items():
            did_value(did)
            destination(dest)
            total += 1
    if total > 2000:
        raise ValueError('Se alcanzó el máximo de 2000 reglas por troncal.')
    return config

def render(config):
    validate(config)
    lines = [START, META + json.dumps(config, sort_keys=True, separators=(',', ':'))]
    for tid, item in sorted(config.items(), key=lambda row: int(row[0])):
        lines.extend(['', '[' + PREFIX + tid + ']'])
        for did, dest in sorted(item['rules'].items()):
            lines.append('exten => ' + did + ',1,Goto(' + dest + ')')
        lines.append('include => ' + item['fallback'])
    return '\n'.join(lines + [END, ''])

def parse(text):
    pattern = re.compile(r'^' + re.escape(START) + r'[ \t]*$\n(.*?)^' +
                         re.escape(END) + r'[ \t]*$(?:\n|\Z)', re.M | re.S)
    matches = list(pattern.finditer(text))
    markers = sum(line.strip() in (START, END) for line in text.splitlines())
    if not markers:
        return {}, None
    if len(matches) != 1 or markers != 2:
        raise RuntimeError('El bloque administrado está duplicado o incompleto. No se hicieron cambios.')
    match = matches[0]
    header = match.group(1).split('\n', 1)[0]
    if not header.startswith(META):
        raise RuntimeError('No se reconoció el bloque administrado. No se hicieron cambios.')
    config = validate(json.loads(header[len(META):]))
    if match.group(0).rstrip('\n') != render(config).rstrip('\n'):
        raise RuntimeError('El bloque administrado fue editado fuera de la app. No se sobrescribió.')
    return config, match.span()

def ast(command):
    binary = shutil.which('asterisk') or '/usr/sbin/asterisk'
    r = subprocess.run([binary, '-rx', command], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                       timeout=12, universal_newlines=True)
    out = r.stdout + '\n' + r.stderr
    if r.returncode or re.search(r'Unable to connect|No such command|Could not reload', out, re.I):
        raise RuntimeError('Asterisk no confirmó la operación: ' + out.strip()[-300:])
    return out

def context_exists(ctx, shown):
    return bool(re.search(r"\[\s*Context\s+'" + re.escape(ctx) + r"'\s+created\b", shown))

def extension_exists(context, exten):
    shown = ast('dialplan show ' + exten + '@' + context)
    return context_exists(context, shown) and bool(re.search(
        r"^[ \t]*'" + re.escape(exten) + r"'[ \t]*=>[ \t]*(?:\[[^\]\n]*\][ \t]*)?1\.", shown, re.M))

def atomic_write(data, metadata):
    fd, name = tempfile.mkstemp(prefix='.vp-entrada-', dir=os.path.dirname(PATH))
    try:
        with os.fdopen(fd, 'wb') as f:
            f.write(data)
            f.flush()
            current = os.fstat(f.fileno())
            if (current.st_uid, current.st_gid) != (metadata.st_uid, metadata.st_gid):
                os.fchown(f.fileno(), metadata.st_uid, metadata.st_gid)
            os.fchmod(f.fileno(), stat.S_IMODE(metadata.st_mode))
            os.fsync(f.fileno())
        os.replace(name, PATH)
    finally:
        if os.path.exists(name):
            os.unlink(name)

def read_conf():
    if os.path.islink(PATH):
        raise RuntimeError('El archivo de dialplan es un enlace. No se modificó.')
    with open(PATH, 'rb') as f:
        metadata = os.fstat(f.fileno())
        if not stat.S_ISREG(metadata.st_mode):
            raise RuntimeError('El archivo de dialplan no es un archivo regular.')
        raw = f.read(4 * 1024 * 1024 + 1)
    if len(raw) > 4 * 1024 * 1024:
        raise RuntimeError('El archivo de dialplan supera el máximo admitido.')
    return raw, metadata

def apply(payload):
    op = payload.get('op')
    if op == 'list':
        raw, _ = read_conf()
        config, _ = parse(raw.decode('utf-8', 'surrogateescape').replace('\r\n', '\n'))
        return {'reglas': config}
    if op not in ('save', 'delete'):
        raise ValueError('Acción no válida.')
    tid = trunk_id(payload.get('troncal_id'))
    did = did_value(payload.get('did'))
    expected = str(payload.get('anterior') or '')
    ctx = PREFIX + tid
    lockfd = os.open(PATH + '.vp-entradas.lock', os.O_CREAT | os.O_RDWR | os.O_NOFOLLOW, 0o600)
    with os.fdopen(lockfd, 'r+') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        raw, meta = read_conf()
        newline = b'\r\n' if b'\r\n' in raw and b'\n' not in raw.replace(b'\r\n', b'') else b'\n'
        if b'\r\n' in raw and newline == b'\n':
            raise RuntimeError('El dialplan tiene saltos de línea mezclados; no se modificó.')
        text = raw.decode('utf-8', 'surrogateescape').replace('\r\n', '\n')
        config, span = parse(text)
        current = config.get(tid)
        found = (current or {}).get('rules', {}).get(did, '')
        if expected != found:
            raise ValueError('La regla cambió. Volvé a cargar la lista antes de guardar.')
        if op == 'save':
            fallback = str(payload.get('respaldo_contexto') or '')
            dest = destination(payload.get('destino'))
            if fallback not in FALLBACKS:
                raise ValueError('Elegí el contexto entrante original; no se permiten contextos internos.')
            if current and current['fallback'] != fallback:
                raise ValueError('Esta troncal ya tiene un contexto original guardado. No se cambió.')
            if not context_exists(fallback, ast('dialplan show ' + fallback)):
                raise ValueError('Asterisk no tiene cargado el contexto entrante original seleccionado.')
            if not current and context_exists(ctx, ast('dialplan show ' + ctx)):
                raise ValueError('Ya existe un contexto con ese nombre fuera del bloque administrado.')
            dst_ctx, dst_ext, _ = dest.split(',')
            if not extension_exists(dst_ctx, dst_ext):
                raise ValueError('No se encontró el destino exacto en el dialplan activo.')
            config.setdefault(tid, {'fallback': fallback, 'rules': {}})['rules'][did] = dest
        else:
            if not found:
                raise ValueError('La regla ya no existe.')
            del config[tid]['rules'][did]  # Keep its context so remaining calls still reach the original context.
        block = render(config)
        outside = text if span is None else text[:span[0]] + text[span[1]:]
        if re.search(r'^\s*\[\s*' + re.escape(ctx) + r'\s*\]', outside, re.M | re.I):
            raise ValueError('El contexto ya está definido en otra parte del archivo.')
        new = (text + ('\n' if text and not text.endswith('\n') else '') + block
               if span is None else text[:span[0]] + block + text[span[1]:])
        payload_bytes = new.encode('utf-8', 'surrogateescape').replace(b'\n', newline)
        if payload_bytes == raw:
            return {'reglas': config, 'contexto': ctx}
        fd, backup = tempfile.mkstemp(prefix='extensions_custom.conf.vp-entradas-', dir=os.path.dirname(PATH))
        with os.fdopen(fd, 'wb') as f:
            f.write(raw)
            f.flush()
            os.fsync(f.fileno())
        atomic_write(payload_bytes, meta)
        try:
            ast('dialplan reload')
            shown = ast('dialplan show ' + ctx)
            first = re.split(r"\[\s*Context\s+'", shown)[1:2]
            own = first[0] if first else ''
            if not own.startswith(ctx + "'") or not re.search(
                    r"Include\s*=>\s*'" + re.escape(config[tid]['fallback']) + r"'", own):
                raise RuntimeError('Asterisk no confirmó el contexto nuevo y su retorno al contexto original.')
            exact = re.search(r"^[ \t]*'" + re.escape(did) +
                              r"'[ \t]*=>[ \t]*(?:\[[^\]\n]*\][ \t]*)?1\.([^\n]*)", own, re.M)
            if op == 'save' and (not exact or not re.search(r'Goto\(' + re.escape(dest) + r'\)', exact.group(1))):
                raise RuntimeError('Asterisk no confirmó la regla exacta.')
            if op == 'delete' and exact:
                raise RuntimeError('Asterisk todavía muestra la regla que se quiso quitar.')
        except Exception as exc:
            try:
                atomic_write(raw, meta)
                ast('dialplan reload')
            except Exception:
                raise RuntimeError('No se pudo verificar la restauración automática. Revisá el respaldo: ' + backup)
            raise RuntimeError(str(exc) + ' Se restauró el archivo previo.')
        return {'reglas': config, 'contexto': ctx, 'respaldo': backup}

if __name__ == '__main__':
    import sys
    try:
        data = apply(json.loads(base64.b64decode(sys.argv[1]).decode('utf-8')))
        data['ok'] = True
    except Exception as exc:
        data = {'ok': False, 'mensaje': str(exc)[:650]}
    print('VP_INCOMING_TRUNK:' + base64.b64encode(json.dumps(data).encode('utf-8')).decode('ascii'))
'''

def run_for_profile(exec_command, perfil, payload):
    encoded = base64.b64encode(json.dumps(payload).encode('utf-8')).decode('ascii')
    source = base64.b64encode(REMOTE.encode('utf-8')).decode('ascii')
    runner = "import base64;exec(compile(base64.b64decode('%s'),'<vp-entrada-troncal>','exec'))" % source
    out, err, rc = exec_command(perfil, 'python3 -c ' + shlex.quote(runner) + ' ' + shlex.quote(encoded), timeout=65)
    match = re.search(r'VP_INCOMING_TRUNK:([A-Za-z0-9+/=]+)', str(out or ''))
    if rc or not match:
        raise RuntimeError('No se pudo consultar o aplicar la regla en el servidor seleccionado.')
    return json.loads(base64.b64decode(match.group(1)).decode('utf-8'))
