"""Read-only natural-language lookups for the Issabel Web pilot."""
import ipaddress
import re
import unicodedata

NUMBER = re.compile(r'\+?[0-9]{1,24}')
EXT = re.compile(r'[0-9]{1,12}')
COS = {'ext-local': 'Interno', 'ext-group': 'Grupo de timbrado', 'ext-queues': 'Cola',
       'timeconditions': 'Condición horaria', 'app-announcement': 'Anuncio',
       'app-blackhole': 'Finaliza la llamada'}
FORWARDS = (('CF', 'Incondicional'), ('CFB', 'Ocupado'), ('CFU', 'Sin respuesta / no disponible'))


class Unavailable(Exception):
    pass


# A dot ends a sentence unless another numeric group follows it.
TOKEN = r'(?:\([0-9]+\)|[0-9]+)'
PHONE = re.compile(r'(?<![\w+])(?:\+[ \t]*)?' + TOKEN +
                   r'(?:(?:[ \t]*[-.][ \t]*|[ \t]+|(?=\()|(?<=\)))' +
                   TOKEN + r')*(?![\w])')


def parse_selection(data):
    """Validate the explicit menu option without routing through phrase matching."""
    kind = data.get('tipo')
    if kind not in ('linea','lineas_interno','ficha','identidad','ip','desvio','archivo','vacantes','desconectados','servidores_interno','mac'):
        raise ValueError('Elegí un tipo de consulta del menú.')

    def clean(value, label, is_did=False, optional=False):
        if value is None:
            value = ''
        if not isinstance(value, str) or len(value) > 50:
            raise ValueError(label + ': ingresá un número válido.')
        value = value.strip()
        if not value and optional:
            return ''
        prefix = r'\+?' if is_did else ''
        if not re.fullmatch(prefix + r'[0-9 \t\u00a0\u202f().-]+', value):
            raise ValueError(label + ': ingresá un número, no una frase.')
        digits = re.sub(r'[^0-9]', '', value)
        cleaned = ('+' if value.startswith('+') else '') + digits
        if not (NUMBER if is_did else EXT).fullmatch(cleaned):
            raise ValueError(label + ': ingresá un número válido.')
        return cleaned

    if kind == 'mac':
        return kind, normalize_mac(data.get('mac'))
    if kind not in ('vacantes','desconectados'):
        return kind, clean(data.get('numero'), 'Número de línea' if kind == 'linea' else 'Interno',
                           is_did=kind == 'linea')
    first = clean(data.get('desde'), 'Desde', optional=True)
    last = clean(data.get('hasta'), 'Hasta', optional=True)
    if kind == 'desconectados':
        if not first and not last:
            return kind, None
        if first and not last:
            return kind, (first, first)
    if not first or not last:
        raise ValueError('Completá Desde y Hasta para buscar en un rango.')
    if len(first) != len(last) or int(first) > int(last) or int(last) - int(first) >= 1000:
        raise ValueError('Ingresá un rango ascendente de hasta 1.000 internos, con la misma cantidad de dígitos.')
    return kind, (first, last)


def parse_question(question):
    if not isinstance(question, str) or not 1 <= len(question.strip()) <= 150:
        raise ValueError('Escribí una pregunta de hasta 150 caracteres.')
    normalized = ''.join(c for c in unicodedata.normalize('NFD', question.lower())
                         if not unicodedata.combining(c))
    normalized = normalized.replace('\u00a0', ' ').replace('\u202f', ' ')
    if re.search(r'^\s*[¿¡]?\s*(?:cambia(?:me)?|modifica(?:me)?|borra(?:me)?|elimina(?:me)?|activa(?:me)?|desactiva(?:me)?)\b', normalized):
        raise ValueError('Este buscador es de solo lectura. No aplicó ningún cambio.')
    vacancy = bool(re.search(r'\b(?:vacantes?|libres?|sin asignar)\b', normalized))
    offline = bool(re.search(r'\b(?:desconectad\w*|offline|fuera de linea|sin registrar|no registrad\w*|no responde[n]?|no disponible[s]?)\b', normalized))
    if vacancy and offline:
        raise ValueError('Consultá por separado los posibles vacantes y los desconectados.')
    if vacancy or offline:
        values = re.findall(r'(?<![\w+])[0-9]+(?!\w)', normalized)
        match = re.search(r'(?<![\w+])([0-9]{1,12})\s*(?:-|–|—|a|al|hasta|y)\s*([0-9]{1,12})(?!\w)', normalized)
        if match and values == [match.group(1), match.group(2)]:
            lo, hi = values
            if len(lo) != len(hi) or int(lo) > int(hi) or int(hi) - int(lo) >= 1000:
                raise ValueError('Usá un rango de hasta 1.000 internos, de menor a mayor y con la misma cantidad de dígitos.')
            return ('vacantes' if vacancy else 'desconectados'), (lo, hi)
        if vacancy:
            if len(values) == 1 and EXT.fullmatch(values[0]):
                return 'vacantes', (values[0], values[0])
            raise ValueError('Indicá el rango. Ej.: «¿Qué internos vacantes hay del 57500 al 57599?»')
        if not values:
            return 'desconectados', None
        if len(values) == 1 and EXT.fullmatch(values[0]):
            return 'desconectados', (values[0], values[0])
        raise ValueError('Indicá un interno o un rango. Ej.: «¿Qué internos están desconectados del 57500 al 57599?»')
    matches = list(PHONE.finditer(normalized))
    if len(matches) != 1:
        raise ValueError('Indicá un solo interno o línea. Ej.: «¿Adónde va la línea 3988-8145?»')
    match = matches[0]
    written = match.group()
    groups = re.findall(r'[0-9]+', written)
    if re.search(r'[+\w]', normalized[match.end():match.end()+1]) or (
            re.fullmatch(r'(?:[0-9]{5}[ \t]+)+[0-9]{5}', written)):
        raise ValueError('Parece que hay más de un número. Probá una consulta por vez.')
    # Avoid accepting a partial serial like SIP57509A or a malformed international prefix.
    if normalized.count('+') != int(written.startswith('+')):
        raise ValueError('Poné el signo + al inicio del número o quitálo para buscar un interno.')
    number = ('+' if written.startswith('+') else '') + ''.join(groups)
    if not NUMBER.fullmatch(number):
        raise ValueError('El número es demasiado largo para una consulta.')
    has = lambda pattern: bool(re.search(r'\b(?:' + pattern + r')\b', normalized))
    internal = has(r'interno|extension|anexo')
    did = bool(re.search(r'\b(?:lineas?|dids?|numero entrante|numero de calle)\b',
                         re.sub(r'\ben[ \t]+linea\b', '', normalized)))
    ip = has(r'ip|direccion de red')
    if ip and re.fullmatch(r'(?:[0-9]{1,3}\.){3}[0-9]{1,3}', written):
        raise ValueError('Por ahora la IP se busca por número de interno, no al revés.')
    status = has(r'estado|registrad\w*|registro|conectad\w*|en linea|online|responde')
    forward = has(r'desvi\w*|reenv\w*|forward\w*|transferencia de llamadas')
    name = has(r'nombre|titular|a nombre de|quien|de quien')
    tech = has(r'tecnologia|pjsip|sip|protocolo')
    full = has(r'ficha|detalle|datos|resumen|todo|informacion|mostrame|mostrar')
    tftp = has(r'archivos?|tftp(?:boot)?|cfg|xml|plantilla|configuracion de aprovisionamiento')
    reverse = internal and has(r'lineas?|dids?|numeros entrantes') and has(
        r'apunt\w*|asign\w*|tiene|lleg\w*|entran|recib\w*')
    bare = not (normalized[:match.start()] + normalized[match.end():]).strip(' ¿?!.:\t')
    if tftp:
        if did and not internal:
            raise ValueError('Buscá el archivo TFTP por número de interno. Ej.: «Archivo del interno 57509».')
        kind = 'archivo'
    elif reverse:
        kind = 'lineas_interno'
    elif did:
        kind = 'linea'
    elif ip and forward:
        kind = 'ficha'
    elif ip or status:
        kind = 'ip'
    elif forward:
        kind = 'desvio'
    elif tech or (name and (internal or len(number) < 7)):
        kind = 'identidad'
    elif internal or ((bare or full) and len(number) < 7):
        kind = 'ficha'
    elif name or full or bare or has(r'destino|asigna\w*|ruta|ruteo|atiende|va|donde|deriva\w*'):
        kind = 'linea'
    else:
        raise ValueError('Probá con destino de línea, ficha, IP, desvíos o archivo TFTP de un interno.')
    if kind != 'linea' and not EXT.fullmatch(number):
        raise ValueError('Para consultar un interno, ingresá su número sin prefijo internacional.')
    # Do not silently reinterpret multiple unmarked internal numbers as one internal.
    if kind != 'linea' and len(groups) > 1 and sum(len(group) >= 3 for group in groups) > 1 and not re.search(r'[-().]', written):
        raise ValueError('Parece que escribiste dos internos. Consultá uno por vez.')
    return kind, number


def destination(value):
    raw = (value or '').strip()[:170]
    if not raw:
        return 'Sin destino configurado'
    context, sep, rest = raw.partition(',')
    extension = rest.partition(',')[0].strip()
    if not sep or not extension:
        return 'Destino personalizado: ' + raw
    if re.fullmatch(r'ivr-[0-9]+', context):
        return 'IVR ' + context[4:]
    kind = COS.get(context)
    if kind == 'Finaliza la llamada':
        return kind + ' (' + extension + ')'
    if kind:
        return kind + ' ' + extension
    return 'Destino personalizado: ' + raw


def db_hex(value):
    try:
        return bytes.fromhex(value).decode('utf-8', 'replace')[:180]
    except (TypeError, ValueError):
        raise Unavailable('La central devolvió una respuesta que no se pudo interpretar.')


def did_lookup(number, sql, read_trunks):
    condition_ids = set()
    rows, notes = [], []
    def option(label, data):
        parts = data.split(',')
        if len(parts) >= 2 and parts[0] == 'timeconditions' and EXT.fullmatch(parts[1].strip()):
            condition_ids.add(parts[1].strip())
        rows.append({'label': label, 'value': destination(data)})
    # Query only exact DID matches; a generic match is not resolved in this pilot.
    base = sql("SELECT CONCAT('R:',HEX(COALESCE(cidnum,'')),':',HEX(COALESCE(destination,''))) "
               "FROM incoming WHERE extension='" + number + "' LIMIT 31;")
    for line in base[:30]:
        values = line[2:].split(':')
        if not line.startswith('R:') or len(values) != 2:
            raise Unavailable('No se pudo interpretar el listado de rutas entrantes.')
        cid, raw = map(db_hex, values)
        option('Ruta entrante · llamante ' + cid if cid else 'Ruta entrante', raw)
    if len(base) > 30:
        notes.append('Hay más coincidencias. Abrí Ruteo externo para verlas.')
    try:
        rules = read_trunks()
        for trunk, config in sorted(rules.items(), key=lambda x: str(x[0])):
            found = config['rules'].get(number)
            if found:
                option('Por troncal · ID ' + str(trunk), found)
                if len(rows) >= 40:
                    notes.append('Hay más variantes. Abrí Ruteo externo para verlas.')
                    break
    except Exception:
        notes.append('No pude verificar las excepciones administradas por troncal.')
    for condition_id in sorted(condition_ids)[:8]:
        try:
            # Classic and newer FreePBX column names are discovered first.
            cols = set(sql("SELECT column_name FROM information_schema.columns WHERE "
                           "table_schema=DATABASE() AND table_name='timeconditions';"))
            yes = next((k for k in ('truegoto', 'destmatch') if k in cols), None)
            no = next((k for k in ('falsegoto', 'destnomatch') if k in cols), None)
            if not yes or not no or 'timeconditions_id' not in cols:
                raise Unavailable()
            def expr(primary, fallback):
                choices = [k for k in (primary, fallback) if k in cols]
                return "HEX(COALESCE(" + ",".join("NULLIF(" + k + ",'')" for k in choices) + ",''))"
            match = sql("SELECT CONCAT('R:'," + expr('truegoto', 'destmatch') + ",':'," +
                        expr('falsegoto', 'destnomatch') + ') FROM timeconditions WHERE timeconditions_id=' +
                        condition_id + ' LIMIT 1;')
            if not match or not match[0].startswith('R:') or len(match[0][2:].split(':')) != 2:
                raise Unavailable()
            in_hours, out_of_hours = map(db_hex, match[0][2:].split(':'))
            rows.extend([{'label': 'Horario ' + condition_id + ' · coincide', 'value': destination(in_hours)},
                         {'label': 'Horario ' + condition_id + ' · no coincide', 'value': destination(out_of_hours)}])
        except Unavailable:
            notes.append('No pude abrir los destinos de la condición horaria ' + condition_id + '.')
    if not rows:
        notes.insert(0, 'Puede haber rutas genéricas, patrones o reglas personalizadas. No significa que la línea esté sin destino.')
    elif condition_ids:
        notes.append('Se muestran las dos ramas configuradas; no se simula una llamada ni se evalúa el horario actual.')
    else:
        notes.append('Son destinos configurados en Issabel, no el resultado de una llamada de prueba.')
    return ('Rutas configuradas para ' + number if rows else 'No encontré una ruta exacta para ' + number), rows, notes


def forwarding(number, ast):
    rows, unknown = [], 0
    for family, name in FORWARDS:
        try:
            out = ast('database get ' + family + ' ' + number)
            value = re.search(r'(?im)^[ \t]*Value:[ \t]*(\S[^\r\n]*)$', out)
            if value:
                rows.append({'label': name, 'value': value.group(1).strip()[:140]})
            elif not re.search(r'Database entry not found', out, re.I):
                unknown += 1
        except Unavailable:
            unknown += 1
    if unknown == len(FORWARDS):
        raise Unavailable('No pude consultar los desvíos de este servidor.')
    title = 'Desvíos configurados del ' + number if rows else (
        'No pude confirmar todos los desvíos del ' + number if unknown else 'Sin desvíos estándar registrados para ' + number)
    notes = ['Consulta las reglas estándar de Issabel; no los desvíos programados únicamente en el teléfono.']
    if unknown:
        notes.insert(0, 'Algún tipo de desvío no se pudo verificar.')
    return title, rows, notes


def phone_ips(number, ast):
    rows, states, kinds, confirmed = [], [], [], 0
    for tech, cmd in (('PJSIP', 'pjsip show endpoint '), ('SIP', 'sip show peer ')):
        try:
            out = ast(cmd + number)
        except Unavailable:
            continue
        disabled = bool(re.search(r'No such command', out, re.I))
        missing = bool(re.search(r'Unable to find object|Peer .+ not found|No such peer', out, re.I))
        matched = bool(re.search(r'(?im)^\s*Endpoint:\s*' + re.escape(number) + r'(?:\s|/)', out) if tech == 'PJSIP'
                       else re.search(r'(?im)^\s*\*?\s*Name\s*:\s*' + re.escape(number) + r'\s*$', out))
        if disabled:
            continue
        if missing or matched:
            confirmed += 1
        if not matched:
            continue
        kinds.append(tech)
        if tech == 'PJSIP':
            sip = [x for x in out.splitlines() if re.match(r'\s*Contact:\s+\S+/sips?:', x, re.I)]
            for line in sip:
                match = re.search(r'\b(Unavail|Avail|NonQual|Unknown)\b', line, re.I)
                labels = {'avail':'Responde a la comprobación', 'unavail':'No responde a la comprobación',
                          'nonqual':'Sin comprobación de disponibilidad', 'unknown':'Disponibilidad desconocida'}
                if match:
                    status = {'label':'Estado del contacto PJSIP', 'value':labels[match.group(1).lower()]}
                    if status not in states:
                        states.append(status)
            hosts = [(m.group(1) or m.group(2), 'Contacto PJSIP') for line in sip for m in
                     re.finditer(r'(?i)sips?:(?:[^@\s]+@)?(?:\[([0-9a-f:]+)\]|([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+))(?=[:;>\s]|$)', line)]
        else:
            sip = re.search(r'(?im)^\s*Addr->IP\s*:\s*(?:\[([0-9a-f:]+)\]|([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+))', out)
            dyn = bool(re.search(r'(?im)^\s*Dynamic\s*:\s*Yes\s*$', out))
            sip_state = re.search(r'(?im)^[ \t]*Status[ \t]*:[ \t]*([^\r\n]+)', out)
            if sip_state:
                states.append({'label':'Estado informado por SIP', 'value':sip_state.group(1).strip()[:80]})
            hosts = [(sip.group(1) or sip.group(2), 'Registro SIP' if dyn else 'Dirección configurada SIP')] if sip else []
        for host, label in hosts:
            try:
                addr = ipaddress.ip_address(host)
            except ValueError:
                continue
            row = {'label': label, 'value': str(addr)}
            if not addr.is_unspecified and row not in rows:
                rows.append(row)
    if not confirmed:
        raise Unavailable('No pude verificar la IP en Asterisk.')
    if rows or states:
        return 'IP y estado del interno ' + number, (rows + states)[:16], ['Asterisk informa contactos o direcciones configuradas; esto no prueba que el teléfono responda.']
    if kinds:
        return 'No encontré una IP numérica actual para ' + number, [], ['El interno existe, pero Asterisk no informó una IP numérica en el contacto.']
    return 'No encontré el interno ' + number + ' en los canales consultados', [], ['La consulta cubre SIP y PJSIP.']



def extension_identity(number, sql):
    found = sql("SELECT CONCAT('R:',HEX(COALESCE(u.name,'')),':',HEX(COALESCE(d.tech,''))) "
                "FROM users u LEFT JOIN devices d ON d.id=u.extension "
                "WHERE u.extension='" + number + "' LIMIT 4;")
    if not found:
        return 'No encontré el interno ' + number + ' en el catálogo', [], [
            'Esto no confirma que el número esté libre en el plan de marcación.']
    rows = []
    for line in found:
        if not line.startswith('R:') or len(line[2:].split(':')) != 2:
            raise Unavailable('No pude interpretar el catálogo de internos.')
        name, technology = map(db_hex, line[2:].split(':'))
        for label, value in (('Nombre configurado', name), ('Tecnología', technology.upper())):
            entry = {'label': label, 'value': value or 'No informado'}
            if entry not in rows:
                rows.append(entry)
    return 'Ficha del interno ' + number, rows, []


def extension_dids(number, sql, read_trunks):
    destination_sql = 'ext-local,' + number + ',1'
    lines = sql("SELECT CONCAT('R:',HEX(COALESCE(extension,'')),':',HEX(COALESCE(cidnum,''))) "
                "FROM incoming WHERE destination='" + destination_sql + "' LIMIT 31;")
    rows, notes = [], []
    for line in lines[:30]:
        if not line.startswith('R:') or len(line[2:].split(':')) != 2:
            raise Unavailable('No pude interpretar las rutas entrantes.')
        did, cid = map(db_hex, line[2:].split(':'))
        rows.append({'label': 'Ruta entrante' + (' · llamante ' + cid if cid else ''),
                     'value': did or 'Ruta genérica (sin DID específico)'})
    try:
        for trunk, config in sorted(read_trunks().items()):
            for did, dest in sorted(config['rules'].items()):
                if dest == destination_sql and len(rows) < 40:
                    rows.append({'label':'Por troncal · ID ' + str(trunk), 'value':str(did)})
    except Exception:
        notes.append('No pude verificar las excepciones administradas por troncal.')
    notes.append('Solo se muestran rutas directas al interno; no entradas que pasan por un IVR, grupo, cola u horario.')
    if len(lines) > 30 or len(rows) >= 40:
        notes.append('Se alcanzó el límite de resultados. Abrí Ruteo externo para revisar el resto.')
    return ('Líneas con destino directo al ' + number if rows else 'No encontré líneas directas al ' + number), rows, notes


def extension_summary(number, sql, ast):
    title, rows, notes = extension_identity(number, sql)
    if not rows:
        return title, rows, notes
    for label, read in (('IP y registro', phone_ips), ('Desvíos', forwarding)):
        try:
            subtitle, detail, extra = read(number, ast)
            rows.extend(detail if detail else [{'label':label, 'value':subtitle}])
            notes.extend(extra)
        except Unavailable:
            notes.append('No pude consultar ' + label.lower() + ' para este interno.')
    return title, rows, notes



def catalog_extensions(sql, span):
    def where(field):
        clause = field + " REGEXP '^[0-9]{1,12}$'"
        if span is not None:
            lo, hi = span
            if not EXT.fullmatch(lo) or not EXT.fullmatch(hi):
                raise ValueError('Rango inválido.')
            clause += " AND CHAR_LENGTH(" + field + ")=" + str(len(lo))
            clause += " AND " + field + " BETWEEN '" + lo + "' AND '" + hi + "'"
        return clause
    rows = sql("SELECT CONCAT('R:',interno) FROM (SELECT CAST(extension AS CHAR) AS interno FROM users WHERE "
               + where("CAST(extension AS CHAR)") + " UNION SELECT CAST(id AS CHAR) FROM devices WHERE "
               + where("CAST(id AS CHAR)") + ") AS catalogo LIMIT 5001;")
    if len(rows) > 5000:
        raise Unavailable('La central tiene un catálogo grande. Repetí la consulta indicando un rango.')
    result = set()
    for line in rows:
        if not re.fullmatch(r'R:[0-9]{1,12}', line):
            raise Unavailable('No pude interpretar el catálogo de internos.')
        result.add(line[2:])
    return result


def vacant_extensions(span, sql):
    configured = catalog_extensions(sql, span)
    lo, hi = span
    possible = [str(i).zfill(len(lo)) for i in range(int(lo),int(hi)+1)
                if str(i).zfill(len(lo)) not in configured]
    ranges = []
    for n in possible:
        if ranges and int(n) == int(ranges[-1][1]) + 1:
            ranges[-1] = (ranges[-1][0], n)
        else:
            ranges.append((n,n))
    rows = [{'label':'Número' if a == b else 'Rango','value':a if a == b else a + ' a ' + b} for a,b in ranges[:80]]
    notes = ['No figuran como internos ni dispositivos en Issabel. Antes de asignarlos verificá el plan de marcación y los números reservados.']
    if len(ranges) > 80:
        notes.append('Se muestran los primeros 80 resultados. Acotá el rango para ver el resto.')
    if not configured:
        notes.append('No encontré ningún interno configurado en el rango. Revisá que el servidor y el rango sean correctos.')
    return '{} posibles vacantes entre {} y {}'.format(len(possible),lo,hi),rows,notes


def offline_extensions(span, sql, ast):
    configured = catalog_extensions(sql, span)
    def read(command):
        try:
            return ast(command)
        except Unavailable:
            return ''
    pjsip = read('pjsip list endpoints')
    if re.search(r'No such command',pjsip,re.I):
        pjsip = read('pjsip show endpoints')
    sip = read('sip show peers')
    pjsip_ok = bool(re.search(r'(?im)^\s*(?:Objects found:\s*\d+|No objects found)\b',pjsip))
    sip_ok = bool(re.search(r'(?im)^\s*\d+ sip peers?\b',sip))
    if not pjsip_ok and not sip_ok:
        raise Unavailable('No pude leer el estado de los internos en Asterisk.')
    observed, down = set(), {}
    if pjsip_ok:
        for line in pjsip.splitlines():
            m = re.match(r'^\s*Endpoint:\s*([0-9]{1,12})(?:/\S+)?\s+(.+?)\s*$',line)
            if not m or m.group(1) not in configured:
                continue
            number,state = m.groups()
            observed.add((number,'PJSIP'))
            if re.match(r'Unavailable\b',state,re.I):
                down[(number,'PJSIP')] = 'No disponible según Asterisk'
    if sip_ok:
        for line in sip.splitlines():
            m = re.match(r'^\s*([0-9]{1,12})(?:/\S+)?\s+(\S+)\s+(.+?)\s*$',line)
            if not m or m.group(1) not in configured:
                continue
            number,host,rest = m.groups()
            observed.add((number,'SIP'))
            if host in ('(Unspecified)','0.0.0.0') and re.match(r'D(?:\s|$)',rest):
                down[(number,'SIP')] = 'Sin registro'
            elif re.search(r'\bUNREACHABLE\b',rest,re.I):
                down[(number,'SIP')] = 'No responde a la comprobación'
    notes = ['Se muestran estados explícitos, por tecnología. Un interno no disponible sigue asignado.']
    unknown = configured - {number for number,_ in observed}
    if unknown:
        notes.append('Asterisk no devolvió datos de estado de {} interno(s) del catálogo.'.format(len(unknown)))
    if not pjsip_ok or not sip_ok:
        notes.append('Solo pude verificar el canal ' + ('PJSIP' if pjsip_ok else 'SIP') + '.')
    if not configured:
        return 'Sin internos configurados en el alcance consultado',[],notes
    if not observed:
        return 'No pude determinar el estado de los internos consultados',[],notes
    if not down:
        return 'No encontré internos informados como desconectados o no disponibles',[],notes
    ordered = sorted(down,key=lambda key:(int(key[0]),key))
    rows = [{'label':number + ' · ' + tech,'value':down[(number,tech)]} for number,tech in ordered[:80]]
    if len(ordered) > 80:
        notes.append('Se muestran los primeros 80 resultados. Acotá el rango para ver el resto.')
    return '{} internos desconectados o no disponibles'.format(len({n for n,_ in down})),rows,notes



def inventory_macs(path, number, workbook):
    """Use the configured profile's saved inventory; never open a phone configuration."""
    import os
    if not os.path.isfile(path):
        raise Unavailable('Todavía no hay inventario guardado para este servidor. Revisalo en Provisionamiento.')
    book = None
    try:
        book = workbook(path, read_only=True, data_only=True)
        rows = iter(book.active.iter_rows(values_only=True))
        headers = [str(x or '').strip().lower() for x in next(rows, ())]
        ext_pos, mac_pos = headers.index('interno'), headers.index('mac')
        found, macs = False, set()
        for row in rows:
            if len(row) <= max(ext_pos, mac_pos) or str(row[ext_pos] or '').strip() != number:
                continue
            found = True
            raw = str(row[mac_pos] or '').strip()
            mac = re.sub(r'[:.\-\s]', '', raw).lower()
            if re.fullmatch(r'[0-9a-f]{12}', mac) and mac not in ('000000000000', 'ffffffffffff'):
                macs.add(mac)
        return found, macs
    except (OSError, ValueError, KeyError):
        raise Unavailable('No pude leer el inventario del servidor. Revisalo en Provisionamiento.')
    finally:
        if book is not None:
            book.close()


TFTP_BASENAME = re.compile(
    r'(?i)(?:cfg)?([0-9a-f]{12}|(?:[0-9a-f]{2}[:-]){5}[0-9a-f]{2}|(?:[0-9a-f]{4}\.){2}[0-9a-f]{4})'
    r'(?:\.(?:cfg|xml|conf|ini|txt))?'
)


def lookup_tftp(number, inventory, directory):
    found, macs = inventory(number)
    if not found:
        return 'No encontré el interno ' + number + ' en el inventario guardado', [], [
            'No puedo asociar un archivo sin una MAC. Revisá el inventario del servidor en Provisionamiento.']
    if not macs:
        return 'El interno ' + number + ' no tiene una MAC válida en el inventario', [], [
            'Se necesita la MAC asignada para buscar el archivo en TFTP.']
    matches = set()
    for filename in directory():
        if not isinstance(filename, str) or len(filename) > 80:
            continue
        match = TFTP_BASENAME.fullmatch(filename)
        if match:
            mac = re.sub(r'[:.\-]', '', match.group(1)).lower()
            if mac in macs:
                matches.add((mac, filename))
    rows = [{'label':'MAC ' + ':'.join(mac[i:i+2].upper() for i in range(0,12,2)),
             'value':filename} for mac,filename in sorted(matches)[:60]]
    notes = ['La relación se toma de la MAC del inventario guardado. Solo se comprobó el nombre en TFTP, no el contenido ni si el teléfono lo aplicó.']
    if not rows:
        notes.append('No encontré un nombre por MAC en la carpeta TFTP configurada para este servidor.')
    if len(matches) > 60:
        notes.append('Se muestran los primeros 60 archivos.')
    return ('Archivos TFTP del interno ' + number if rows else
            'Sin coincidencia TFTP para el interno ' + number), rows, notes



def extension_location(number, sql):
    """One exact catalog query for one configured server; no live monitoring."""
    if not isinstance(number, str) or not EXT.fullmatch(number):
        raise ValueError('Ingresá un número de interno válido.')
    literal = "'" + number + "'"
    rows = sql("SELECT CONCAT('R:',HEX(COALESCE(u.name,'')),':',HEX(COALESCE(d.tech,'')),"
               "':',IF(u.extension IS NULL,'device','user')) "
               "FROM (SELECT " + literal + " AS interno) q "
               "LEFT JOIN users u ON u.extension=q.interno "
               "LEFT JOIN devices d ON d.id=q.interno "
               "WHERE u.extension IS NOT NULL OR d.id IS NOT NULL LIMIT 4;")
    found = []
    for line in rows:
        if not line.startswith('R:'):
            raise Unavailable('No pude verificar el catálogo de internos.')
        values = line[2:].split(':')
        if len(values) != 3 or values[2] not in ('device','user'):
            raise Unavailable('No pude verificar el catálogo de internos.')
        name, tech = map(db_hex, values[:2])
        label = 'Interno en catálogo' if values[2] == 'user' else 'Dispositivo sin ficha de interno'
        text = ' · '.join(v for v in (name, tech.upper()) if v) or 'Sin nombre ni tecnología informados'
        item = {'label':label,'value':text}
        if item not in found:
            found.append(item)
    return ('Interno ' + number + (' encontrado' if found else ' no encontrado'), found, [])



def normalize_mac(value):
    if not isinstance(value, str) or len(value) > 40:
        raise ValueError('Ingresá una MAC válida, por ejemplo 00:0B:82:AA:BB:CC.')
    pattern = r'(?:[0-9a-f]{12}|(?:[0-9a-f]{2}[:-]){5}[0-9a-f]{2}|(?:[0-9a-f]{4}\.){2}[0-9a-f]{4})'
    if not re.fullmatch(pattern, value.strip(), re.I):
        raise ValueError('Ingresá una MAC de 12 dígitos hexadecimales.')
    mac = re.sub(r'[:.\-]', '', value.strip()).lower()
    if mac in ('000000000000','ffffffffffff'):
        raise ValueError('Esa MAC no identifica un teléfono.')
    return mac


def lookup_inventory_mac(path, mac, workbook, local_dir):
    """Check only the profile's saved workbook and local file metadata."""
    import os
    import stat
    if not os.path.isfile(path):
        raise Unavailable('No hay inventario guardado para este servidor. Revisalo en Provisionamiento.')
    book = None
    matches = []
    try:
        book = workbook(path, read_only=True, data_only=True)
        rows = iter(book.active.iter_rows(values_only=True))
        cols = [str(c or '').strip().lower() for c in next(rows, ())]
        ext_pos, mac_pos = cols.index('interno'), cols.index('mac')
        model_cols = [' '.join(c.replace('_', ' ').replace('é', 'e').split()) for c in cols]
        model_positions = [model_cols.index(header) for header in ('modelo telefono', 'modelo')
                           if header in model_cols]
        for row in rows:
            if len(row) <= max(ext_pos, mac_pos):
                continue
            value = re.sub(r'[:.\-\s]', '', str(row[mac_pos] or '').lower())
            internal = str(row[ext_pos] or '').strip()
            if value == mac and EXT.fullmatch(internal):
                model = ''
                for pos in model_positions:
                    if pos < len(row):
                        model = str(row[pos] or '').strip()[:90]
                        if model:
                            break
                if (internal, model) not in matches:
                    matches.append((internal, model))
    except Exception:
        raise Unavailable('No pude leer el inventario guardado de este servidor.')
    finally:
        if book is not None:
            book.close()
    rendered_mac = ':'.join(mac[i:i+2].upper() for i in range(0,12,2))
    notes = ['Se leyó el inventario guardado, sin conectarse a la central.']
    if not matches:
        return 'MAC no encontrada: ' + rendered_mac, [], notes, []
    data = [{'label':'Interno ' + ext,'value':model or 'Modelo no informado'} for ext,model in matches[:60]]
    generated = []
    for filename in (mac+'.cfg','cfg'+mac+'.xml',mac+'.xml','cfg'+mac):
        try:
            info = os.lstat(os.path.join(local_dir, filename))
        except OSError:
            continue
        if stat.S_ISREG(info.st_mode):
            generated.append(filename)
    if generated:
        data.extend({'label':'Archivo en la copia local','value':n} for n in generated)
        notes.append('Ver la copia local no confirma que el archivo siga en el servidor TFTP ni que el teléfono lo haya aplicado.')
    else:
        implied = set()
        for _,model in matches:
            low = model.lower()
            if low:
                implied.add('cfg'+mac+'.xml' if any(k in low for k in ('grandstream','gxp','grp')) else mac+'.cfg')
        data.extend({'label':'Nombre esperado, no verificado','value':n} for n in sorted(implied))
        if implied:
            notes.append('El nombre esperado surge del modelo. Para verificar el archivo remoto, usá la consulta Archivo TFTP.')
        else:
            notes.append('No hay una copia local ni un modelo para deducir el nombre del archivo.')
    if len(matches)>60:
        notes.append('Se muestran las primeras 60 coincidencias.')
    return 'MAC ' + rendered_mac + ' en inventario', data, notes, list(dict.fromkeys(ext for ext,_ in matches[:60]))
