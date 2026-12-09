"""VLAN WAN por MAC; no reinicia ni cambia el puerto PC."""
import os
import posixpath
import re
import stat
import tempfile
import uuid
import xml.etree.ElementTree as ET

MAX_CONFIG = 8 * 1024 * 1024


def vlan_id(valor):
    valor = str(valor if valor is not None else '').strip()
    if not valor:
        return '0'
    if not re.fullmatch(r'[0-9]{1,4}', valor) or not 1 <= int(valor) <= 4094:
        raise ValueError('La VLAN debe ser un numero entre 1 y 4094.')
    return str(int(valor))


def modelo_vlan(modelo):
    clave = re.sub(r'[^a-z0-9]', '', str(modelo or '').lower())
    if clave == 'grandstreamgxp1628':
        return 'xml'
    if clave in ('fanvilv61g', 'denwadw320g'):
        return 'cfg'
    raise ValueError('Modelo sin soporte VLAN en el catalogo.')


def aplicar_vlan(contenido, modelo, valor):
    numero = vlan_id(valor).encode('ascii')
    if modelo_vlan(modelo) == 'cfg':
        for clave, nuevo in ((b'qos.VLANEnabled', b'0' if numero == b'0' else b'1'),
                             (b'qos.VLANID', numero)):
            patron = rb'(?im)^([ \t]*' + re.escape(clave) + rb'[ \t]*=[ \t]*)[^\r\n]*'
            contenido, cantidad = re.subn(patron, lambda m: m.group(1) + nuevo, contenido)
            if cantidad != 1:
                raise ValueError('CFG sin parametro VLAN unico: ' + clave.decode('ascii'))
        return contenido
    raiz = ET.fromstring(contenido)
    configs = raiz.findall('config')
    if raiz.tag != 'gs_provision' or len(configs) != 1:
        raise ValueError('XML Grandstream no reconocido.')
    campos = configs[0].findall('P51')
    if len(campos) > 1:
        raise ValueError('XML Grandstream con P51 duplicado.')
    if campos:
        contenido, cantidad = re.subn(rb'(<P51[ \t]*>)[^<]*(</P51[ \t]*>)',
                                       lambda m: m.group(1) + numero + m.group(2), contenido)
    else:
        salto = b'\r\n' if b'\r\n' in contenido else b'\n'
        contenido, cantidad = re.subn(rb'</config[ \t]*>',
                                       lambda m: b'<P51>' + numero + b'</P51>' + salto + m.group(0), contenido)
    if cantidad != 1 or ET.fromstring(contenido).findtext('config/P51') != numero.decode('ascii'):
        raise ValueError('No se pudo validar P51.')
    return contenido


def _leer(sftp, ruta):
    with sftp.open(ruta, 'rb') as archivo:
        contenido = archivo.read(MAX_CONFIG + 1)
    if not contenido or len(contenido) > MAX_CONFIG:
        raise ValueError('Archivo de aprovisionamiento vacio o demasiado grande.')
    return contenido


def publicar_vlan(perfil, mac, modelo, valor, carpeta_configs, conectar_sftp):
    """Respaldo privado, reemplazo atomico y lectura de verificacion."""
    if not re.fullmatch(r'[0-9a-f]{12}', mac):
        raise ValueError('MAC invalida.')
    extension = modelo_vlan(modelo)
    nombre = ('cfg' + mac + '.xml') if extension == 'xml' else mac + '.cfg'
    directorio = perfil.get('ruta_remota') or '/tftpboot'
    ruta = posixpath.join(directorio, nombre)
    sftp, transporte = conectar_sftp(perfil['host'], int(perfil.get('puerto', 22)),
                                       perfil['usuario'], perfil['password'],
                                       directorio, perfil.get('ssh_compat', False))
    temporal = None
    try:
        if sftp is None:
            raise RuntimeError('No se pudo conectar por SFTP.')
        atributos = sftp.lstat(ruta)
        if not stat.S_ISREG(atributos.st_mode):
            raise ValueError('El archivo no es regular.')
        anterior = _leer(sftp, ruta)
        nuevo = aplicar_vlan(anterior, modelo, valor)
        if anterior == nuevo:
            return
        respaldo_dir = os.path.join(os.path.dirname(carpeta_configs), 'vlan_backups')
        os.makedirs(respaldo_dir, mode=0o700, exist_ok=True)
        fd, respaldo = tempfile.mkstemp(prefix=nombre + '.', suffix='.bak', dir=respaldo_dir)
        with os.fdopen(fd, 'wb') as archivo:
            archivo.write(anterior)
            archivo.flush()
            os.fsync(archivo.fileno())
        temporal = posixpath.join(directorio, '.vp-vlan-' + uuid.uuid4().hex)
        with sftp.open(temporal, 'x+b') as archivo:
            sftp.chmod(temporal, 0o600)
            archivo.write(nuevo)
        if _leer(sftp, temporal) != nuevo:
            raise RuntimeError('La copia temporal no coincide.')
        meta = sftp.stat(temporal)
        if (meta.st_uid, meta.st_gid) != (atributos.st_uid, atributos.st_gid):
            sftp.chown(temporal, atributos.st_uid, atributos.st_gid)
        sftp.chmod(temporal, stat.S_IMODE(atributos.st_mode))
        if _leer(sftp, ruta) != anterior:
            raise RuntimeError('El archivo cambio durante la edicion; reintentar.')
        sftp.posix_rename(temporal, ruta)
        temporal = None
        if _leer(sftp, ruta) != nuevo:
            raise RuntimeError('No se pudo confirmar el archivo final; revisar respaldo.')
    finally:
        if sftp is not None:
            if temporal:
                try:
                    sftp.remove(temporal)
                except Exception:
                    pass
            sftp.close()
        if transporte is not None:
            transporte.close()
