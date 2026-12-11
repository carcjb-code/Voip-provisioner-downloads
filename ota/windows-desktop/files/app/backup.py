import os
import json
import time
import shutil
import subprocess
import logging
import threading
import hashlib
import stat
import tarfile
import tempfile
import uuid
from datetime import datetime, timedelta
from app.config import DATA_FOLDER, cargar_config, cargar_perfiles, buscar_perfil, get_excel_file
from app.ssh_client import ejecutar_comando_ssh, conectar_sftp
from app.asterisk import obtener_credenciales_mysql, es_host_local

logger = logging.getLogger(__name__)

# Rutas base de respaldos.
# En Android/Windows, los respaldos del cliente deben quedar en datos privados,
# nunca intentar crear /opt (que no existe y es de solo lectura en Android).
_CLIENTE_LOCAL = (os.name == 'nt' or os.environ.get('VOIP_PROVISIONER_DESKTOP') == '1'
                  or os.environ.get('VOIP_PROVISIONER_ANDROID') == '1')
_BACKUP_OVERRIDE = os.environ.get('VOIP_PROVISIONER_BACKUP_DIR', '').strip()
if _BACKUP_OVERRIDE:
    BACKUP_DIR = _BACKUP_OVERRIDE
    PROVISIONER_BACKUP_DIR = BACKUP_DIR
    ISSABEL_BACKUP_DIR = os.path.join(BACKUP_DIR, 'Issabel')
elif _CLIENTE_LOCAL:
    BACKUP_DIR = os.path.join(DATA_FOLDER, 'backups')
    PROVISIONER_BACKUP_DIR = os.path.join(BACKUP_DIR, 'voip-provisioner')
    ISSABEL_BACKUP_DIR = os.path.join(BACKUP_DIR, 'Issabel')
else:
    # Instalación del servidor Issabel: conservar las rutas históricas.
    BACKUP_DIR = '/opt/backup'
    PROVISIONER_BACKUP_DIR = os.path.join(BACKUP_DIR, 'voip-provisioner')
    ISSABEL_BACKUP_DIR = os.path.join(BACKUP_DIR, 'Issabel')

# Crear carpetas si no existen
os.makedirs(PROVISIONER_BACKUP_DIR, exist_ok=True)
os.makedirs(ISSABEL_BACKUP_DIR, exist_ok=True)

def asegurar_directorio(perfil_nombre=''):
    """Crea y retorna el directorio de backup según el tipo"""
    if not perfil_nombre or perfil_nombre == '_provisioner':
        dir_path = PROVISIONER_BACKUP_DIR
    else:
        dir_path = ISSABEL_BACKUP_DIR
    os.makedirs(dir_path, exist_ok=True)
    return dir_path

def crear_backup(perfil_nombre='', destino='local'):
    """
    Crea un backup.
    - Si perfil_nombre está vacío: backup del propio provisioner
    - Si perfil_nombre tiene valor: backup del servidor Issabel (BD asterisk + /etc/asterisk)
    """
    try:
        if not perfil_nombre:
            return _crear_backup_provisioner()
        else:
            return _crear_backup_issabel(perfil_nombre, destino)
    except Exception as e:
        logger.error(f"Error en crear_backup: {e}", exc_info=True)
        return False, str(e), 0

def _crear_backup_cliente():
    """Respalda los datos privados del cliente sin depender de tar externo ni de /opt."""
    base = os.path.abspath(DATA_FOLDER)
    destino = asegurar_directorio('')
    fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
    nombre = 'provisioner_{}_{}.tar.gz'.format(fecha, uuid.uuid4().hex[:12])
    final = os.path.join(destino, nombre)
    salida_real = os.path.normcase(os.path.realpath(destino))
    omitir = {'backups', 'updates', '.backup-downloads', '__pycache__'}

    def incluir(entrada):
        relativo = entrada.name.split('/')[2:]
        if any(p.lower() in omitir for p in relativo):
            return None
        if entrada.name.lower().endswith(('.log', '.tmp', '.partial')):
            return None
        if not (entrada.isdir() or entrada.isfile()):
            return None
        actual = os.path.join(base, *relativo)
        info = os.lstat(actual)
        if getattr(info, 'st_file_attributes', 0) & getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400):
            return None
        if relativo and os.path.normcase(os.path.realpath(actual)) == salida_real:
            return None
        return entrada

    fd, pendiente = tempfile.mkstemp(prefix='.vp-backup-', suffix='.partial', dir=destino)
    try:
        with os.fdopen(fd, 'wb') as archivo:
            with tarfile.open(fileobj=archivo, mode='w:gz', dereference=False) as paquete:
                paquete.add(base, arcname='voip-provisioner/data', filter=incluir)
        size = os.path.getsize(pendiente)
        os.replace(pendiente, final)
    finally:
        if os.path.exists(pendiente):
            os.unlink(pendiente)
    return True, nombre, size


def _crear_backup_provisioner():
    """Backup del cliente local o del propio servidor Issabel."""
    if _CLIENTE_LOCAL:
        return _crear_backup_cliente()
    fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
    nombre = f"provisioner_{fecha}.tar.gz"
    dir_path = asegurar_directorio('')
    ruta = os.path.join(dir_path, nombre)
    
    cmd = f"tar -czf '{ruta}' --exclude='voip-provisioner/*.log' -C /opt voip-provisioner"
    result = subprocess.run(cmd, shell=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
    
    if result.returncode > 1:
        return False, f"Error tar: {result.stderr.decode()[:200]}", 0
    
    size = os.path.getsize(ruta) if os.path.exists(ruta) else 0
    logger.info(f"Backup provisioner creado: {nombre} ({size} bytes)")
    return True, nombre, size

def _crear_backup_issabel(perfil_nombre, destino):
    """Backup de Issabel (troncales, internos, colas, grupos) en /opt/backup/Issabel"""
    pf = buscar_perfil(perfil_nombre)
    if not pf:
        return False, f"Perfil '{perfil_nombre}' no encontrado", 0
    
    fecha = datetime.now().strftime("%Y%m%d_%H%M%S")
    host_safe = pf['host'].replace('.', '_').replace(':', '_')
    nombre = f"issabel_{host_safe}_{fecha}.tar.gz"
    temp_dir = f"/tmp/backup_issabel_{int(time.time())}"
    
    try:
        db_user, db_pass = obtener_credenciales_mysql(pf)
    except Exception as e:
        return False, f"Error obteniendo credenciales MySQL: {str(e)[:100]}", 0

    # Crear carpeta temporal remota y copiar ahi el Excel del perfil (edificio/piso/S-N)
    # ANTES de armar el tar, para que quede todo en un solo paquete autocontenido.
    ejecutar_comando_ssh(pf, f"mkdir -p {temp_dir}")
    excel_path = get_excel_file(perfil_nombre)
    if os.path.exists(excel_path):
        try:
            if es_host_local(pf['host']):
                shutil.copy2(excel_path, os.path.join(temp_dir, os.path.basename(excel_path)))
            else:
                s_excel, _ = conectar_sftp(
                    pf['host'], int(pf.get('puerto', 22)),
                    pf['usuario'], pf['password'],
                    '/tmp', pf.get('ssh_compat', False)
                )
                with s_excel:
                    s_excel.put(excel_path, f"{temp_dir}/{os.path.basename(excel_path)}")
        except Exception as e:
            logger.warning(f"BACKUP: no se pudo incluir el Excel del perfil ({excel_path}): {e}")
    else:
        logger.info(f"BACKUP: no existe todavia Excel para el perfil '{perfil_nombre}' ({excel_path}), se omite")

    # Extrae BD asterisk (extensiones, troncales, colas, rutas, grupos), /etc/asterisk,
    # /tftpboot (configs de telefonos: MAC, provisioning), buzones de voz, sonidos custom
    # y el Excel del perfil ya copiado arriba.
    cmd_backup = f"""
set -e
cd {temp_dir}

mysqldump -u {db_user} -p'{db_pass}' --single-transaction --quick asterisk > asterisk_db.sql 2>/dev/null || true

if [ -d /etc/asterisk ]; then
    tar -czf asterisk_etc.tar.gz -C / etc/asterisk 2>/dev/null || true
fi

if [ -d /tftpboot ]; then
    tar -czf tftpboot.tar.gz -C / tftpboot 2>/dev/null || true
fi

if [ -d /var/spool/asterisk/voicemail ]; then
    tar -czf voicemail.tar.gz -C / var/spool/asterisk/voicemail 2>/dev/null || true
fi

if [ -d /var/lib/asterisk/sounds/custom ]; then
    tar -czf sounds_custom.tar.gz -C / var/lib/asterisk/sounds/custom 2>/dev/null || true
fi

tar -czf {nombre} asterisk_db.sql asterisk_etc.tar.gz tftpboot.tar.gz voicemail.tar.gz sounds_custom.tar.gz *.xlsx 2>/dev/null || \
tar -czf {nombre} asterisk_db.sql *.xlsx 2>/dev/null || \
tar -czf {nombre} asterisk_db.sql 2>/dev/null

rm -f asterisk_db.sql asterisk_etc.tar.gz tftpboot.tar.gz voicemail.tar.gz sounds_custom.tar.gz *.xlsx 2>/dev/null || true

echo "{temp_dir}/{nombre}"
"""

    logger.info(f"BACKUP: Ejecutando backup completo en {pf['host']}...")
    out, err, code = ejecutar_comando_ssh(pf, cmd_backup, timeout=180)
    
    if code != 0 or not out:
        return False, f"Error ejecutando backup remoto (code={code}): {err[:200]}", 0
    
    ruta_remota = out.strip().split('\n')[-1].strip()
    
    if destino == 'remoto':
        cmd_mover = f"mkdir -p /root/backups_issabel && mv '{ruta_remota}' /root/backups_issabel/ && rm -rf {temp_dir}"
        ejecutar_comando_ssh(pf, cmd_mover)
        logger.info(f"BACKUP: Guardado en servidor remoto: /root/backups_issabel/{nombre}")
        return True, f"[REMOTO] /root/backups_issabel/{nombre}", 0
    else:
        try:
            dir_path = asegurar_directorio(perfil_nombre)
            ruta_local = os.path.join(dir_path, nombre)
            
            s, _ = conectar_sftp(
                pf['host'], int(pf.get('puerto', 22)), 
                pf['usuario'], pf['password'], 
                '/tmp', pf.get('ssh_compat', False)
            )
            with s:
                s.get(ruta_remota, ruta_local)
            
            ejecutar_comando_ssh(pf, f"rm -rf {temp_dir}")
            
            size = os.path.getsize(ruta_local)
            logger.info(f"BACKUP: Descargado a {ruta_local} ({size} bytes)")
            return True, nombre, size
        except Exception as e:
            ejecutar_comando_ssh(pf, f"rm -rf {temp_dir}")
            return False, f"Error descargando backup: {str(e)[:200]}", 0

_BACKUP_DELETE_LOCK = threading.Lock()
MAX_BACKUPS_PER_DELETE = 200


def _backup_directorios():
    return {'Provisioner': PROVISIONER_BACKUP_DIR, 'Issabel': ISSABEL_BACKUP_DIR}


def _backup_nombre_valido(nombre):
    return (
        isinstance(nombre, str) and 0 < len(nombre) <= 255
        and nombre.endswith(('.tar.gz', '.tgz'))
        and not any(c in nombre for c in '/\\:')
        and not any(ord(c) < 32 or ord(c) == 127 for c in nombre)
    )


def _backup_revision(info):
    # Opaque snapshot for stale selections; not a substitute for authentication.
    fields = (info.st_dev, info.st_ino, info.st_size, info.st_mtime_ns, info.st_ctime_ns)
    return hashlib.sha256(repr(fields).encode('ascii')).hexdigest()


def _backup_regular(ruta):
    info = os.lstat(ruta)
    if not stat.S_ISREG(info.st_mode):
        raise ValueError('La ruta no corresponde a un archivo de backup regular.')
    return info


def listar_backups(perfil_nombre=''):
    """Lista las copias locales de ambas carpetas, de más nuevas a más antiguas."""
    backups = []
    for perfil, carpeta in _backup_directorios().items():
        try:
            nombres = os.listdir(carpeta)
        except FileNotFoundError:
            continue
        except OSError:
            logger.warning("No se pudo listar el directorio de backups (%s)", perfil)
            continue
        for nombre in nombres:
            if not _backup_nombre_valido(nombre):
                continue
            ruta = os.path.join(carpeta, nombre)
            try:
                info = _backup_regular(ruta)
                backups.append({
                    'nombre': nombre,
                    'perfil': perfil,
                    'fecha': datetime.fromtimestamp(info.st_mtime).isoformat(),
                    'tamano': info.st_size,
                    'ruta': ruta,
                    'revision': _backup_revision(info)
                })
            except (ValueError, OSError):
                continue
    return sorted(backups, key=lambda item: (item['fecha'], item['perfil'], item['nombre']), reverse=True)


_BACKUP_CARPETAS_REMOTAS = {
    'provisioner': ('VoIP Provisioner', '/opt/backup/voip-provisioner'),
    'provisioner_anterior': ('VoIP Provisioner', '/opt/voip-provisioner/backups/_provisioner'),
    'issabel': ('Issabel', '/opt/backup/Issabel'),
    'issabel_remoto': ('Issabel', '/root/backups_issabel'),
}


def _backup_hex_seguro(valor):
    return (isinstance(valor, str) and len(valor) == 64
            and all(c in '0123456789abcdef' for c in valor))


def _backup_conectar_remoto(nombre, huella_esperada=''):
    """Respeta known_hosts en la primera consulta; fija la clave para las acciones."""
    import paramiko
    from hmac import compare_digest
    if not isinstance(nombre, str) or not nombre.strip() or len(nombre) > 255:
        raise ValueError('Elegí un perfil de servidor guardado.')
    perfil = buscar_perfil(nombre)
    if not perfil:
        raise ValueError('El perfil seleccionado ya no existe.')
    if huella_esperada and not _backup_hex_seguro(huella_esperada):
        raise ValueError('Volvé a consultar el servidor.')

    class MismoServidor(paramiko.MissingHostKeyPolicy):
        def missing_host_key(self, client, hostname, key):
            if not compare_digest(hashlib.sha256(key.asbytes()).hexdigest(), huella_esperada):
                raise paramiko.SSHException('Cambió la clave SSH del servidor.')

    client = paramiko.SSHClient()
    try:
        if huella_esperada:
            client.set_missing_host_key_policy(MismoServidor())
        else:
            client.load_system_host_keys()
            # Misma confianza inicial que los perfiles actuales de Provisioner.
            client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
        client.connect(
            hostname=perfil['host'], port=int(perfil.get('puerto', 22)), username=perfil['usuario'],
            password=perfil['password'], timeout=10, banner_timeout=10, auth_timeout=10,
            allow_agent=False, look_for_keys=False
        )
        huella = hashlib.sha256(client.get_transport().get_remote_server_key().asbytes()).hexdigest()
        sftp = client.open_sftp()
        sftp.get_channel().settimeout(15)
        return sftp, client, huella
    except Exception:
        client.close()
        raise ConnectionError('No pude confirmar la conexión SSH con el servidor seleccionado. Volvé a consultar el perfil.')


def _backup_revision_remota(info, ruta, huella):
    campos = (huella, ruta, info.st_size, info.st_mtime, info.st_mode)
    return hashlib.sha256(repr(campos).encode('utf-8')).hexdigest()


def _backup_entrada_remota(sftp, item, huella):
    import posixpath
    if not isinstance(item, dict):
        raise ValueError('La copia seleccionada no es válida.')
    carpeta, nombre, revision = (item.get('carpeta'), item.get('nombre'), item.get('revision'))
    if (not isinstance(carpeta, str) or carpeta not in _BACKUP_CARPETAS_REMOTAS
            or not _backup_nombre_valido(nombre) or not _backup_hex_seguro(revision)):
        raise ValueError('La copia seleccionada no es válida.')
    ruta = posixpath.join(sftp.normalize(_BACKUP_CARPETAS_REMOTAS[carpeta][1]), nombre)
    info = sftp.lstat(ruta)
    if not stat.S_ISREG(info.st_mode or 0) or _backup_revision_remota(info, ruta, huella) != revision:
        raise FileNotFoundError('Una copia cambió o ya no está. Volvé a consultar el servidor.')
    return ruta, info


def listar_backups_remotos(perfil_nombre):
    import posixpath
    from errno import ENOENT, EACCES, EPERM
    sftp, client, huella = _backup_conectar_remoto(perfil_nombre)
    try:
        backups, avisos = [], []
        carpetas_leidas = 0
        destinos = set()
        for clave, (tipo, ruta) in _BACKUP_CARPETAS_REMOTAS.items():
            try:
                destino = sftp.normalize(ruta)
                if destino in destinos:
                    continue
                nuevos = []
                for info in sftp.listdir_attr(destino):
                    if (not _backup_nombre_valido(info.filename) or not stat.S_ISREG(info.st_mode or 0)
                            or info.st_size is None or info.st_mtime is None):
                        continue
                    nuevos.append({
                        'nombre': info.filename, 'perfil': tipo, 'carpeta': clave,
                        'ubicacion': ruta, 'fecha': datetime.fromtimestamp(info.st_mtime).isoformat(),
                        'tamano': info.st_size,
                        'revision': _backup_revision_remota(info, posixpath.join(destino, info.filename), huella)
                    })
                carpetas_leidas += 1
                destinos.add(destino)
                backups.extend(nuevos)
            except OSError as exc:
                if exc.errno in (EACCES, EPERM):
                    avisos.append(tipo + ': el usuario SSH no puede leer ' + ruta + '.')
                elif exc.errno != ENOENT:
                    avisos.append(tipo + ': no se pudo leer esta carpeta por SFTP.')
        if not carpetas_leidas and not avisos:
            avisos.append('No se encontraron las carpetas habituales de backups en este servidor.')
        backups.sort(key=lambda item: (item['fecha'], item['nombre']), reverse=True)
        return {
            'estado': 'sin_acceso' if not carpetas_leidas and avisos else 'ok',
            'backups': backups, 'avisos': avisos, 'servidor_revision': huella
        }
    finally:
        try:
            sftp.close()
        finally:
            client.close()


def eliminar_backups_remotos(perfil, huella, seleccion):
    if not _backup_hex_seguro(huella) or not isinstance(seleccion, list) or not 1 <= len(seleccion) <= MAX_BACKUPS_PER_DELETE:
        raise ValueError('Volvé a consultar el servidor y seleccioná entre 1 y {} copias.'.format(MAX_BACKUPS_PER_DELETE))
    sftp, client, clave = _backup_conectar_remoto(perfil, huella)
    eliminados, fallidos = [], []
    try:
        with _BACKUP_DELETE_LOCK:
            lote = []
            vistos = set()
            for item in seleccion:
                try:
                    ruta, _ = _backup_entrada_remota(sftp, item, clave)
                except OSError:
                    raise FileNotFoundError('Una copia cambió o no se puede acceder. Volvé a consultar el servidor.')
                if ruta in vistos:
                    raise ValueError('La selección contiene un backup duplicado.')
                vistos.add(ruta)
                lote.append((ruta, item))
            for ruta, item in lote:
                fila = {'nombre': item['nombre'], 'perfil': _BACKUP_CARPETAS_REMOTAS[item['carpeta']][0], 'carpeta': item['carpeta']}
                try:
                    ruta_actual, _ = _backup_entrada_remota(sftp, item, clave)
                    if ruta_actual != ruta:
                        raise ValueError('Cambió la carpeta de la copia.')
                    sftp.remove(ruta)
                    eliminados.append(fila)
                except (OSError, ValueError):
                    fallidos.append(fila)
        return eliminados, fallidos
    finally:
        try:
            sftp.close()
        finally:
            client.close()


def abrir_backup_descarga(perfil, huella, item):
    """Entrega un flujo y una función para cerrar todos los recursos."""
    if perfil:
        if not _backup_hex_seguro(huella):
            raise ValueError('Volvé a consultar el servidor.')
        sftp, client, clave = _backup_conectar_remoto(perfil, huella)
        archivo = None

        def cerrar():
            for recurso in (archivo, sftp, client):
                if recurso is not None:
                    try:
                        recurso.close()
                    except Exception:
                        pass

        try:
            ruta, _ = _backup_entrada_remota(sftp, item, clave)
            archivo = sftp.open(ruta, 'rb', bufsize=128 * 1024)
            info = archivo.stat()
            if _backup_revision_remota(info, ruta, clave) != item['revision']:
                raise FileNotFoundError('La copia cambió.')
            return archivo, info.st_size, cerrar
        except Exception:
            cerrar()
            raise

    if (not isinstance(item, dict) or not _backup_nombre_valido(item.get('nombre'))
            or not _backup_hex_seguro(item.get('revision'))):
        raise ValueError('La copia seleccionada no es válida.')
    grupo = item.get('perfil')
    if grupo not in ('Provisioner', 'Issabel'):
        raise ValueError('La carpeta local no es válida.')
    ruta = os.path.join(_backup_directorios()[grupo], item['nombre'])
    if _backup_revision(_backup_regular(ruta)) != item['revision']:
        raise FileNotFoundError('La copia cambió.')
    archivo = open(ruta, 'rb')
    try:
        info = os.fstat(archivo.fileno())
        if not stat.S_ISREG(info.st_mode) or _backup_revision(info) != item['revision']:
            raise FileNotFoundError('La copia cambió.')
    except Exception:
        archivo.close()
        raise
    return archivo, info.st_size, archivo.close


def eliminar_backups_seleccionados(seleccion):
    """Valida todo el lote antes de borrar; reporta fallos de E/S por archivo."""
    if not isinstance(seleccion, list) or not 1 <= len(seleccion) <= MAX_BACKUPS_PER_DELETE:
        raise ValueError('Seleccioná entre 1 y {} backups.'.format(MAX_BACKUPS_PER_DELETE))

    carpetas = _backup_directorios()
    vistos = set()
    lote = []
    for item in seleccion:
        if not isinstance(item, dict):
            raise ValueError('La selección no es válida.')
        perfil, nombre, revision = (item.get('perfil'), item.get('nombre'), item.get('revision'))
        if (
            not isinstance(perfil, str) or perfil not in carpetas
            or not _backup_nombre_valido(nombre)
            or not isinstance(revision, str) or len(revision) != 64
            or any(c not in '0123456789abcdef' for c in revision)
        ):
            raise ValueError('La selección no es válida.')
        clave = (perfil, os.path.normcase(nombre))
        if clave in vistos:
            raise ValueError('La selección contiene un backup duplicado.')
        vistos.add(clave)
        lote.append((perfil, nombre, revision, os.path.join(carpetas[perfil], nombre)))

    def validar(ruta, revision):
        return _backup_revision(_backup_regular(ruta)) == revision

    eliminados, fallidos = [], []
    with _BACKUP_DELETE_LOCK:
        # No se toca ningún archivo si cambió uno de los confirmados.
        for perfil, nombre, revision, ruta in lote:
            try:
                vigente = validar(ruta, revision)
            except (OSError, ValueError):
                vigente = False
            if not vigente:
                raise FileNotFoundError('Una de las copias cambió o ya no está. Volvé a seleccionarlas.')

        for perfil, nombre, revision, ruta in lote:
            item = {'perfil': perfil, 'nombre': nombre}
            try:
                if not validar(ruta, revision):
                    raise ValueError('El archivo cambió.')
                os.unlink(ruta)
                eliminados.append(item)
            except (OSError, ValueError):
                logger.warning("No se pudo eliminar el backup seleccionado (%s)", perfil)
                fallidos.append(item)
    return eliminados, fallidos


def eliminar_backup(nombre, perfil_nombre=''):
    """Compatibilidad con la ruta individual; no adivina entre duplicados."""
    if not _backup_nombre_valido(nombre):
        return False, 'Nombre de backup no válido.'
    alias = {'_provisioner': 'Provisioner', 'Provisioner': 'Provisioner', 'Issabel': 'Issabel'}
    if not isinstance(perfil_nombre, str) or (perfil_nombre and perfil_nombre not in alias):
        return False, 'Carpeta de backup no válida.'
    candidatos = [b for b in listar_backups()
                  if b['nombre'] == nombre and (not perfil_nombre or b['perfil'] == alias[perfil_nombre])]
    if len(candidatos) != 1:
        return False, 'Backup no encontrado o ambiguo.'
    try:
        eliminados, _ = eliminar_backups_seleccionados(candidatos)
    except (OSError, ValueError):
        return False, 'No se pudo eliminar el backup.'
    return (True, 'Backup eliminado') if eliminados else (False, 'No se pudo eliminar el backup.')


def restaurar_backup(ruta_archivo, reiniciar_servicio=False):
    """Restaura un backup del provisioner"""
    try:
        if not os.path.exists(ruta_archivo):
            return False, "Archivo no encontrado"
        
        cmd = f"tar -xzf '{ruta_archivo}' -C /opt 2>&1"
        result = subprocess.run(cmd, shell=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=120)
        
        if result.returncode > 1:
            return False, f"Error extrayendo: {result.stderr.decode()[:200]}"
        
        if reiniciar_servicio:
            threading.Thread(
                target=lambda: (time.sleep(2), subprocess.run(['systemctl', 'restart', 'voip-provisioner'])),
                daemon=True
            ).start()
        
        return True, "Backup restaurado correctamente"
    except Exception as e:
        return False, str(e)

def cargar_programacion():
    config_path = os.path.join(BACKUP_DIR, '.schedule.json')
    try:
        if os.path.exists(config_path):
            with open(config_path, 'r') as f:
                return json.load(f)
    except Exception as e:
        logger.warning(f"Error cargando programación: {e}")
    return {'activo': False, 'frecuencia': 'diario', 'hora': '02:00', 'retencion_dias': 30}

def guardar_programacion(schedule):
    try:
        config_path = os.path.join(BACKUP_DIR, '.schedule.json')
        with open(config_path, 'w') as f:
            json.dump(schedule, f, indent=2)
        return True
    except Exception as e:
        logger.error(f"Error guardando programación: {e}")
        return False

# ============================================================
# SCHEDULER DE BACKUPS
# ============================================================

_scheduler_thread = None
_scheduler_lock = threading.Lock()
_scheduler_ejecutando = False
_scheduler_estado = {
    'activo': False,
    'ejecutando': False,
    'proxima_ejecucion': None,
    'proximo_ejecutado': None,
    'ultima_ejecucion': None,
    'ultimo_resultado': None,
    'ultimo_mensaje': None
}


def calcular_proxima_ejecucion(frecuencia, hora):
    """
    Calcula la próxima ejecución del backup.

    diario   -> todos los días a HH:MM
    semanal  -> mismo día de la semana a HH:MM
    mensual  -> día 1 del próximo mes a HH:MM
    """
    try:
        ahora = datetime.now()
        hora_dt = datetime.strptime(hora, '%H:%M')

        candidato = ahora.replace(
            hour=hora_dt.hour,
            minute=hora_dt.minute,
            second=0,
            microsecond=0
        )

        frecuencia = (frecuencia or 'diario').lower()

        if frecuencia == 'diario':
            if candidato <= ahora:
                candidato += timedelta(days=1)

        elif frecuencia == 'semanal':
            if candidato <= ahora:
                candidato += timedelta(days=7)

        elif frecuencia == 'mensual':
            # El scheduler no tiene día configurable.
            # Se usa el día 1 de cada mes.
            if ahora.month == 12:
                siguiente_mes = datetime(
                    ahora.year + 1, 1, 1,
                    hora_dt.hour, hora_dt.minute
                )
            else:
                siguiente_mes = datetime(
                    ahora.year,
                    ahora.month + 1,
                    1,
                    hora_dt.hour,
                    hora_dt.minute
                )

            candidato = siguiente_mes

        else:
            logger.warning(
                "Frecuencia de backup desconocida: %s",
                frecuencia
            )
            return None

        return candidato

    except Exception as e:
        logger.error(
            "Error calculando próxima ejecución: %s",
            e,
            exc_info=True
        )
        return None


def _limpiar_backups_antiguos(retencion_dias):
    """
    Elimina backups locales cuya antigüedad supere la retención.
    """
    try:
        dias = int(retencion_dias)
    except Exception:
        dias = 30

    if dias < 1:
        dias = 1

    limite = time.time() - (dias * 86400)
    eliminados = 0

    for carpeta in (
        PROVISIONER_BACKUP_DIR,
        ISSABEL_BACKUP_DIR
    ):
        if not os.path.isdir(carpeta):
            continue

        try:
            for nombre in os.listdir(carpeta):
                if not (
                    nombre.endswith('.tar.gz') or
                    nombre.endswith('.tgz')
                ):
                    continue

                ruta = os.path.join(carpeta, nombre)

                try:
                    if os.path.isfile(ruta):
                        if os.path.getmtime(ruta) < limite:
                            os.remove(ruta)
                            eliminados += 1
                            logger.info(
                                "Backup antiguo eliminado: %s",
                                ruta
                            )
                except Exception as e:
                    logger.warning(
                        "No se pudo eliminar backup antiguo %s: %s",
                        ruta,
                        e
                    )

        except Exception as e:
            logger.warning(
                "Error revisando retención en %s: %s",
                carpeta,
                e
            )

    return eliminados


def ejecutar_backup_programado():
    """
    Ejecuta inmediatamente el backup definido en .schedule.json.

    Retorna:
        (True, mensaje)
        (False, mensaje)
    """
    global _scheduler_ejecutando

    with _scheduler_lock:
        if _scheduler_ejecutando:
            return False, 'Ya hay un backup en ejecución'

        _scheduler_ejecutando = True
        _scheduler_estado['ejecutando'] = True

    try:
        schedule = cargar_programacion()

        if not schedule.get('activo', False):
            return False, 'La programación automática está desactivada'

        tipo = schedule.get('tipo', 'provisioner')
        perfil_nombre = schedule.get('perfil_nombre', '')
        destino = schedule.get('destino', 'local')

        inicio = datetime.now()

        if tipo == 'issabel':
            if not perfil_nombre:
                return False, 'No hay un perfil Issabel seleccionado'

            ok, mensaje, tamano = crear_backup(
                perfil_nombre=perfil_nombre,
                destino=destino
            )

        else:
            ok, mensaje, tamano = crear_backup(
                perfil_nombre='',
                destino='local'
            )

        retencion = schedule.get('retencion_dias', 30)
        eliminados = _limpiar_backups_antiguos(retencion)

        fin = datetime.now()

        if ok:
            texto = str(mensaje)

            if eliminados:
                texto += ' | Retención: {} backup(s) eliminado(s)'.format(
                    eliminados
                )

            _scheduler_estado['ultima_ejecucion'] = fin.isoformat()
            _scheduler_estado['ultimo_resultado'] = 'ok'
            _scheduler_estado['ultimo_mensaje'] = texto

            logger.info(
                "Backup programado completado en %s: %s",
                fin - inicio,
                texto
            )

            return True, texto

        _scheduler_estado['ultima_ejecucion'] = fin.isoformat()
        _scheduler_estado['ultimo_resultado'] = 'error'
        _scheduler_estado['ultimo_mensaje'] = str(mensaje)

        logger.error(
            "Backup programado falló: %s",
            mensaje
        )

        return False, str(mensaje)

    except Exception as e:
        mensaje = str(e)

        _scheduler_estado['ultima_ejecucion'] = datetime.now().isoformat()
        _scheduler_estado['ultimo_resultado'] = 'error'
        _scheduler_estado['ultimo_mensaje'] = mensaje

        logger.error(
            "Error ejecutando backup programado: %s",
            e,
            exc_info=True
        )

        return False, mensaje

    finally:
        with _scheduler_lock:
            _scheduler_ejecutando = False
            _scheduler_estado['ejecutando'] = False


def obtener_estado_scheduler():
    """
    Devuelve el estado actual del scheduler.
    """
    try:
        schedule = cargar_programacion()

        activo = bool(schedule.get('activo', False))

        proxima = calcular_proxima_ejecucion(
            schedule.get('frecuencia', 'diario'),
            schedule.get('hora', '02:00')
        )

        proxima_iso = None
        if proxima:
            proxima_iso = proxima.isoformat()

        _scheduler_estado['activo'] = activo
        _scheduler_estado['proxima_ejecucion'] = proxima_iso
        _scheduler_estado['proximo_ejecutado'] = proxima_iso

        estado = dict(_scheduler_estado)

        estado['frecuencia'] = schedule.get(
            'frecuencia',
            'diario'
        )

        estado['hora'] = schedule.get(
            'hora',
            '02:00'
        )

        estado['tipo'] = schedule.get(
            'tipo',
            'provisioner'
        )

        estado['perfil_nombre'] = schedule.get(
            'perfil_nombre',
            ''
        )

        estado['destino'] = schedule.get(
            'destino',
            'local'
        )

        estado['retencion_dias'] = schedule.get(
            'retencion_dias',
            30
        )

        return estado

    except Exception as e:
        logger.error(
            "Error obteniendo estado del scheduler: %s",
            e,
            exc_info=True
        )

        return {
            'activo': False,
            'ejecutando': False,
            'proxima_ejecucion': None,
            'proximo_ejecutado': None,
            'ultima_ejecucion': None,
            'ultimo_resultado': 'error',
            'ultimo_mensaje': str(e)
        }


def _scheduler_loop():
    """
    Hilo principal del scheduler de backups.

    La próxima ejecución se toma de proximo_ejecutado
    guardado en /opt/backup/.schedule.json.

    Cuando llega la hora:
      1. Ejecuta el backup.
      2. Calcula la próxima ejecución.
      3. Guarda nuevamente proximo_ejecutado.
    """
    logger.info("Scheduler de backups iniciado")

    ultima_clave = None

    while True:
        try:
            schedule = cargar_programacion()

            if not schedule.get('activo', False):
                time.sleep(30)
                continue

            frecuencia = schedule.get('frecuencia', 'diario')
            hora = schedule.get('hora', '02:00')

            ahora = datetime.now()

            # ---------------------------------------------------------
            # 1. Obtener la ejecución programada desde el archivo.
            # ---------------------------------------------------------
            proxima = None
            proxima_str = schedule.get('proximo_ejecutado')

            if proxima_str:
                try:
                    proxima = datetime.strptime(str(proxima_str).strip(), '%Y-%m-%dT%H:%M:%S')
                except Exception:
                    logger.warning(
                        "proximo_ejecutado inválido: %s",
                        proxima_str
                    )
                    proxima = None

            # ---------------------------------------------------------
            # 2. Si no existe una fecha válida, calcularla una vez.
            # ---------------------------------------------------------
            if proxima is None:
                proxima = calcular_proxima_ejecucion(
                    frecuencia,
                    hora
                )

                if proxima:
                    schedule['proximo_ejecutado'] = proxima.isoformat()

                    try:
                        guardar_programacion(schedule)
                    except Exception as e:
                        logger.error(
                            "No se pudo guardar proximo_ejecutado: %s",
                            e,
                            exc_info=True
                        )

            if not proxima:
                time.sleep(30)
                continue

            # ---------------------------------------------------------
            # 3. Si la ejecución llegó o quedó pendiente, ejecutar.
            # ---------------------------------------------------------
            if ahora >= proxima:

                clave = proxima.strftime('%Y-%m-%d %H:%M')

                # Evita ejecutar dos veces la misma programación.
                if clave != ultima_clave:

                    ultima_clave = clave

                    logger.info(
                        "Ejecutando backup programado: %s",
                        clave
                    )

                    ok, mensaje = ejecutar_backup_programado()

                    if ok:
                        logger.info(
                            "Backup programado completado: %s",
                            mensaje
                        )

                        # -------------------------------------------------
                        # 4. Calcular la siguiente ejecución.
                        #
                        # Como ya estamos dentro del horario programado,
                        # calcular_proxima_ejecucion() avanzará al siguiente
                        # día/semana/mes.
                        # -------------------------------------------------
                        siguiente = calcular_proxima_ejecucion(
                            frecuencia,
                            hora
                        )

                        if siguiente:
                            schedule['proximo_ejecutado'] = (
                                siguiente.isoformat()
                            )

                            try:
                                guardar_programacion(schedule)

                                logger.info(
                                    "Próximo backup programado: %s",
                                    siguiente.isoformat()
                                )

                            except Exception as e:
                                logger.error(
                                    "No se pudo guardar la próxima "
                                    "ejecución: %s",
                                    e,
                                    exc_info=True
                                )

                    else:
                        logger.error(
                            "Error en backup programado: %s",
                            mensaje
                        )

            time.sleep(30)

        except Exception as e:
            logger.error(
                "Error en loop del scheduler: %s",
                e,
                exc_info=True
            )

            time.sleep(30)


def iniciar_scheduler():
    """
    Inicia el scheduler una sola vez.
    """
    global _scheduler_thread

    with _scheduler_lock:
        if (
            _scheduler_thread is not None and
            _scheduler_thread.is_alive()
        ):
            return

        _scheduler_thread = threading.Thread(
            target=_scheduler_loop,
            name='backup-scheduler',
            daemon=True
        )

        _scheduler_thread.start()

        logger.info(
            "Scheduler de backups iniciado correctamente"
        )


# Arrancar automáticamente al cargar el módulo.
iniciar_scheduler()
