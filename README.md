# VoIP Provisioner — Descargas oficiales

Este repositorio contiene los instaladores públicos y los archivos permitidos para actualizaciones incrementales. El repositorio completo del código y la configuración interna permanece privado.

## Actualización de Windows: prefijo por troncal

En **Monitoreo → Clase de servicio** o **Ruteo externo → Clase de servicio**, elegí en cada troncal si el `9` se envía, se quita o se reemplaza. Se sigue marcando `9` en el teléfono. Si no cambiás la opción, se conserva el `9`.

Aplicá el parche en **Configuración → Mantenimiento → Buscar actualizaciones** y reiniciá la app. No requiere reinstalar. Si configurás un reemplazo, editá esas clases con una versión que admita esta opción.

## Descargas

La edición normal de **Windows de 64 bits** usa WebView2 en la misma ventana de VoIP Provisioner. Las descargas de Android y Windows de 32 bits no cambian.

| Plataforma | Descarga |
|---|---|
| Android 32 bits (ARM) | [Descargar APK](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/preview-current/VoIPProvisioner-Android-32bit.apk) |
| Android 64 bits (ARM) | [Descargar APK](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/preview-current/VoIPProvisioner-Android-64bit.apk) |
| Windows 32 bits — Instalador | [Descargar Setup EXE](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/preview-current/VoIPProvisioner-Setup-Windows-32-bit.exe) |
| Windows 64 bits — Instalador | [Descargar Setup EXE](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/windows-x64-webview2-b28526d/VoIPProvisioner-Setup-Windows-64-bit.exe) |
| Windows 32 bits — Portable | [Descargar ZIP](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/preview-current/VoIPProvisioner-Windows-32-bit.zip) |
| Windows 64 bits — Portable | [Descargar ZIP](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/windows-x64-webview2-b28526d/VoIPProvisioner-Windows-64-bit.zip) |
| Windows 64 bits — Actualizar instalación existente | [Descargar ZIP pequeño](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/windows-x64-webview2-b28526d/Actualizar-VoIPProvisioner-Windows-64-bit.zip) |
| Verificación de Windows 64 bits | [SHA256SUMS.txt](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/windows-x64-webview2-b28526d/SHA256SUMS.txt) |
| Verificación de Android y Windows 32 bits | [SHA256SUMS.txt](https://github.com/carcjb-code/Voip-provisioner-downloads/releases/download/preview-current/SHA256SUMS.txt) |

## Instalación Windows

1. Descargá el instalador que corresponda a tu arquitectura (32 o 64 bits).
2. Ejecutalo y leé/aceptá los Términos y Condiciones.
3. La instalación conserva los datos de usuario bajo `%APPDATA%\VoIP_Provisioner`, incluso al actualizar o desinstalar.
4. El programa usa una interfaz local; no abre el puerto 8080 como servicio de red.

Los paquetes ZIP son versiones portables: extraé su contenido y ejecutá `VoIPProvisioner.exe`.

## Actualizaciones y advertencias

- Las descargas son públicas; el código fuente y la configuración interna no se publican.
- El actualizador de Mantenimiento consulta los manifiestos públicos de Android y Windows. Los cambios compatibles de Python, interfaz y plantillas se pueden aplicar incrementalmente; los cambios nativos requieren descargar el paquete completo. Android siempre solicita confirmar la instalación del APK.
- No utilices compilaciones de prueba en centrales de producción sin validarlas primero en un entorno de laboratorio.
- Antes de reinstalar o cambiar una versión, exportá los perfiles de servidor y comprobá que puedan restaurarse.

## Publicaciones

[Ver versiones, notas y archivos](https://github.com/carcjb-code/Voip-provisioner-downloads/releases).
