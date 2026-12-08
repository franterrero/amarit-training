# Portal de Capacitación · Amarit Logistics

Programa de capacitación del SGCS · OEA de Amarit Logistics.
Preparado por Audit · TD-ACT, asesor externo.

## Arquitectura
- `index.html`: portal estático publicado con GitHub Pages.
- `apps-script/Code.gs`: backend en Google Apps Script sobre una hoja de Google Sheets. El banco de preguntas vive **solo en la hoja**, nunca en este repositorio.

## Puesta en marcha
1. Crea una hoja de Google Sheets llamada "Amarit · Capacitación SGCS-OEA". Ve a Extensiones > Apps Script y pega `Code.gs`.
2. Ejecuta `setup()` una vez y autoriza los permisos.
3. Completa las hojas:
   - **Personal:** correo, nombre, cargo, área y Activo = SI.
   - **Modulos:** 01 | Seguridad OEA | título | ID de YouTube | Publicado = SI.
   - **Banco:** pega el CSV del módulo (`banco_modulo01.csv`).
4. Despliega la aplicación web desde Implementar > Nueva implementación > Aplicación web, con "Ejecutar como: Yo" y "Acceso: Cualquier usuario". Copia la URL `/exec`.
5. En `index.html`, reemplaza `PASTE_APPS_SCRIPT_URL` por esa URL.

## Operación
- **Restablecer una contraseña:** ejecuta `resetPassword('correo')`. El usuario vuelve a registrarse y no pierde su progreso.
- **Registros:** la hoja *Registros* tiene una fila por intento, con la estructura del F-RH-011.
- **Módulos no publicados:** aparecen como "Próximamente" y no bloquean a los siguientes.
