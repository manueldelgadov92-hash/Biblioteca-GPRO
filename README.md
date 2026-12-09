# Biblioteca Gerencia de Proyectos

Página de gestión de la Gerencia de Proyectos y biblioteca de documentos de seguridad.

- `index.html`: la página (publicada con GitHub Pages).
- `apps-script/Code.gs`: servicio que conecta la página con Google Drive y la planilla de control (se pega en la planilla: Extensiones > Apps Script).

Para conectar la página con Drive, pega la URL de la aplicación web (termina en `/exec`) en `API_URL` dentro de `index.html`. Sin esa URL la página funciona en modo demostración.
