
## app.py — Servidor Flask para la web app de gastos de tacógrafo.

### DESCRIPCIÓN GENERAL
-------------------
Esta aplicación web permite cargar un CSV de actividades de tacógrafo,
mapear regiones desconocidas a ciudades, añadir actividades manuales
(opcionalmente) y generar un informe de gastos en Excel/PDF.

### FLUJO TÍPICO DE USO
-------------------
1. El usuario abre http://localhost:5000 en el navegador.
2. Selecciona un archivo CSV de actividades y una plantilla Excel.
3. La app analiza el CSV y detecta regiones desconocidas.
4. El usuario completa el mapeo de regiones → ciudades.
5. La app genera el Excel, convierte a PDF y muestra una vista previa.

### RUTAS PRINCIPALES
-----------------
- GET  /              : Página principal (index.html).
- GET  /api/templates : Lista las plantillas Excel disponibles.
- POST /api/analyze   : Recibe el CSV y devuelve regiones desconocidas.
- POST /api/generate  : Recibe el formulario completo y genera Excel/PDF.
- GET  /outputs/<f>   : Sirve los archivos generados.

## CÓMO EJECUTAR
-------------
    cd web_app
    python app.py

El servidor arranca en http://localhost:5000 y, al iniciarse, abre
automáticamente el navegador en esa dirección.

### DEPENDENCIAS
------------
- Flask
- fill_excel_v9 (módulo local)
- Plantillas Excel en ./excel_templates
