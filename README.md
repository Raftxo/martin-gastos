
## app.py — Servidor Flask para la web app de gastos de tacógrafo.

### DESCRIPCIÓN GENERAL
-------------------
Esta aplicación web permite cargar un CSV de actividades de tacógrafo,
mapear regiones desconocidas a ciudades, añadir actividades manuales
(opcionalmente) y generar un informe de gastos en Excel/PDF.

La aplicación usa `fill_excel_v10_nov26.py`: si encuentra un descanso
continuo de 9 horas o más dentro de una inserción de tarjeta, cierra la
jornada al inicio del descanso y crea la siguiente al terminarlo. El desayuno
se aplica si la primera jornada del día empieza antes de las 07:30 o si
comienza fuera de Pinto. `fill_excel_v9.py` se conserva como adaptador con el
comportamiento histórico por defecto; ambas versiones usan el motor compartido
`fill_excel_core.py`.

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

### CONFIGURACIÓN LOCAL
-----------------------
Los mapeos personales se guardan en `local_config/`, carpeta excluida de Git.
En una instalación nueva, crea esa carpeta y copia los ejemplos:

    New-Item -ItemType Directory -Force local_config
    Copy-Item destinos.json.EXAMPLE local_config\destinos.json
    Copy-Item trucks.json.EXAMPLE local_config\trucks.json

La aplicación creará o actualizará esos ficheros locales al guardar destinos
y matrículas. No subas los ficheros de `local_config/` al repositorio público.

### DEPENDENCIAS
------------
- Flask
- fill_excel_v10_nov26 y fill_excel_core (módulos locales)
- Plantillas Excel en ./excel_templates
