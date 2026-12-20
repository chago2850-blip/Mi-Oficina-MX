# 0.24: Obtener datos desde SQLite, pestaña Vista de Calcula Datos como la de Excel y complementos
import glob as _g, os as _o, runpy as _r

D = {
# ---------------------------------------------------------------- SQLite
'Desde una base de datos SQLite…': 'From SQLite Database…', 'Base de datos SQLite': 'SQLite database', 'Navegador SQLite': 'SQLite Navigator',
'Tablas y vistas': 'Tables and views', 'Consulta SQL': 'SQL query', 'Ejecutar vista previa': 'Run preview', 'Cargar': 'Load', 'Transformar datos': 'Transform Data',
'Marca una o varias tablas para cargarlas': 'Check one or more tables to load them',
'Solo lectura: la consulta trabaja sobre una copia; el archivo original no cambia.': 'Read-only: the query runs on a copy; the original file is not changed.',
'La base de datos no tiene tablas; puedes escribir una consulta SQL.': 'The database has no tables; you can write an SQL query.',
'El archivo no es una base de datos SQLite': 'The file is not an SQLite database', 'No se pudo cargar el motor SQLite': 'Could not load the SQLite engine',
'Editar SQL del origen': 'Edit source SQL', 'Consulta SQL del origen': 'Source SQL query', '{0} tablas cargadas ({1} filas)': '{0} tables loaded ({1} rows)',
'vista previa de {0}': 'preview of {0}',
# ---------------------------------------------------------------- Vista
'Regla': 'Ruler', 'Celda de enfoque': 'Focus Cell', 'Navegación': 'Navigation', 'Organizar todo': 'Arrange All', 'Dividir': 'Split', 'Ocultar': 'Hide', 'Mostrar': 'Unhide',
'Ver en paralelo': 'View Side by Side', 'Desplazamiento sincrónico': 'Synchronous Scrolling', 'Restablecer posición': 'Reset Window Position',
'Cambiar ventanas': 'Switch Windows', 'Pantalla completa': 'Full Screen', 'Macros': 'Macros',
'La regla se ve en la vista Diseño de página.': 'The ruler shows in Page Layout view.', 'Buscar elementos': 'Search items', 'Rango de datos {0}': 'Data range {0}',
'Contraer': 'Collapse', 'Expandir': 'Expand', 'Gráfico': 'Chart', 'Imagen': 'Picture', 'Forma': 'Shape', 'Tabla': 'Table',
'Dividir horizontalmente (arriba y abajo)': 'Split horizontally (top and bottom)', 'Dividir verticalmente (izquierda y derecha)': 'Split vertically (left and right)', 'Quitar división': 'Remove Split',
'Arrastra para mover la división; doble clic para quitarla': 'Drag to move the split; double-click to remove it',
'Ventana dividida: cada panel se desplaza por separado. Vuelve a pulsar Dividir para quitar la división.': 'Window split: each pane scrolls on its own. Click Split again to remove it.',
'Organizar ventanas': 'Arrange Windows', 'Organizar': 'Arrange', 'Mosaico': 'Tiled', 'Cascada': 'Cascade', 'Solo las ventanas de Calcula Datos': 'Only Calcula Datos windows',
'Solo hay una ventana abierta.': 'Only one window is open.', 'No disponible aquí.': 'Not available here.',
'Ventana oculta. Para volver a verla usa Vista → Mostrar en otra ventana o abre la app desde Mi Oficina MX.': 'Window hidden. To see it again use View → Unhide in another window or open the app from Mi Oficina MX.',
'No hay ventanas ocultas.': 'There are no hidden windows.', 'Mostrar la ventana': 'Unhide window', 'No hay otras ventanas': 'No other windows',
'Abre otro libro u otra ventana para verlos en paralelo.': 'Open another workbook or window to view them side by side.',
'Comparar en paralelo': 'Compare Side by Side', 'Comparar en paralelo con': 'Compare side by side with', 'Primero elige Ver en paralelo.': 'Choose View Side by Side first.',
'Pantalla completa: pulsa Esc para salir.': 'Full screen: press Esc to exit.',
# macros
'Grabar macro': 'Record Macro', 'Grabar macro…': 'Record Macro…', 'Detener grabación': 'Stop Recording', 'Ver macros…': 'View Macros…', 'Ver macros': 'View Macros', 'Acercar al 100 %': 'Zoom to 100%', 'Restablecer posición de la ventana': 'Reset Window Position', 'Usar referencias relativas': 'Use Relative References',
'Nombre de la macro': 'Macro name', 'Tecla de método abreviado: Ctrl+Mayús+Alt+ (una letra, opcional)': 'Shortcut key: Ctrl+Shift+Alt+ (one letter, optional)', 'Tecla: Ctrl+Mayús+Alt+': 'Key: Ctrl+Shift+Alt+',
'Usar referencias relativas (repetir a partir de la celda activa)': 'Use relative references (repeat from the active cell)',
'Ya existe una macro llamada {0}. ¿Reemplazarla?': 'A macro named {0} already exists. Replace it?',
'Grabando: lo que hagas en la hoja se guardará en la macro. Pulsa Detener grabación al terminar.': 'Recording: what you do on the sheet is saved in the macro. Click Stop Recording when done.',
'Grabando «{0}» · {1} pasos': 'Recording “{0}” · {1} steps', 'No se está grabando ninguna macro.': 'No macro is being recorded.',
'La macro no tenía pasos y no se guardó.': 'The macro had no steps and was not saved.', 'Macro {0} guardada con {1} pasos.': 'Macro {0} saved with {1} steps.',
'Detén la grabación antes de ejecutar una macro.': 'Stop recording before running a macro.', 'La macro se sale de la hoja desde esta celda.': 'From this cell the macro goes off the sheet.',
'La macro {0} se detuvo en el paso {1}: {2}': 'Macro {0} stopped at step {1}: {2}', 'Macro {0}': 'Macro {0}', 'Seleccionar {0}': 'Select {0}', 'Escribir «{0}»': 'Type “{0}”',
'Escribir «{0}» en {1}': 'Type “{0}” in {1}', 'Comando {0}{1}': 'Command {0}{1}', 'relativa': 'relative', 'Macros de este libro': 'Macros in this workbook', 'Pasos': 'Steps',
'Este libro no tiene macros. Usa Grabar macro para crear una.': 'This workbook has no macros. Use Record Macro to create one.', 'Ejecutar': 'Run',
'El cambio se aplica a la próxima grabación.': 'The change applies to the next recording.', 'Eliminar macro': 'Delete Macro',
# ---------------------------------------------------------------- complementos
'Complementos': 'Add-ins', 'Obtener complementos': 'Get Add-ins', 'Mis complementos': 'My Add-ins', 'Administrar complementos…': 'Manage Add-ins…',
'Instalar complemento desde archivo…': 'Install Add-in from File…', 'Instalar desde archivo…': 'Install from file…', 'Instalar complemento': 'Install Add-in', 'Elegir archivo…': 'Choose file…',
'Activado': 'On', 'Desactivado': 'Off', 'Activar {0}': 'Turn on {0}', 'Incluido en Mi Oficina MX': 'Included with Mi Oficina MX', 'Instalado · versión {0}': 'Installed · version {0}',
'Abrir': 'Open', 'Quitar': 'Remove', 'No hay complementos.': 'There are no add-ins.', 'Complemento': 'Add-in',
'Complemento {0} instalado': 'Add-in {0} installed', 'Complemento {0} quitado': 'Add-in {0} removed', 'Este complemento es para otra app de la suite.': 'This add-in is for another app in the suite.',
'En Android solo están disponibles los complementos incluidos.': 'On Android only the included add-ins are available.',
'¿Cómo hago mi propio complemento?': 'How do I make my own add-in?',
'Un complemento es una página HTML. Puede ser un solo archivo .html o una carpeta con manifest.json e index.html. Se abre en un panel a la derecha y usa la API MiOficina:': 'An add-in is an HTML page: a single .html file or a folder with manifest.json and index.html. It opens in a pane on the right and uses the MiOficina API:',
'En manifest.json: id, name, description, version, author, apps (["calcula", "escribiente"]) y entry (index.html). Por seguridad, el complemento no puede leer tus archivos ni usar el resto de la suite.': 'In manifest.json: id, name, description, version, author, apps (["calcula", "escribiente"]) and entry (index.html). For safety, the add-in cannot read your files or use the rest of the suite.',
'Elige el archivo .html del complemento o el manifest.json de su carpeta.': 'Choose the add-in .html file or the manifest.json in its folder.',
'Instala solo complementos de personas en las que confías. Se ejecutan aislados: no pueden abrir tus archivos, pero sí ver y cambiar el documento abierto cuando los usas.': 'Only install add-ins from people you trust. They run isolated: they cannot open your files, but they can see and change the open document while you use them.',
'Método desconocido: {0}': 'Unknown method: {0}', '{0} no está disponible en esta app': '{0} is not available in this app', 'Demasiados datos': 'Too much data',
'El rango es demasiado grande': 'The range is too large', 'Rango no válido: {0}': 'Invalid range: {0}',
'Complemento de Mi Oficina MX': 'Mi Oficina MX add-in', 'El archivo manifest.json no es válido.': 'The manifest.json file is not valid.', 'El complemento necesita un id válido.': 'The add-in needs a valid id.',
'No se encontró la página del complemento ({0}).': 'The add-in page was not found ({0}).', 'La carpeta del complemento pesa más de 20 MB.': 'The add-in folder is larger than 20 MB.',
'El archivo del complemento es demasiado grande.': 'The add-in file is too large.', 'Elige un archivo .html o un manifest.json.': 'Choose an .html file or a manifest.json.',
# incluidos
'Funciones para México': 'Functions for Mexico', 'Herramientas de texto': 'Text Tools', 'Selector de fecha': 'Date Picker', 'Datos de ejemplo': 'Sample Data', 'Cantidad con letra': 'Amount in Words',
'Agrega NUMLETRAS (cantidad con letra para cheques y facturas), VALIDARRFC y VALIDARCURP a las fórmulas.': 'Adds NUMLETRAS (amount in words for checks and invoices), VALIDARRFC and VALIDARCURP to formulas.',
'Cantidad con letra en la celda de al lado': 'Amount in words in the next cell', 'Selecciona una celda con una cantidad.': 'Select a cell with an amount.',
'Limpia el texto de las celdas seleccionadas: quitar acentos, espacios de más, extraer números y agregar texto al inicio o al final.': 'Cleans the text of the selected cells: remove accents and extra spaces, keep only numbers, and add text at the start or end.',
'Quitar acentos': 'Remove accents', 'Quitar espacios de más': 'Remove extra spaces', 'Dejar solo los números': 'Keep only numbers', 'Agregar texto al inicio o al final…': 'Add text at the start or end…',
'Agregar texto': 'Add Text', 'Al inicio': 'At the start', 'Al final': 'At the end', '{0} celdas cambiadas': '{0} cells changed',
'Un calendario en un panel para escribir fechas en la celda activa con un clic.': 'A calendar in a pane to type dates in the active cell with one click.',
'Insertar fecha': 'Insert Date', 'Hoy': 'Today', 'Mes anterior': 'Previous month', 'Mes siguiente': 'Next month',
'Haz clic en un día para escribirlo en la celda activa.': 'Click a day to type it in the active cell.', 'Haz clic en un día para escribirlo donde está el cursor.': 'Click a day to type it at the cursor.',
'Inserta una tabla de ventas de ejemplo para practicar fórmulas, tablas dinámicas y gráficos.': 'Inserts a sample sales table to practice formulas, PivotTables and charts.', 'Insertar datos de ejemplo': 'Insert sample data',
'Escribe una cantidad con letra, como en cheques, recibos y oficios: $1,234.56 (MIL DOSCIENTOS TREINTA Y CUATRO PESOS 56/100 M.N.).': 'Writes an amount in Spanish words, as on Mexican checks, receipts and letters: $1,234.56 (MIL DOSCIENTOS TREINTA Y CUATRO PESOS 56/100 M.N.).',
'Insertar cantidad con letra…': 'Insert amount in words…', 'Cantidad': 'Amount', 'Moneda': 'Currency', 'Pesos (M.N.)': 'Pesos (MXN)', 'Dólares (USD)': 'Dollars (USD)', 'Solo el número': 'Number only',
'Escribir también la cantidad con número': 'Also write the amount in figures', 'Escribe una cantidad válida.': 'Type a valid amount.',
'Un calendario en un panel para escribir fechas completas (20 de diciembre de 2026) donde está el cursor.': 'A calendar in a pane to type full dates (20 de diciembre de 2026) at the cursor.',
'Quita acentos o espacios de más en el texto seleccionado.': 'Removes accents or extra spaces in the selected text.', 'Quitar acentos de la selección': 'Remove accents from selection',
'Quitar espacios de más en la selección': 'Remove extra spaces in selection', 'Selecciona el texto primero.': 'Select the text first.', 'No hubo cambios.': 'No changes.',
'Se cambió el texto seleccionado ({0} caracteres).': 'The selected text was changed ({0} characters).',
'Escribe una cantidad con letra, como en cheques y facturas (complemento Funciones para México).': 'Writes an amount in Spanish words, as on checks and invoices (Functions for Mexico add-in).',
'VERDADERO si el RFC tiene formato, fecha y dígito verificador correctos (complemento Funciones para México).': 'TRUE if the RFC (Mexican tax ID) has a valid format, date and check digit (Functions for Mexico add-in).',
'VERDADERO si la CURP tiene formato y dígito verificador correctos (complemento Funciones para México).': 'TRUE if the CURP (Mexican population ID) has a valid format and check digit (Functions for Mexico add-in).',
}
RULES = []

# no se cambian las traducciones que ya existen en otros archivos (en-41 también carga este archivo:
# la marca evita que se carguen uno al otro sin fin)
if not _o.environ.get('MIOFICINA_I18N_42'):
    _o.environ['MIOFICINA_I18N_42'] = '1'
    try:
        _me = _o.path.abspath(__file__)
        for _f in _g.glob(_o.path.join(_o.path.dirname(_me), 'en-*.py')):
            if _o.path.abspath(_f) == _me:
                continue
            for _k in _r.run_path(_f).get('D', {}):
                D.pop(_k, None)
    finally:
        del _o.environ['MIOFICINA_I18N_42']
