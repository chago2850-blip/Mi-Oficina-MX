# Correcciones de 0.22 tras las pruebas del usuario: menú contextual de imagen, efectos por categoría y pestaña Grabar
D = {
'Cambiar imagen…': 'Change Picture…', 'Traer adelante': 'Bring Forward', 'Enviar atrás': 'Send Backward',
'Hipervínculo…': 'Link…', 'Guardar como imagen…': 'Save as Picture…', 'Nombre y texto alternativo…': 'Name and Alt Text…',
'Restablecer tamaño original': 'Reset Picture Size', 'Tamaño y posición…': 'Size and Position…', 'Formato de imagen…': 'Format Picture…',
'Relleno y borde…': 'Fill and Border…', 'Formato de forma…': 'Format Shape…', 'Línea…': 'Line…',
'Imagen guardada': 'Picture saved', 'Imagen': 'Picture',
'Efectos de entrada': 'Entrance Effects', 'Efectos de énfasis': 'Emphasis Effects', 'Trayectorias': 'Motion Paths',
'Efectos de salida': 'Exit Effects', 'Salida del objeto': 'Object Exit',
'Grabar': 'Record', 'Grabar presentación': 'Record Slide Show', 'Insertar contenido': 'Insert Content', 'Cámara en vivo': 'Cameo',
'Narración e intervalos': 'Narration and Timings', 'Guardar': 'Save', 'Exportar a video': 'Export to Video',
}

# ya traducidas en otros archivos: se conservan esas versiones
for _k in ['Cambiar imagen…','Traer adelante','Enviar atrás','Nombre y texto alternativo…','Formato de imagen…','Formato de forma…','Línea…','Imagen','Grabar','Grabar presentación','Cámara en vivo','Guardar','Exportar a video']:
    D.pop(_k, None)
