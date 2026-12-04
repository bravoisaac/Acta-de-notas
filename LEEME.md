# Actas de notas

Aplicación de escritorio para Windows. Lee los Excel de una carpeta, busca cada alumno por número de matrícula y escribe su nota final en una copia del archivo de alumnos pendientes. Funciona sin instalar Excel y sin conexión a internet.

En este equipo quedó preparada con un acceso directo que usa el entorno Python ya disponible. Conserva la carpeta del proyecto completa para que el acceso siga funcionando. El `.exe` generado en `dist` está bloqueado por el Control de aplicaciones de Windows de este equipo; usa el acceso directo. No se modificó la seguridad de Windows. Para distribuir un `.exe` independiente en equipos con esa política se necesita una firma o un mecanismo de distribución aceptado por su administrador.

## Uso

1. Abre **Actas de notas.lnk** con doble clic en la carpeta del proyecto. Las rutas de los ejemplos ya están cargadas.
2. Elige la carpeta con los archivos de notas de egreso. Admite `.xls` y `.xlsx`.
3. Elige el archivo de alumnos pendientes en formato `.xlsx`.
4. Pulsa **Buscar notas**. Revisa las coincidencias, busca un alumno o pulsa una de las tarjetas de resumen para filtrar por notas listas, sin coincidencia o casos que necesitan revisión. Al seleccionar una fila puedes ver el archivo, la hoja y la celda de origen.
5. Pulsa **Guardar acta como…** y elige un nombre nuevo.
6. Se guarda únicamente el Excel completado. **Abrir resultado** abre el documento en el programa asociado de tu equipo. Los pendientes se consultan en la tabla de revisión.

La aplicación conserva los originales. No permite sobrescribirlos ni reemplazar una salida que ya exista. Si cambias un Excel o agregas archivos después de analizar, debes volver a analizar.

## Formatos reconocidos

- Origen: encabezados **N° MATRÍCULA** y **NOTA FINAL**, como en los archivos R EGRESO PROM. Busca encabezados en las primeras 50 filas de cada hoja y lee todas las hojas que los contengan. Las hojas vacías se omiten.
- Destino: encabezado **NUM_MATRICULA** o **N° MATRÍCULA**. Completa **NOTA DE EGRESO** o **NOTA FINAL**. Si no hay columna de notas, agrega **NOTA DE EGRESO** después de la última columna.
- Los nombres se usan para revisar. La coincidencia se hace por matrícula.
- Elimina espacios de la matrícula y admite diferencias entre mayúsculas y minúsculas. Conserva ceros iniciales de matrículas guardadas como texto. No busca aproximaciones ni usa el RUN como reemplazo.
- Notas numéricas entre **1 y 7**, incluidos los extremos. Admite coma o punto decimal. Mantiene la precisión del origen.

## Opciones y resultados

Abre **Opciones de búsqueda…** para ajustar el comportamiento. Los tres pasos de la parte superior indican en qué etapa estás. Las ayudas secundarias se ocultan al reducir la ventana para dar más espacio a la tabla.

- **Buscar también dentro de subcarpetas**: busca también en las carpetas interiores.
- **Convertir las fórmulas en notas fijas**: activado inicialmente. Convierte las fórmulas de la columna de notas en valores fijos. Cuando no hay coincidencia válida, la fórmula se elimina y la celda queda en blanco. El detalle de la fila explica el motivo. Desactívalo para conservar las fórmulas existentes.
- **Reemplazar las notas escritas a mano**: desactivado inicialmente. Las notas o textos ingresados manualmente se conservan. Si difieren del origen, aparecen como **Se conserva la nota actual**. Actívalo si quieres sustituirlos cuando haya una coincidencia válida.
- **Notas diferentes**: una matrícula tiene notas diferentes en los archivos de origen. La app no elige una automáticamente.
- **Revisar nota de origen**: hay una nota vacía, con error o fuera de la escala. También se bloquea el cruce cuando una de varias apariciones de la matrícula tiene una nota inválida.
- **Sin coincidencia**: la matrícula no aparece en la carpeta. No se inventa una nota.
- **Ya está completada**: la nota existente coincide con el origen.
- Si los duplicados tienen la misma nota válida, se puede completar y se registran todos los orígenes.

Puedes buscar por nombre o matrícula. **Ctrl + F** lleva al buscador y **Limpiar** restablece los filtros. Las tarjetas de resumen también se pueden enfocar con Tab y activar con Enter o Espacio.

**Ampliar tabla** dedica el espacio de la ventana a la lista de alumnos, ocultando las secciones superiores. La misma tabla conserva la búsqueda, los filtros, la selección y el desplazamiento. Puedes guardar y abrir el acta desde esta vista. Usa **Volver a vista normal** o **Esc** para regresar; **F11** alterna las dos vistas.

No se generan reportes CSV. El estado de cada alumno, la nota y el archivo/hoja/celda de origen permanecen disponibles en la pantalla de revisión durante la sesión.

## Conservación del libro

La exportación modifica únicamente las celdas de la columna de notas y, si corresponde, su encabezado y el límite del rango de la hoja. Mantiene estilos de las celdas existentes y copia sin cambios las demás partes del archivo: otras hojas, formatos, anchos, impresión y relaciones. Los vínculos externos ya existentes se conservan, aunque las fórmulas de notas reemplazadas dejan de necesitarlos. No ejecuta macros ni calcula fórmulas de los archivos de origen: usa el valor guardado en el archivo. Si el origen contiene fórmulas sin un valor guardado, la nota queda pendiente de revisión.

Los acentos dañados que ya existen en los datos originales se conservan. No admite destinos `.xls`, `.xlsm`, archivos cifrados, cambios de formato arbitrarios ni actas con varias columnas de notas candidatas. Si el formato cambia, adapta primero los encabezados en una copia.

Las últimas rutas usadas se guardan en `%LOCALAPPDATA%\ActasDeNotas\config.json`, dentro de los datos de la aplicación. No se crea una configuración en el escritorio ni junto al ejecutable. No se guardan nombres de alumnos ni notas en esa configuración. Si no se pueden recordar las rutas, puedes seguir usando la app durante la sesión.

El archivo temporal utilizado para verificar el Excel se limpia al terminar, tanto si el guardado tiene éxito como si falla.

## Desarrollo

Se requiere Python 3.12 con Tkinter. Desde esta carpeta:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\.venv\Scripts\python.exe app.py
```

Para ejecutar las pruebas y generar el ejecutable:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

Mapa del proyecto: `MAPA_PROYECTO.md`. No necesita servidor, cuentas ni base de datos.

Si mueves el proyecto completo, vuelve a crear el acceso con `preparar-acceso.ps1`. El entorno `.venv` usa el Python instalado por Codex; si ese entorno se elimina o cambia de ubicación, debes recrear `.venv` con Python 3.12 y las dependencias indicadas arriba. La carpeta `runtime/tcl` incluye los componentes gráficos para que la app encuentre sus recursos al abrirse desde Windows.
