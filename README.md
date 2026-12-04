# Actas de notas

Aplicación de escritorio para Windows que busca notas en una carpeta de Excel y completa un acta de alumnos pendientes usando el **número de matrícula**.

Selecciona tus archivos, revisa las coincidencias y guarda una copia del acta con las notas encontradas. Los archivos originales se conservan intactos.

## Descargar la app

### [Descargar la app actualizada para Windows (.exe)](https://raw.githubusercontent.com/bravoisaac/Acta-de-notas/main/dist/Actas%20de%20notas.exe?v=42bfff548b38)

**Windows de 64 bits · Aproximadamente 12,2 MB · Sin instalador**

Esta versión incluye **Ampliar tabla**, los atajos **F11 / Esc** y el guardado de un solo Excel, sin reportes CSV ni configuración junto al acta.

1. Descarga el archivo **Actas de notas.exe**.
2. Guárdalo en una carpeta de tu equipo donde tengas permiso de escritura.
3. Ábrelo con doble clic y selecciona tus Excel.

El ejecutable incluye el entorno necesario para la app: no requiere instalar Python ni Microsoft Excel para procesar los archivos. El cruce se realiza en tu equipo y funciona sin conexión a internet. Para abrir el acta generada necesitas un programa compatible con `.xlsx`.

También puedes consultar el [archivo en GitHub](https://github.com/bravoisaac/Acta-de-notas/blob/main/dist/Actas%20de%20notas.exe).

**Compatibilidad con Windows:** el ejecutable no cuenta con firma digital y puede quedar bloqueado en equipos con políticas de Control de aplicaciones. En el equipo de desarrollo está disponible el acceso directo local **Actas de notas.lnk**. Ese acceso directo depende de la carpeta y del entorno preparados en ese equipo; para ejecutar el proyecto en otro equipo, consulta [Ejecución desde el código](#ejecución-desde-el-código).

## Qué puedes hacer

- Buscar notas en archivos `.xls` y `.xlsx`, con la opción de incluir subcarpetas.
- Cruzar los datos por matrícula, sin depender del orden de las filas.
- Ver las notas listas, las matrículas sin coincidencia y los casos que necesitan revisión.
- Buscar alumnos por nombre o matrícula y filtrar pulsando las tarjetas de resumen.
- Consultar el archivo, la hoja y la celda de donde salió cada nota.
- Ampliar la tabla para ver más alumnos, conservando la búsqueda, los filtros y la selección.
- Guardar un acta completada sin archivos adicionales junto al Excel.

## Cómo usarla

1. **Elige los archivos.** Selecciona la carpeta con las notas y el Excel de alumnos pendientes que quieres completar.
2. **Busca las notas.** Pulsa **Buscar notas** y espera el resultado.
3. **Revisa las coincidencias.** Usa el buscador o las tarjetas **Notas listas**, **Sin coincidencia** y **Necesitan revisión**. Selecciona un alumno para consultar el detalle.
4. **Guarda tu acta.** Pulsa **Guardar acta como…** y elige un nombre nuevo.
5. **Consulta el resultado.** Se guarda únicamente el documento Excel. Puedes abrirlo con **Abrir resultado**; los pendientes y el origen de cada nota se consultan en la pantalla de revisión.

Para ver más alumnos a la vez, pulsa **Ampliar tabla** en el encabezado de la lista. Se ocultan los controles superiores y la tabla ocupa el espacio disponible. El buscador, los filtros y los botones para guardar siguen accesibles. Pulsa **Volver a vista normal** para recuperar la pantalla completa.

**Atajos:** `Ctrl + F` lleva al buscador. `F11` alterna la tabla ampliada y `Esc` vuelve a la vista normal. **Limpiar** restablece la búsqueda y los filtros.

## Excel compatibles

| Archivo | Formato | Encabezados necesarios |
| --- | --- | --- |
| Archivos de origen con las notas | `.xls` o `.xlsx` | `N° MATRÍCULA` y `NOTA FINAL` |
| Acta de alumnos pendientes | `.xlsx` | `NUM_MATRICULA` o `N° MATRÍCULA` |

En el destino, la app completa **NOTA DE EGRESO** o **NOTA FINAL**. Si no existe una columna de notas, agrega **NOTA DE EGRESO** al final de la hoja.

- Las notas deben estar entre **1 y 7**. Se admite coma o punto decimal.
- Los encabezados deben estar dentro de las primeras 50 filas de la hoja.
- No se admiten destinos `.xls`, `.xlsm` ni archivos cifrados.
- Los formatos de referencia son los libros **R EGRESO PROM** y **AlumnosConSituacionesPendientes**.

## Opciones de búsqueda

Desde **Opciones de búsqueda…** puedes cambiar estas preferencias:

| Opción | Comportamiento inicial |
| --- | --- |
| Buscar también dentro de subcarpetas | Desactivada. Solo busca en la carpeta seleccionada. |
| Convertir las fórmulas en notas fijas | Activada. Escribe los valores encontrados; si no hay una nota válida, elimina la fórmula y deja la celda en blanco. |
| Reemplazar las notas escritas a mano | Desactivada. Conserva los valores que ya estaban escritos. |

Si una matrícula tiene **notas diferentes**, la app la señala para revisión y no elige una al azar. Si una nota está vacía, tiene un error o queda fuera de la escala, también se informa. Los duplicados con la misma nota válida pueden completarse y sus orígenes quedan registrados.

## Archivos generados

Al guardar, se crea únicamente el acta con el nombre y la ubicación que elijas:

```text
Mi_acta_completada.xlsx
```

No se genera un reporte CSV ni se deja `config.json` en el escritorio o junto al ejecutable. Las últimas rutas usadas se recuerdan en `%LOCALAPPDATA%\ActasDeNotas\config.json`, dentro de la carpeta de datos de la aplicación.

Durante la exportación se usa un archivo temporal para verificar las notas antes de guardar. Se elimina al finalizar la operación, tanto si tiene éxito como si ocurre un error.

La app impide sobrescribir los originales o una salida que ya exista. Si cambias un Excel o agregas archivos después de buscar, debes volver a ejecutar la búsqueda antes de guardar.

## Ejecución desde el código

Necesitas **Python 3.12 con Tkinter** en Windows. Descarga o clona este repositorio y, desde su carpeta, ejecuta:

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

Para crear un acceso directo en esa carpeta, después de preparar el entorno:

```powershell
powershell -File .\preparar-acceso.ps1
```

El acceso directo incluido en el repositorio apunta al equipo de desarrollo. Genera uno nuevo si usas otra ubicación o equipo.

## Generar el ejecutable

Desde un entorno de desarrollo preparado en Windows:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
powershell -File .\build.ps1
```

El proceso ejecuta las pruebas y genera **`dist/Actas de notas.exe`**.

Para ejecutar únicamente las pruebas del cruce y la exportación:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

## Más información

- [Guía detallada de uso y conservación del Excel](LEEME.md).
- [Mapa del proyecto](MAPA_PROYECTO.md).
- [Repositorio en GitHub](https://github.com/bravoisaac/Acta-de-notas).
