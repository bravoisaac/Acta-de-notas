# Mapa dinámico

- Objetivo: aplicación Windows que cruza notas de una carpeta de Excel por matrícula y completa una copia del acta de alumnos pendientes.
- Proyecto inicial: carpeta vacía, sin aplicación ni convenciones previas.
- Tecnología: Python 3.12, interfaz nativa Tkinter, xlrd para lectura de .xls y XML/ZIP de biblioteca estándar para .xlsx.
- Entrada: `app.py`, acceso directo `Actas de notas.lnk` y ejecutable opcional generado con `build.ps1`.
- Flujo: elegir carpeta y destino → analizar → revisar coincidencias y conflictos → guardar únicamente la copia Excel.
- Componentes: selectores de archivos, filtros, tabla de revisión, resumen, exportación.
- Servicio: `actas/excel.py` lee formatos; `actas/matching.py` normaliza matrículas y resuelve coincidencias; `actas/export.py` modifica únicamente celdas de notas.
- Estado: análisis en memoria, invalidado al cambiar entradas u opciones. Análisis en segundo plano.
- Validaciones: formatos, encabezados, notas inválidas, matrículas ausentes, duplicados contradictorios, cambios de archivos desde el análisis y protección de originales.
- Sin API, servidor, cuentas ni envío de información.
- Archivos originales: solo lectura. Salida obligatoriamente distinta de los archivos de entrada.
- Riesgo: medio por datos académicos. Coincidencias ambiguas nunca se resuelven eligiendo una nota arbitraria.
- Pruebas: casos de normalización y conflicto; integración con los cuatro ejemplos; conservación de celdas y partes del Excel fuera de notas; apertura de interfaz y ejecutable.
- Entrega local: el acceso directo inicia Python/Tkinter con `runtime/tcl`; Windows bloqueó el ejecutable PyInstaller sin firma. No se modificó la política de Windows.

## Mejora visual

- Pantalla: `app.py`, interfaz Tkinter/ttk. Componentes visuales reutilizables en `actas/ui.py`.
- Flujo visual: pasos horizontales, dos tarjetas de archivos, opciones desplegables, resumen que filtra resultados y tabla con ayuda contextual.
- Estado y eventos: rutas, opciones, búsqueda, filtros, análisis en segundo plano y exportación existentes. Estados inicial, en proceso, sin resultados y guardado visibles.
- Estilos: colores suaves, tipografía Segoe UI, botones con foco visible y controles de al menos 36 píxeles. Distribución flexible desde 1000 × 740, con ayudas secundarias que se ocultan en ventanas de menor altura.
- Cambios permitidos: presentación, textos de ayuda, selección y filtrado visual. No se modifican `actas/excel.py`, `actas/matching.py` ni `actas/export.py`.
- Verificación: pruebas existentes y comprobación de interfaz, filtros y tamaños de ventana con los ejemplos originales.
- Revisión funcional: `checks/revisar_interfaz.py` comprueba controles visibles, búsqueda en segundo plano, tarjetas de filtro, estado sin coincidencias de búsqueda, detalle, atajo de teclado, opciones, invalidación del análisis y guardado de un solo Excel. Se verificó que el original queda intacto.

## Documentación y descarga

- Entrada pública: `README.md`, con descripción, enlace directo al ejecutable disponible en `bravoisaac/Acta-de-notas`, guía breve y desarrollo.
- Guía detallada: `LEEME.md`, enlazada desde el README.
- Descarga verificada: `dist/Actas de notas.exe` existe en la rama remota `main`; el repositorio no tiene releases publicados al momento de redactar esta sección.
- Alcance: documentación; no se modifica el funcionamiento ni se publica una nueva versión de la aplicación.

## Guardado sin archivos auxiliares visibles

- Objetivo: guardar únicamente el acta Excel en la ubicación elegida, sin CSV ni configuración al lado.
- Exportación: `actas/export.py` guarda y verifica solo el `.xlsx`; conserva la escritura temporal y la protección contra sobrescritura.
- Preferencias: `actas/settings.py` recuerda las rutas en la carpeta de datos del usuario, fuera del escritorio y de la carpeta del ejecutable. Admite lectura de la configuración local anterior.
- Interfaz: `app.py` y `actas/window.py` informan el guardado de un solo documento y mantienen el detalle del cruce en pantalla.
- Dependencias afectadas: pruebas de exportación y configuración, revisión de interfaz, documentación y ejecutable de distribución.
- Originales y reglas del cruce: no se modifican.
- Limpieza solicitada: eliminar solamente los dos archivos auxiliares del escritorio identificados por el usuario, una vez validada la nueva versión.

## Tabla ampliable

- Superficie: `actas/window.py`, tabla de revisión y botones de su encabezado.
- Comportamiento: el botón Ampliar tabla oculta las secciones superiores y dedica el espacio a la lista. Volver a vista normal o Esc restaura la distribución; F11 alterna ambas vistas.
- Estado: se reutiliza la misma tabla, búsqueda y filtros; no se recrean filas al alternar y se conserva la selección y el desplazamiento.
- Acciones disponibles: guardar y abrir el acta permanecen accesibles en el pie de ventana.
- Sin cambios en lectura, cruce, exportación ni preferencias.
- Validación: revisión de interfaz en ambos tamaños y modos, con conservación de selección, filtros y desplazamiento.
- Empaquetado: `build.ps1` indica las rutas de Tcl/Tk locales cuando están disponibles para incluir la interfaz gráfica incluso al compilar fuera del entorno habitual. La política de Windows puede bloquear la ejecución del `.exe` sin firma; el acceso directo al código mantiene disponible la app.
- Descarga: el README identifica la versión con tabla ampliable y usa el identificador del ejecutable en el enlace para evitar reutilizar una descarga anterior en caché.
