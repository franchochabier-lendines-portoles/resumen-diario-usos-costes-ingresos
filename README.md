# Resumen diario de usos, costes e ingresos (B2B y PPU)

Script para Google Apps Script que centraliza en un único Google Sheet el seguimiento diario de usos de un servicio (con su coste asociado) y de dos formatos de ingresos (B2B y "pago por uso"/PPU), generando tanto matrices históricas como hojas de acumulados con diferencial diario, y enviando un correo de resumen.

## Qué hace

Cada día, procesa hasta tres informes distintos que llegan por correo como adjuntos Excel:

1. **Usos y costes**: filtra los usos del día anterior, calcula su coste según una tabla de precios por servicio, y actualiza cuatro hojas: usos del día, costes del día, usos acumulados por categoría y costes acumulados por categoría (con diferencial respecto al día anterior).
2. **Ingresos B2B (matriz)**: crea/actualiza una matriz "cliente × fecha" con los importes de cada día, insertando las columnas de fecha en orden cronológico. En la primera ejecución carga todo el histórico disponible en el informe; en las siguientes, solo el día anterior.
3. **Ingresos B2B (acumulado)**: hoja con el total acumulado y el diferencial diario por cliente/categoría.
4. **Ingresos PPU (matriz)**: igual que el punto 2 pero para el modelo de ingresos por promocode.
5. **Ingresos PPU (acumulado)**: igual que el punto 3 pero para PPU.
6. **Correo de resumen**: si algún proceso encontró datos nuevos, envía un único correo con los cuatro resúmenes acumulados (costes, usos, ingresos B2B, ingresos PPU) con los diferenciales en verde/rojo, y un enlace opcional a un dashboard externo.

Todos los procesos son independientes entre sí: si uno falla, los demás continúan y el error queda registrado en el log y (para Usos) reflejado en el proceso principal.

## Requisitos previos

- Una carpeta de Google Drive donde se guardará (o ya existe) el Google Sheet centralizado.
- Los tres informes deben llegar por correo como adjuntos Excel (`.xlsx`/`.xls`), cada uno con un asunto y prefijo de archivo identificables.
- El servicio avanzado **Drive API** habilitado en el proyecto de Apps Script.

## Instalación

1. Crea un proyecto nuevo en [script.google.com](https://script.google.com).
2. Copia el contenido de `Codigo.gs` en el editor.
3. Habilita el servicio avanzado **Drive API**: Editor → Servicios (icono "+") → busca "Drive API" → Añadir.
4. Rellena la configuración general al principio del archivo:
   - `FINAL_REPORT_FOLDER_ID`: ID de la carpeta de Drive donde se guardará el Sheet centralizado.
   - `EMAIL_DESTINO` / `EMAIL_CC_RESUMEN`: destinatarios del correo de resumen.
   - `ENLACE_DASHBOARD`: opcional, enlace a un dashboard externo que se incluye en el resumen.
5. Configura `GMAIL_QUERY_USOS`, `GMAIL_QUERY_INGRESOS_B2B` / `ATTACHMENT_NAME_INGRESOS_B2B_STARTS_WITH` y `GMAIL_QUERY_INGRESOS_PPU` / `ATTACHMENT_NAME_INGRESOS_PPU_STARTS_WITH` con el asunto y prefijo de adjunto reales de cada informe.
6. Ajusta los índices de columna (`..._COLUMN_INDEX`) de cada informe a la estructura real de tus Excel — recuerda que el script elimina algunas columnas iniciales antes de leer los datos (`deleteColumn`), así que los índices son relativos a la tabla ya recortada.
7. Rellena `COSTES_SERVICIOS` con el nombre real de cada servicio y su coste unitario.
8. Rellena `PROMOCODE_CATEGORIAS` con tus categorías reales y los promocodes que pertenecen a cada una (se usa tanto para usos/costes como para agrupar ingresos). Si necesitas consolidar varios nombres de cliente en una misma categoría en la matriz de ingresos B2B, ajusta también `consolidarClienteIngresos()`.
9. La primera vez que ejecutes la función, Google te pedirá autorizar permisos de Gmail, Sheets y Drive.

## Activador (ejecución automática)

En el editor de Apps Script, ve a **Activadores** (icono de reloj) y crea uno para `procesarInformesDiarios`, con periodicidad diaria (después de la hora a la que sueles recibir los tres informes). También puedes ejecutarlo manualmente con el botón ▶️ para probarlo.

## Notas

- El código incluido en este repositorio usa **identificadores y valores genéricos** (`Servicio 1`, `Categoria 1`, `PROMOCODE_CATEGORIA1_A`, `TU_ID_CARPETA_DRIVE`, asuntos de correo, etc.) en lugar de los nombres de servicios/partners y datos reales del entorno original. Sustitúyelos por los tuyos antes de ejecutar.
- Las hojas "matriz" (Ingresos B2B e Ingresos PPU) guardan el histórico completo columna a columna; las hojas "acumulado" solo guardan el total acumulado y el diferencial del último día por fila, sin histórico de columnas por fecha.
- Si cambias los servicios o categorías después de la primera ejecución, las filas ya creadas en las hojas de acumulados no se renombran automáticamente: hazlo manualmente si hace falta.
