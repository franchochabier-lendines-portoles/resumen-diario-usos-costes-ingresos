/**
 * @OnlyCurrentDoc
 * Este script procesa informes diarios desde Gmail para generar resúmenes de usos, costes,
 * y varios formatos de ingresos (B2B y PPU), incluyendo matrices y acumulados diarios.
 *
 * PROCESOS:
 * 1. Usos de servicios: Filtra y calcula costes de los usos del día anterior.
 * 2. Ingresos del Market (B2B Matriz): Crea/actualiza una matriz de importes por cliente y fecha, ordenada cronológicamente.
 * 3. Ingresos Acumulados (B2B Acumulado): Actualiza una hoja con totales acumulados y diferenciales diarios para B2B.
 * 4. Ingresos PPU (Matriz): Crea/actualiza una matriz de importes por promocode y fecha, ordenada cronológicamente.
 * 5. Ingresos PPU (Acumulado): Actualiza una hoja con totales acumulados y diferenciales diarios para PPU.
 *
 * Finalmente, actualiza las hojas de cálculo y envía un correo con el resumen si hay datos nuevos.
 */
// --- CONFIGURACIÓN GENERAL ---
const FINAL_REPORT_FOLDER_ID = 'TU_ID_CARPETA_DRIVE';
const FINAL_SHEET_NAME = 'Reporte Centralizado de Usos';
const EMAIL_DESTINO = 'tu_correo@tudominio.com';
const EMAIL_CC_RESUMEN = 'correo_area_interna@tudominio.com'; // CC opcional del correo de resumen
const ENLACE_DASHBOARD = 'TU_ENLACE_A_DASHBOARD'; // Opcional: enlace a un dashboard (Looker Studio, etc.)
// --- CONFIGURACIÓN INFORME DE USOS Y COSTES ---
const GMAIL_QUERY_USOS = 'subject:"TU_ASUNTO_INFORME_USOS" has:attachment';
const REPORT_SHEET_NAME = 'Resumen Diario Usos';
const COSTES_SHEET_NAME = 'Resumen de los Costes';
const USOS_ACUMULADOS_SHEET_NAME = 'Resumen de Usos Acumulados';
const COSTES_ACUMULADOS_SHEET_NAME = 'Resumen de Coste Acumulado';
const FECHA_COLUMN_INDEX = 0;
const PROMOCODE_COLUMN_INDEX = 7;
const SERVICIO_COLUMN_INDEX = 10;
// --- CONFIGURACIÓN INFORME DE INGRESOS B2B ---
const GMAIL_QUERY_INGRESOS_B2B = 'subject:"TU_ASUNTO_INFORME_INGRESOS_B2B" has:attachment';
const ATTACHMENT_NAME_INGRESOS_B2B_STARTS_WITH = 'TU_PREFIJO_ADJUNTO_INGRESOS_B2B';
const INGRESOS_B2B_MATRIZ_SHEET_NAME = 'Ingresos del Market';
const INGRESOS_B2B_ACUMULADO_SHEET_NAME = 'Ingresos Acumulados';
// Índices de columna en el excel de ingresos DESPUÉS de eliminar A y C
const B2B_FECHA_COLUMN_INDEX = 11;
const B2B_CLIENTE_COLUMN_INDEX = 5;
const B2B_IMPORTE_COLUMN_INDEX = 12;
// --- CONFIGURACIÓN INFORME INGRESOS PPU ---
const GMAIL_QUERY_INGRESOS_PPU = 'subject:"TU_ASUNTO_INFORME_INGRESOS_PPU" has:attachment';
const ATTACHMENT_NAME_INGRESOS_PPU_STARTS_WITH = 'TU_PREFIJO_ADJUNTO_INGRESOS_PPU';
const INGRESOS_PPU_SHEET_NAME = 'Ingresos PPU';
const INGRESOS_PPU_ACUMULADO_SHEET_NAME = 'Ingresos PPU Acumulado';
// Índices de columna en el excel PPU DESPUÉS de eliminar A y C
const PPU_FECHA_COLUMN_INDEX = 1;
const PPU_PROMOCODE_COLUMN_INDEX = 9;
const PPU_IMPORTE_COLUMN_INDEX = 13;
// --- DATOS DE NEGOCIO ---
const COSTES_SERVICIOS = {
  'Servicio 1': 0, 'Servicio 2': 0, 'Servicio 3': 0,
  'Servicio 4': 0, 'Servicio 5': 0, 'Servicio 6': 0
};
const PROMOCODE_CATEGORIAS = {
    'Categoria 1': ['PROMOCODE_CATEGORIA1_A', 'PROMOCODE_CATEGORIA1_B', 'PROMOCODE_CATEGORIA1_C'],
    'Categoria 2': ['PROMOCODE_CATEGORIA2_A'],
    'Categoria 3': ['PROMOCODE_CATEGORIA3_A'],
    'Categoria 4': ['PROMOCODE_CATEGORIA4_A', 'PROMOCODE_CATEGORIA4_B'],
    'Categoria 5': ['PROMOCODE_CATEGORIA5_A', 'PROMOCODE_CATEGORIA5_B', 'PROMOCODE_CATEGORIA5_C', 'PROMOCODE_CATEGORIA5_D'],
    'Categoria 6': ['PROMOCODE_CATEGORIA6_A']
};
/**
 * Función principal que orquesta el procesamiento de todos los informes diarios.
 */
function procesarInformesDiarios() {
  Logger.log("--- INICIANDO EJECUCIÓN COMPLETA ---");
  let datosNuevos = [];
  try {
    let statusUsos = procesarUsosYCostes();
    datosNuevos.push(statusUsos);
    Logger.log(`Resultado de procesarUsosYCostes: ${statusUsos}`);
    let statusB2BMatriz = procesarIngresosB2BMatriz();
    datosNuevos.push(statusB2BMatriz);
    Logger.log(`Resultado de procesarIngresosB2BMatriz: ${statusB2BMatriz}`);

    let statusB2BAcumulado = procesarIngresosB2BAcumulado();
    datosNuevos.push(statusB2BAcumulado);
    Logger.log(`Resultado de procesarIngresosB2BAcumulado: ${statusB2BAcumulado}`);
    let statusPPUMatriz = procesarIngresosPPU();
    datosNuevos.push(statusPPUMatriz);
    Logger.log(`Resultado de procesarIngresosPPU (Matriz): ${statusPPUMatriz}`);
    let statusPPUAcumulado = procesarIngresosPPUAcumulado();
    datosNuevos.push(statusPPUAcumulado);
    Logger.log(`Resultado de procesarIngresosPPUAcumulado: ${statusPPUAcumulado}`);
    if (datosNuevos.some(status => status === true)) {
        Logger.log("Se encontraron datos nuevos en al menos un informe, se procederá a enviar el correo.");
        enviarCorreoResumen();
    } else {
        Logger.log('No se enviará correo porque no se encontraron datos nuevos en ningún informe.');
    }
  } catch (e) {
    Logger.log(`ERROR FATAL en el proceso principal: ${e.toString()}\nStack: ${e.stack}`);
    console.error(`Ha ocurrido un error en el proceso principal: ${e.toString()}\nStack: ${e.stack}`);
  }
  Logger.log("--- EJECUCIÓN COMPLETA FINALIZADA ---");
}
/**
 * Procesa el informe de Usos y Costes.
 */
function procesarUsosYCostes() {
  let tempSpreadsheet;
  let datosNuevosEncontrados = false;
  try {
    console.log('Iniciando búsqueda de informe de USOS en Gmail...');
    const threads = GmailApp.search(GMAIL_QUERY_USOS, 0, 1);
    if (threads.length === 0) { console.log('No se encontraron correos de USOS.'); return false; }
    const message = threads[0].getMessages()[0];
    const attachment = message.getAttachments()[0];
    if (!attachment) { console.log('ERROR: No se encontró archivo adjunto en correo de USOS.'); return false; }

    const tempFile = Drive.Files.insert({ title: '[Temp] ' + attachment.getName(), mimeType: MimeType.GOOGLE_SHEETS }, attachment.copyBlob());
    tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
    const tempSheet = tempSpreadsheet.getSheets()[0];
    if (!tempSheet) { return false; }
    tempSheet.deleteRows(1, 14);
    tempSheet.deleteColumn(3);
    tempSheet.deleteColumn(1);
    const values = tempSheet.getDataRange().getValues();
    const counts = {};
    const ayer = new Date();
    ayer.setDate(ayer.getDate() - 1);
    ayer.setHours(0, 0, 0, 0);
    const ayerTimestamp = ayer.getTime();

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const fechaCell = row[FECHA_COLUMN_INDEX];
      let fechaFila = null;
      if (typeof fechaCell === 'string' && fechaCell.includes('/')) {
        try {
          const datePart = fechaCell.split(',')[0].trim();
          const parts = datePart.split('/');
          fechaFila = new Date(parts[2], parts[1] - 1, parts[0]);
        } catch (e) { continue; }
      } else if (fechaCell instanceof Date) {
        fechaFila = new Date(fechaCell);
      }
      if (fechaFila && !isNaN(fechaFila)) {
        fechaFila.setHours(0, 0, 0, 0);
        if (fechaFila.getTime() === ayerTimestamp) {
          const promoCode = row[PROMOCODE_COLUMN_INDEX];
          const servicio = row[SERVICIO_COLUMN_INDEX];
          if (promoCode && servicio) {
            datosNuevosEncontrados = true;
            const key = promoCode + '|||' + servicio;
            counts[key] = (counts[key] || 0) + 1;
          }
        }
      }
    }

    if (datosNuevosEncontrados) {
      actualizarHojaUsos(counts);
      actualizarHojaDeCostes(counts);
      actualizarHojaUsosAcumulados(counts);
      actualizarHojaCostesAcumulados(counts);
    }
    return datosNuevosEncontrados;
  } catch (e) {
    Logger.log(`ERROR procesando USOS: ${e.toString()}\nStack: ${e.stack}`);
    return false;
  } finally {
    if (tempSpreadsheet) { Drive.Files.remove(tempSpreadsheet.getId()); }
  }
}
/**
 * Procesa el informe B2B para la matriz "Ingresos del Market".
 * Si la hoja es nueva, carga todo el historial del archivo. Si ya existe, solo carga los datos de ayer.
 */
function procesarIngresosB2BMatriz() {
    let tempSpreadsheet;
    let datosNuevosEncontrados = false;
    try {
        const sheet = obtenerHojaIngresosB2BMatriz();
        const isFirstRun = sheet.getLastColumn() <= 1; // Comprueba si solo existe la columna de cabecera de clientes

        console.log(`Iniciando búsqueda de informe B2B (Matriz). ¿Primera ejecución?: ${isFirstRun}`);
        const threads = GmailApp.search(GMAIL_QUERY_INGRESOS_B2B, 0, 1);
        if (threads.length === 0) { return false; }
        const message = threads[0].getMessages()[0];
        const attachment = message.getAttachments().find(att => att.getName().startsWith(ATTACHMENT_NAME_INGRESOS_B2B_STARTS_WITH));
        if (!attachment) { return false; }
        const tempFile = Drive.Files.insert({ title: '[Temp] ' + attachment.getName(), mimeType: MimeType.GOOGLE_SHEETS }, attachment.copyBlob());
        tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
        const tempSheet = tempSpreadsheet.getSheets()[0];
        if (!tempSheet) { return false; }
        tempSheet.deleteRows(1, 11);
        tempSheet.deleteColumn(3);
        tempSheet.deleteColumn(1);
        const values = tempSheet.getDataRange().getValues();
        const ingresosB2B = {};
        const ayer = new Date();
        ayer.setDate(ayer.getDate() - 1);
        ayer.setHours(0, 0, 0, 0);
        const ayerTimestamp = ayer.getTime();
        for (let i = 1; i < values.length; i++) {
            const row = values[i];
            const fechaCell = row[B2B_FECHA_COLUMN_INDEX];
            let fechaFila = null;
            if (fechaCell instanceof Date) {
                fechaFila = new Date(fechaCell);
            } else if (typeof fechaCell === 'string' && fechaCell.includes('/')) {
                try {
                    const datePart = fechaCell.split(',')[0];
                    const parts = datePart.split('/');
                    fechaFila = new Date(parts[2], parts[1] - 1, parts[0]);
                } catch (e) { continue; }
            }
            if (fechaFila && !isNaN(fechaFila)) {
                fechaFila.setHours(0, 0, 0, 0);

                // Si es la primera ejecución, procesa todo. Si no, solo lo de ayer.
                if (isFirstRun || fechaFila.getTime() === ayerTimestamp) {
                    const clienteOriginal = row[B2B_CLIENTE_COLUMN_INDEX];
                    const importe = row[B2B_IMPORTE_COLUMN_INDEX];
                    if (clienteOriginal && typeof importe === 'number') {
                        const clienteConsolidado = consolidarClienteIngresos(clienteOriginal);
                        const fechaKey = Utilities.formatDate(fechaFila, Session.getScriptTimeZone(), 'dd/MM/yyyy');

                        if (!ingresosB2B[clienteConsolidado]) ingresosB2B[clienteConsolidado] = {};
                        if (!ingresosB2B[clienteConsolidado][fechaKey]) ingresosB2B[clienteConsolidado][fechaKey] = 0;

                        ingresosB2B[clienteConsolidado][fechaKey] += importe;
                    }
                }
            }
        }
        if (Object.keys(ingresosB2B).length > 0) {
            datosNuevosEncontrados = true;
            actualizarHojaIngresosB2BMatriz(ingresosB2B);
        }
        return datosNuevosEncontrados;
    } catch (e) {
        Logger.log(`ERROR procesando INGRESOS B2B (Matriz): ${e.toString()}\nStack: ${e.stack}`);
        return false;
    } finally {
        if (tempSpreadsheet) { Drive.Files.remove(tempSpreadsheet.getId()); }
    }
}
/**
 * Procesa el informe de Ingresos B2B para la hoja de ACUMULADOS.
 */
function procesarIngresosB2BAcumulado() {
    let tempSpreadsheet;
    let datosNuevosEncontrados = false;
    try {
        console.log('Iniciando búsqueda de informe de INGRESOS B2B (Acumulado) en Gmail...');
        const threads = GmailApp.search(GMAIL_QUERY_INGRESOS_B2B, 0, 1);
        if (threads.length === 0) {
            actualizarHojaIngresosB2BAcumulado({});
            return false;
        }
        const message = threads[0].getMessages()[0];
        const attachment = message.getAttachments().find(att => att.getName().startsWith(ATTACHMENT_NAME_INGRESOS_B2B_STARTS_WITH));
        if (!attachment) {
            actualizarHojaIngresosB2BAcumulado({});
            return false;
        }
        const tempFile = Drive.Files.insert({ title: '[Temp] ' + attachment.getName(), mimeType: MimeType.GOOGLE_SHEETS }, attachment.copyBlob());
        tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
        const tempSheet = tempSpreadsheet.getSheets()[0];
        if (!tempSheet) { return false; }
        tempSheet.deleteRows(1, 11);
        tempSheet.deleteColumn(3);
        tempSheet.deleteColumn(1);
        const values = tempSheet.getDataRange().getValues();
        const ingresosDelDiaAnterior = {};
        const ayer = new Date();
        ayer.setDate(ayer.getDate() - 1);
        ayer.setHours(0, 0, 0, 0);
        const ayerTimestamp = ayer.getTime();
        for (let i = 1; i < values.length; i++) {
            const row = values[i];
            const fechaCell = row[B2B_FECHA_COLUMN_INDEX];
            let fechaFila = null;
            if (fechaCell instanceof Date) {
                fechaFila = new Date(fechaCell);
            } else if (typeof fechaCell === 'string' && fechaCell.includes('/')) {
                try {
                    const datePart = fechaCell.split(',')[0];
                    const parts = datePart.split('/');
                    fechaFila = new Date(parts[2], parts[1] - 1, parts[0]);
                } catch (e) { continue; }
            }
            if (fechaFila && !isNaN(fechaFila)) {
                fechaFila.setHours(0, 0, 0, 0);
                if (fechaFila.getTime() === ayerTimestamp) {
                    const clienteOriginal = row[B2B_CLIENTE_COLUMN_INDEX];
                    const importe = row[B2B_IMPORTE_COLUMN_INDEX];
                    if (clienteOriginal && typeof importe === 'number') {
                        const clienteConsolidado = consolidarClienteIngresos(clienteOriginal);
                        ingresosDelDiaAnterior[clienteConsolidado] = (ingresosDelDiaAnterior[clienteConsolidado] || 0) + importe;
                    }
                }
            }
        }

        actualizarHojaIngresosB2BAcumulado(ingresosDelDiaAnterior);
        if (Object.keys(ingresosDelDiaAnterior).length > 0) {
            datosNuevosEncontrados = true;
        }
        return datosNuevosEncontrados;
    } catch (e) {
        Logger.log(`ERROR procesando INGRESOS B2B (Acumulado): ${e.toString()}\nStack: ${e.stack}`);
        return false;
    } finally {
        if (tempSpreadsheet) { Drive.Files.remove(tempSpreadsheet.getId()); }
    }
}
/**
 * Procesa el informe PPU para la matriz.
 * Si la hoja es nueva, carga todo el historial. Si ya existe, solo carga los datos de ayer.
 */
function procesarIngresosPPU() {
    let tempSpreadsheet;
    let datosNuevosEncontrados = false;
    try {
        const sheet = obtenerHojaIngresosPPU();
        const isFirstRun = sheet.getLastColumn() <= 1;
        console.log(`Iniciando búsqueda de informe PPU (Matriz). ¿Primera ejecución?: ${isFirstRun}`);
        const threads = GmailApp.search(GMAIL_QUERY_INGRESOS_PPU, 0, 1);
        if (threads.length === 0) { return false; }
        const message = threads[0].getMessages()[0];
        const attachment = message.getAttachments().find(att => att.getName().startsWith(ATTACHMENT_NAME_INGRESOS_PPU_STARTS_WITH));
        if (!attachment) { return false; }

        const tempFile = Drive.Files.insert({ title: '[Temp] ' + attachment.getName(), mimeType: MimeType.GOOGLE_SHEETS }, attachment.copyBlob());
        tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
        const tempSheet = tempSpreadsheet.getSheets()[0];
        if (!tempSheet) { return false; }
        tempSheet.deleteRows(1, 14);
        tempSheet.deleteColumn(3);
        tempSheet.deleteColumn(1);
        const values = tempSheet.getDataRange().getValues();
        const ingresosPPU = {};
        const ayer = new Date();
        ayer.setDate(ayer.getDate() - 1);
        ayer.setHours(0, 0, 0, 0);
        const ayerTimestamp = ayer.getTime();
        for (let i = 1; i < values.length; i++) {
            const row = values[i];
            if (!row || row.length < PPU_IMPORTE_COLUMN_INDEX) continue;

            const fechaCell = row[PPU_FECHA_COLUMN_INDEX];
            let fechaFila = null;
            if (fechaCell instanceof Date) {
                fechaFila = fechaCell;
            } else if (typeof fechaCell === 'string' && fechaCell.includes('/')) {
                try {
                    const datePart = fechaCell.split(' ')[0];
                    const parts = datePart.split('/');
                    fechaFila = new Date(parts[2], parts[1] - 1, parts[0]);
                } catch(e) { continue; }
            }
            if (fechaFila && !isNaN(fechaFila)) {
                fechaFila.setHours(0, 0, 0, 0);

                // Si es la primera ejecución, procesa todo. Si no, solo lo de ayer.
                if (isFirstRun || fechaFila.getTime() === ayerTimestamp) {
                    const promoCode = row[PPU_PROMOCODE_COLUMN_INDEX];
                    const importeCell = row[PPU_IMPORTE_COLUMN_INDEX];
                    if (promoCode && importeCell) {
                        try {
                            const importeNumerico = parseFloat(String(importeCell).replace("EUR", "").replace(",", "."));
                            if (!isNaN(importeNumerico)) {
                                const fechaKey = Utilities.formatDate(fechaFila, Session.getScriptTimeZone(), 'dd/MM/yyyy');
                                if (!ingresosPPU[promoCode]) ingresosPPU[promoCode] = {};
                                if (!ingresosPPU[promoCode][fechaKey]) ingresosPPU[promoCode][fechaKey] = 0;
                                ingresosPPU[promoCode][fechaKey] += importeNumerico;
                            }
                        } catch(e) { continue; }
                    }
                }
            }
        }

        if (Object.keys(ingresosPPU).length > 0) {
            datosNuevosEncontrados = true;
            actualizarHojaIngresosPPU(ingresosPPU);
        }
        return datosNuevosEncontrados;
    } catch (e) {
        Logger.log(`ERROR procesando INGRESOS PPU (Matriz): ${e.toString()}\nStack: ${e.stack}`);
        return false;
    } finally {
        if (tempSpreadsheet) { Drive.Files.remove(tempSpreadsheet.getId()); }
    }
}
/**
 * Procesa el informe de Ingresos PPU para la hoja de ACUMULADOS.
 */
function procesarIngresosPPUAcumulado() {
    let tempSpreadsheet;
    let datosNuevosEncontrados = false;
    try {
        console.log('Iniciando búsqueda de informe de INGRESOS PPU (Acumulado) en Gmail...');
        const threads = GmailApp.search(GMAIL_QUERY_INGRESOS_PPU, 0, 1);
        if (threads.length === 0) {
            actualizarHojaIngresosPPUAcumulado({});
            return false;
        }
        const message = threads[0].getMessages()[0];
        const attachment = message.getAttachments().find(att => att.getName().startsWith(ATTACHMENT_NAME_INGRESOS_PPU_STARTS_WITH));
        if (!attachment) {
            actualizarHojaIngresosPPUAcumulado({});
            return false;
        }
        const tempFile = Drive.Files.insert({ title: '[Temp] ' + attachment.getName(), mimeType: MimeType.GOOGLE_SHEETS }, attachment.copyBlob());
        tempSpreadsheet = SpreadsheetApp.openById(tempFile.id);
        const tempSheet = tempSpreadsheet.getSheets()[0];
        if (!tempSheet) { return false; }
        tempSheet.deleteRows(1, 14);
        tempSheet.deleteColumn(3);
        tempSheet.deleteColumn(1);
        const values = tempSheet.getDataRange().getValues();
        const ingresosDelDiaAnterior = {};
        const ayer = new Date();
        ayer.setDate(ayer.getDate() - 1);
        ayer.setHours(0, 0, 0, 0);
        const ayerTimestamp = ayer.getTime();
        for (let i = 1; i < values.length; i++) {
            const row = values[i];
            if (!row || row.length < PPU_IMPORTE_COLUMN_INDEX) continue;
            const fechaCell = row[PPU_FECHA_COLUMN_INDEX];
            let fechaFila = null;
            if (fechaCell instanceof Date) {
                fechaFila = fechaCell;
            } else if (typeof fechaCell === 'string' && fechaCell.includes('/')) {
                try {
                    const datePart = fechaCell.split(' ')[0];
                    const parts = datePart.split('/');
                    fechaFila = new Date(parts[2], parts[1] - 1, parts[0]);
                } catch (e) { continue; }
            }
            if (fechaFila && !isNaN(fechaFila)) {
                fechaFila.setHours(0, 0, 0, 0);
                if (fechaFila.getTime() === ayerTimestamp) {
                    const promoCode = row[PPU_PROMOCODE_COLUMN_INDEX];
                    const importeCell = row[PPU_IMPORTE_COLUMN_INDEX];
                    if (promoCode && importeCell) {
                        try {
                            const importeNumerico = parseFloat(String(importeCell).replace("EUR", "").replace(",", "."));
                            if (!isNaN(importeNumerico)) {
                                ingresosDelDiaAnterior[promoCode] = (ingresosDelDiaAnterior[promoCode] || 0) + importeNumerico;
                            }
                        } catch (e) { continue; }
                    }
                }
            }
        }

        actualizarHojaIngresosPPUAcumulado(ingresosDelDiaAnterior);
        if (Object.keys(ingresosDelDiaAnterior).length > 0) {
            datosNuevosEncontrados = true;
        }
        return datosNuevosEncontrados;
    } catch (e) {
        Logger.log(`ERROR procesando INGRESOS PPU (Acumulado): ${e.toString()}\nStack: ${e.stack}`);
        return false;
    } finally {
        if (tempSpreadsheet) { Drive.Files.remove(tempSpreadsheet.getId()); }
    }
}
/**
 * Orquesta la creación y envío del correo de resumen diario.
 */
function enviarCorreoResumen() {
    const spreadsheet = getSpreadsheet();
    const sheetCostes = spreadsheet.getSheetByName(COSTES_ACUMULADOS_SHEET_NAME);
    const sheetUsos = spreadsheet.getSheetByName(USOS_ACUMULADOS_SHEET_NAME);
    const sheetIngresosMarket = spreadsheet.getSheetByName(INGRESOS_B2B_ACUMULADO_SHEET_NAME);
    const sheetIngresosPPU = spreadsheet.getSheetByName(INGRESOS_PPU_ACUMULADO_SHEET_NAME); // <-- NUEVA HOJA
    const hoy = new Date();
    const fechaHoyStr = Utilities.formatDate(hoy, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    const asunto = `Resumen de costes, usos e ingresos acumulado ${fechaHoyStr}`;
    let cuerpoHtml = `<h1>Resumen a fecha ${fechaHoyStr}</h1><h2><a href="${ENLACE_DASHBOARD}">Ver Dashboard Completo</a></h2>`;

    if (sheetCostes) {
      cuerpoHtml += crearCuerpoEmailHTML(sheetCostes, 'Resumen de Coste Acumulado', true) + '<hr>';
    }
    if (sheetUsos) {
      cuerpoHtml += crearCuerpoEmailHTML(sheetUsos, 'Resumen de Usos Acumulado', false) + '<hr>';
    }
    if (sheetIngresosMarket) {
      cuerpoHtml += crearCuerpoEmailHTML(sheetIngresosMarket, 'Resumen de Ingresos Acumulados Market', true) + '<hr>'; // <-- TÍTULO CAMBIADO
    }
    if (sheetIngresosPPU) {
      cuerpoHtml += crearCuerpoEmailHTML(sheetIngresosPPU, 'Resumen de Ingresos PPU Acumulado', true); // <-- NUEVA SECCIÓN
    }

    GmailApp.sendEmail(EMAIL_DESTINO, asunto, "", {
      htmlBody: cuerpoHtml,
      cc: EMAIL_CC_RESUMEN
    });
    Logger.log(`Correo de resumen enviado a ${EMAIL_DESTINO}`);
}
/**
 * Agrupa los nombres de clientes de ingresos en categorías consolidadas.
 */
function consolidarClienteIngresos(nombreCliente) {
  const grupos = {
    'Categoria 1': ['PROMOCODE_CATEGORIA1_A', 'PROMOCODE_CATEGORIA1_B'],
    'Categoria 5': ['PROMOCODE_CATEGORIA5_A', 'PROMOCODE_CATEGORIA5_B', 'PROMOCODE_CATEGORIA5_C', 'PROMOCODE_CATEGORIA5_D']
  };
  for (const grupoConsolidado in grupos) {
    if (grupos[grupoConsolidado].includes(nombreCliente)) { return grupoConsolidado; }
  }
  return nombreCliente;
}
/**
 * Crea una sección HTML para el correo a partir de las hojas de resumen acumulado.
 */
function crearCuerpoEmailHTML(sheet, titulo, isCurrency) {
    const data = sheet.getDataRange().getValues();
    const lastColumn = sheet.getLastColumn();
    if (lastColumn < 2) return '';
    let html = `<h3>${titulo}</h3><ul>`;
    for (let i = 1; i < data.length; i++) {
        const categoria = data[i][0];
        if (categoria && categoria !== 'diferencial') {
            const total = data[i][lastColumn - 1] || 0;
            const diferencial = data[i + 1] ? (data[i + 1][lastColumn - 1] || 0) : 0;
            const formattedTotal = isCurrency ? total.toLocaleString('es-ES', { style: 'currency', currency: 'EUR' }) : total;
            let formattedDiferencial = isCurrency ? diferencial.toLocaleString('es-ES', { style: 'currency', currency: 'EUR' }) : diferencial;
            if (diferencial > 0) {
                formattedDiferencial = `<span style="color: green;">+${formattedDiferencial}</span>`;
            } else if (diferencial < 0) {
                formattedDiferencial = `<span style="color: red;">${formattedDiferencial}</span>`;
            }
            html += `<li><strong>${categoria}:</strong> ${formattedTotal}<br><span style="padding-left: 15px;">↳ Diferencial: ${formattedDiferencial}</span></li>`;
            i++;
        }
    }
    html += '</ul>';
    return html;
}
// --- FUNCIONES DE ACTUALIZACIÓN DE HOJAS ---
/**
 * Actualiza la hoja matriz "Ingresos del Market" insertando columnas en orden cronológico.
 */
function actualizarHojaIngresosB2BMatriz(nuevosIngresos) {
    const sheet = obtenerHojaIngresosB2BMatriz();
    const itemMap = {}; // { cliente: rowIndex, ... }
    sheet.getRange(2, 1, sheet.getLastRow(), 1).getValues().forEach((row, i) => {
        if (row[0]) itemMap[row[0]] = i + 2;
    });
    const uniqueNewDates = [...new Set(Object.values(nuevosIngresos).flatMap(Object.keys))];
    uniqueNewDates.forEach(fechaKey => {
        let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        let dateExists = headers.some(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yyyy') === fechaKey);

        if (!dateExists) {
            const newDateObj = new Date(fechaKey.split('/')[2], fechaKey.split('/')[1] - 1, fechaKey.split('/')[0]);
            let insertionCol = sheet.getLastColumn() + 1;
            for (let i = 1; i < headers.length; i++) {
                if (headers[i] instanceof Date && headers[i] > newDateObj) {
                    insertionCol = i + 1;
                    break;
                }
            }
            sheet.insertColumnBefore(insertionCol);
            sheet.getRange(1, insertionCol).setValue(newDateObj).setNumberFormat("dd/MM/yy");
        }
    });
    // Reconstruir el mapa de fechas después de todas las inserciones
    const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const dateMap = {};
    finalHeaders.forEach((h, i) => {
        if (h instanceof Date) {
            dateMap[Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yyyy')] = i + 1;
        }
    });
    for (const item in nuevosIngresos) {
        let targetRowIndex = itemMap[item];
        if (!targetRowIndex) {
            targetRowIndex = sheet.getLastRow() + 1;
            sheet.getRange(targetRowIndex, 1).setValue(item);
            itemMap[item] = targetRowIndex;
        }
        for (const fechaKey in nuevosIngresos[item]) {
            const importe = nuevosIngresos[item][fechaKey];
            const targetColIndex = dateMap[fechaKey];
            if (targetColIndex) {
                sheet.getRange(targetRowIndex, targetColIndex).setValue(importe).setNumberFormat("€#,##0.00");
            }
        }
    }
}
/**
 * Actualiza la hoja de Ingresos B2B Acumulado con lógica de continuidad.
 */
function actualizarHojaIngresosB2BAcumulado(nuevosIngresos) {
    const sheet = obtenerHojaIngresosB2BAcumulado();
    const ayer = new Date();
    ayer.setDate(ayer.getDate() - 1);
    const fechaAyerStr = Utilities.formatDate(ayer, Session.getScriptTimeZone(), 'dd/MM/yy');
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let targetColIndex = headers.findIndex(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yy') === fechaAyerStr) + 1;
    if (targetColIndex > 0) {
        sheet.getRange(2, targetColIndex, sheet.getMaxRows() - 1).clearContent();
    } else {
        targetColIndex = sheet.getLastColumn() + 1;
        sheet.getRange(1, targetColIndex).setValue(ayer).setNumberFormat('dd/MM/yy');
    }
    const data = sheet.getDataRange().getValues();
    const clienteMap = {};
    for (let i = 1; i < data.length; i++) {
        const cliente = data[i][0];
        if (cliente && cliente !== 'diferencial') {
            clienteMap[cliente] = i + 1;
        }
    }
    const allClientes = new Set([...Object.keys(clienteMap), ...Object.keys(nuevosIngresos)]);

    allClientes.forEach(cliente => {
        const diferencialHoy = nuevosIngresos[cliente] || 0;
        let rowIndex = clienteMap[cliente];
        if (!rowIndex) {
            const lastRow = sheet.getLastRow();
            sheet.getRange(lastRow + 1, 1, 2, 1).setValues([[cliente], ['diferencial']]);
            rowIndex = lastRow + 1;
            clienteMap[cliente] = rowIndex;
        }

        const valorAnterior = (targetColIndex > 2) ? (sheet.getRange(rowIndex, targetColIndex - 1).getValue() || 0) : 0;
        const nuevoAcumulado = valorAnterior + diferencialHoy;
        sheet.getRange(rowIndex, targetColIndex).setValue(nuevoAcumulado);
        sheet.getRange(rowIndex + 1, targetColIndex).setValue(diferencialHoy);
    });
    sheet.getRange(2, targetColIndex, sheet.getMaxRows() - 1).setNumberFormat('€#,##0.00');
}
/**
 * Actualiza la hoja de Ingresos PPU Acumulado.
 */
function actualizarHojaIngresosPPUAcumulado(nuevosIngresos) {
  const sheet = obtenerHojaIngresosPPUAcumulado();
  const ayer = new Date();
  ayer.setDate(ayer.getDate() - 1);
  const fechaAyerStr = Utilities.formatDate(ayer, Session.getScriptTimeZone(), 'dd/MM/yy');
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  let targetColIndex = headers.findIndex(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yy') === fechaAyerStr) + 1;
  if (targetColIndex > 0) {
      sheet.getRange(2, targetColIndex, sheet.getMaxRows() - 1).clearContent();
  } else {
      targetColIndex = sheet.getLastColumn() + 1;
      sheet.getRange(1, targetColIndex).setValue(ayer).setNumberFormat('dd/MM/yy');
  }
  const data = sheet.getDataRange().getValues();
  const promoCodeMap = {};
  for (let i = 1; i < data.length; i++) {
      const promo = data[i][0];
      if (promo && promo !== 'diferencial') {
          promoCodeMap[promo] = i + 1;
      }
  }
  const allPromoCodes = new Set([...Object.keys(promoCodeMap), ...Object.keys(nuevosIngresos)]);

  allPromoCodes.forEach(promoCode => {
      const diferencialHoy = nuevosIngresos[promoCode] || 0;
      let rowIndex = promoCodeMap[promoCode];
      if (!rowIndex) {
          const lastRow = sheet.getLastRow();
          sheet.getRange(lastRow + 1, 1, 2, 1).setValues([[promoCode], ['diferencial']]);
          rowIndex = lastRow + 1;
          promoCodeMap[promoCode] = rowIndex;
      }

      const valorAnterior = (targetColIndex > 2) ? (sheet.getRange(rowIndex, targetColIndex - 1).getValue() || 0) : 0;
      const nuevoAcumulado = valorAnterior + diferencialHoy;
      sheet.getRange(rowIndex, targetColIndex).setValue(nuevoAcumulado);
      sheet.getRange(rowIndex + 1, targetColIndex).setValue(diferencialHoy);
  });

  sheet.getRange(2, targetColIndex, sheet.getMaxRows() -1).setNumberFormat('€#,##0.00');
}
/**
 * Actualiza la hoja matriz "Ingresos PPU" insertando columnas en orden cronológico.
 */
function actualizarHojaIngresosPPU(nuevosIngresos) {
    const sheet = obtenerHojaIngresosPPU();
    const itemMap = {}; // { promoCode: rowIndex, ... }
    sheet.getRange(2, 1, sheet.getLastRow(), 1).getValues().forEach((row, i) => {
        if (row[0]) itemMap[row[0]] = i + 2;
    });
    const uniqueNewDates = [...new Set(Object.values(nuevosIngresos).flatMap(Object.keys))];
    uniqueNewDates.forEach(fechaKey => {
        let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        let dateExists = headers.some(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yyyy') === fechaKey);

        if (!dateExists) {
            const newDateObj = new Date(fechaKey.split('/')[2], fechaKey.split('/')[1] - 1, fechaKey.split('/')[0]);
            let insertionCol = sheet.getLastColumn() + 1;
            for (let i = 1; i < headers.length; i++) {
                if (headers[i] instanceof Date && headers[i] > newDateObj) {
                    insertionCol = i + 1;
                    break;
                }
            }
            sheet.insertColumnBefore(insertionCol);
            sheet.getRange(1, insertionCol).setValue(newDateObj).setNumberFormat("dd/MM/yy");
        }
    });
    const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const dateMap = {};
    finalHeaders.forEach((h, i) => {
        if (h instanceof Date) {
            dateMap[Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yyyy')] = i + 1;
        }
    });
    for (const item in nuevosIngresos) {
        let targetRowIndex = itemMap[item];
        if (!targetRowIndex) {
            targetRowIndex = sheet.getLastRow() + 1;
            sheet.getRange(targetRowIndex, 1).setValue(item);
            itemMap[item] = targetRowIndex;
        }
        for (const fechaKey in nuevosIngresos[item]) {
            const importe = nuevosIngresos[item][fechaKey];
            const targetColIndex = dateMap[fechaKey];
            if (targetColIndex) {
                sheet.getRange(targetRowIndex, targetColIndex).setValue(importe).setNumberFormat("#,##0.00 \"€\"");
            }
        }
    }
}
function actualizarHojaUsos(nuevosCounts) {
    const finalSheet = obtenerHojaUsos();
    actualizarHojaConColumnasDiarias(finalSheet, nuevosCounts, false, 2);
}
function actualizarHojaDeCostes(nuevosCounts) {
    const costesDelDia = {};
    for (const key in nuevosCounts) {
        const [, servicio] = key.split('|||');
        costesDelDia[key] = (nuevosCounts[key] * (COSTES_SERVICIOS[servicio] || 0));
    }
    const finalSheet = obtenerHojaCostes();
    actualizarHojaConColumnasDiarias(finalSheet, costesDelDia, true, 2);
}
function actualizarHojaUsosAcumulados(nuevosCounts) {
    const usosPorCategoria = {};
    const promoCodeToCategoriaMap = {};
    for (const categoria in PROMOCODE_CATEGORIAS) {
        usosPorCategoria[categoria] = 0;
        PROMOCODE_CATEGORIAS[categoria].forEach(promo => { promoCodeToCategoriaMap[promo] = categoria; });
    }
    for (const key in nuevosCounts) {
        const [promoCode] = key.split('|||');
        const categoria = promoCodeToCategoriaMap[promoCode];
        if (categoria) { usosPorCategoria[categoria] += nuevosCounts[key]; }
    }
    const sheet = obtenerHojaUsosAcumulados();
    actualizarHojaAcumulada(sheet, usosPorCategoria, false);
}
function actualizarHojaCostesAcumulados(nuevosCounts) {
    const costesPorCategoria = {};
    const promoCodeToCategoriaMap = {};
    for (const categoria in PROMOCODE_CATEGORIAS) {
        costesPorCategoria[categoria] = 0;
        PROMOCODE_CATEGORIAS[categoria].forEach(promo => { promoCodeToCategoriaMap[promo] = categoria; });
    }
    for (const key in nuevosCounts) {
        const [promoCode, servicio] = key.split('|||');
        const categoria = promoCodeToCategoriaMap[promoCode];
        if (categoria) {
            const costeServicio = COSTES_SERVICIOS[servicio] || 0;
            costesPorCategoria[categoria] += nuevosCounts[key] * costeServicio;
        }
    }
    const sheet = obtenerHojaCostesAcumulados();
    actualizarHojaAcumulada(sheet, costesPorCategoria, true);
}
function actualizarHojaAcumulada(sheet, nuevosValores, isCurrency) {
    const ayer = new Date();
    ayer.setDate(ayer.getDate() - 1);
    const allHeaders = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
    let lastDataCol = 0;
    for (let i = allHeaders.length - 1; i >= 0; i--) {
        if (allHeaders[i] !== "") { lastDataCol = i + 1; break; }
    }
    if (lastDataCol === 0) lastDataCol = 1;
    const headers = sheet.getRange(1, 1, 1, lastDataCol).getValues()[0];
    const fechaAyerStr = Utilities.formatDate(ayer, Session.getScriptTimeZone(), 'dd/MM/yy');
    let targetColumnIndex = headers.findIndex(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yy') === fechaAyerStr) + 1;
    if (targetColumnIndex === 0) {
        targetColumnIndex = lastDataCol + 1;
        if (lastDataCol > 0) {
            sheet.insertColumnAfter(lastDataCol);
            sheet.getRange(1, lastDataCol, sheet.getMaxRows()).copyTo(sheet.getRange(1, targetColumnIndex, sheet.getMaxRows()), {formatOnly: true});
        }
        sheet.getRange(1, targetColumnIndex).setValue(ayer).setNumberFormat('dd/MM/yy');
    } else {
        sheet.getRange(2, targetColumnIndex, sheet.getMaxRows() - 1).clearContent();
    }
    const sheetData = sheet.getDataRange().getValues();
    const datosExistentes = {};
    sheetData.forEach((row, index) => {
        if(row[0] && row[0] !== 'diferencial') { datosExistentes[row[0]] = { fila: index + 1 }; }
    });
    for(const categoria in nuevosValores) {
        const nuevos = nuevosValores[categoria];
        if(datosExistentes[categoria]) {
            const filaIndex = datosExistentes[categoria].fila;
            const valorAnterior = (targetColumnIndex > 2) ? sheet.getRange(filaIndex, targetColumnIndex - 1).getValue() || 0 : 0;
            const nuevoTotalAcumulado = valorAnterior + nuevos;
            sheet.getRange(filaIndex, targetColumnIndex).setValue(nuevoTotalAcumulado);
            sheet.getRange(filaIndex + 1, targetColumnIndex).setValue(nuevos);
        }
    }
}
function actualizarHojaConColumnasDiarias(sheet, nuevosValores, isCostSheet, numKeyColumns) {
    const ayer = new Date();
    ayer.setDate(ayer.getDate() - 1);
    const allHeaders = sheet.getRange(1, 1, 1, sheet.getMaxColumns()).getValues()[0];
    let lastDataCol = 0;
    for (let i = allHeaders.length - 1; i >= 0; i--) {
        if (allHeaders[i] !== "") { lastDataCol = i + 1; break; }
    }
    if (lastDataCol === 0) lastDataCol = numKeyColumns;
    const headers = sheet.getRange(1, 1, 1, lastDataCol).getValues()[0];
    const fechaAyerStr = Utilities.formatDate(ayer, Session.getScriptTimeZone(), 'dd/MM/yy');
    let targetColumnIndex = headers.findIndex(h => h instanceof Date && Utilities.formatDate(h, Session.getScriptTimeZone(), 'dd/MM/yy') === fechaAyerStr) + 1;
    if (targetColumnIndex === 0) {
        targetColumnIndex = lastDataCol + 1;
        if (lastDataCol >= numKeyColumns) {
            sheet.insertColumnAfter(lastDataCol);
            sheet.getRange(1, lastDataCol, sheet.getMaxRows()).copyTo(sheet.getRange(1, targetColumnIndex, sheet.getMaxRows()), { formatOnly: true });
        }
        sheet.getRange(1, targetColumnIndex).setValue(ayer).setNumberFormat('dd/MM/yy');
    } else {
        sheet.getRange(2, targetColumnIndex, sheet.getMaxRows() - 1).clearContent();
    }
    const lastRowBefore = sheet.getLastRow();
    if (lastRowBefore > 1 && sheet.getRange(lastRowBefore, 1).getValue() === 'TOTAL') {
        sheet.deleteRow(lastRowBefore);
    }
    const sheetData = sheet.getDataRange().getValues();
    const datosExistentes = {};
    for (let i = 1; i < sheetData.length; i++) {
        let key = sheetData[i][0];
        if (numKeyColumns === 2) { key += '|||' + sheetData[i][1]; }
        datosExistentes[key] = i + 1;
    }
    const filasParaAnadir = [];
    for (const key in nuevosValores) {
        if (datosExistentes[key]) {
            sheet.getRange(datosExistentes[key], targetColumnIndex).setValue(nuevosValores[key]);
        } else {
            const keyParts = key.split('|||');
            const newRow = [...keyParts, ...Array(targetColumnIndex - (numKeyColumns + 1)).fill(''), nuevosValores[key]];
            filasParaAnadir.push(newRow);
        }
    }
    if (filasParaAnadir.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, filasParaAnadir.length, filasParaAnadir[0].length).setValues(filasParaAnadir);
    }
    const lastRowAfter = sheet.getLastRow();
    if (lastRowAfter > 1) {
        const totalRowIndex = lastRowAfter + 1;
        sheet.getRange(totalRowIndex, 1).setValue('TOTAL').setFontWeight('bold');
        for (let j = numKeyColumns + 1; j <= sheet.getLastColumn(); j++) {
            const colLetter = sheet.getRange(1, j).getA1Notation().replace('1', '');
            const formula = `=SUM(${colLetter}2:${colLetter}${lastRowAfter})`;
            const cell = sheet.getRange(totalRowIndex, j);
            cell.setFormula(formula);
            if (isCostSheet) cell.setNumberFormat("€#,##0.00");
        }
    }
}
// --- FUNCIONES AUXILIARES PARA OBTENER HOJAS ---
function getSpreadsheet() {
    const reportFolder = DriveApp.getFolderById(FINAL_REPORT_FOLDER_ID);
    const files = reportFolder.getFilesByName(FINAL_SHEET_NAME);
    let spreadsheet;
    if (files.hasNext()) {
        spreadsheet = SpreadsheetApp.open(files.next());
    } else {
        spreadsheet = SpreadsheetApp.create(FINAL_SHEET_NAME);
        const file = DriveApp.getFileById(spreadsheet.getId());
        reportFolder.addFile(file);
        DriveApp.getRootFolder().removeFile(file);
    }
    return spreadsheet;
}
function obtenerHojaUsos() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(REPORT_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(REPORT_SHEET_NAME, 0);
        sheet.getRange('A1:B1').setValues([['Descripción PromoCode', 'Servicio']]).setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(2);
        const defaultSheet = spreadsheet.getSheetByName('Sheet1') || spreadsheet.getSheetByName('Hoja 1');
        if (defaultSheet && spreadsheet.getSheets().length > 1) spreadsheet.deleteSheet(defaultSheet);
    }
    return sheet;
}
function obtenerHojaCostes() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(COSTES_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(COSTES_SHEET_NAME, 1);
        sheet.getRange('A1:B1').setValues([['Descripción PromoCode', 'Servicio']]).setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(2);
    }
    return sheet;
}
function obtenerHojaIngresosB2BMatriz() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(INGRESOS_B2B_MATRIZ_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(INGRESOS_B2B_MATRIZ_SHEET_NAME, 2);
        sheet.getRange('A1').setValue('Cliente').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
    }
    return sheet;
}
function obtenerHojaIngresosB2BAcumulado() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(INGRESOS_B2B_ACUMULADO_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(INGRESOS_B2B_ACUMULADO_SHEET_NAME, 3);
        sheet.getRange('A1').setValue('Cliente').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
    }
    return sheet;
}
function obtenerHojaUsosAcumulados() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(USOS_ACUMULADOS_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(USOS_ACUMULADOS_SHEET_NAME, 4);
        sheet.getRange('A1').setValue('Descripción').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
        const initialData = [];
        Object.keys(PROMOCODE_CATEGORIAS).forEach(categoria => {
            initialData.push([categoria]); initialData.push(['diferencial']);
        });
        sheet.getRange(2, 1, initialData.length, 1).setValues(initialData);
    }
    return sheet;
}
function obtenerHojaCostesAcumulados() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(COSTES_ACUMULADOS_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(COSTES_ACUMULADOS_SHEET_NAME, 5);
        sheet.getRange('A1').setValue('Descripción').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
        const initialData = [];
        Object.keys(PROMOCODE_CATEGORIAS).forEach(categoria => {
            initialData.push([categoria]); initialData.push(['diferencial']);
        });
        sheet.getRange(2, 1, initialData.length, 1).setValues(initialData);
    }
    return sheet;
}
function obtenerHojaIngresosPPU() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(INGRESOS_PPU_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(INGRESOS_PPU_SHEET_NAME, 6);
        sheet.getRange('A1').setValue('Descripción PromoCode').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
    }
    return sheet;
}
function obtenerHojaIngresosPPUAcumulado() {
    const spreadsheet = getSpreadsheet();
    let sheet = spreadsheet.getSheetByName(INGRESOS_PPU_ACUMULADO_SHEET_NAME);
    if (!sheet) {
        sheet = spreadsheet.insertSheet(INGRESOS_PPU_ACUMULADO_SHEET_NAME, 7);
        sheet.getRange('A1').setValue('Descripción PromoCode').setFontWeight('bold');
        sheet.setFrozenRows(1); sheet.setFrozenColumns(1);
    }
    return sheet;
}
