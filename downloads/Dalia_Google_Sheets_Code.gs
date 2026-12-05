const DALIA_SOURCES = [
  { file: 'clientes.csv', sheet: 'Clientes', headers: ['id_cliente','nombre','apellido','email','telefono','tipo_cliente','fecha_registro','canal_adquisicion','estado_cliente','direccion_principal','ciudad','departamento','codigo_postal','pais','fuente'] },
  { file: 'productos.csv', sheet: 'Productos', headers: ['id_producto','producto','categoria','efecto','color','formato','sistemas_soportados','fecha_lanzamiento','precio_lista','costo_produccion_unitario','version_actual','estado','fuente'] },
  { file: 'pedidos.csv', sheet: 'Pedidos', headers: ['id_pedido','id_cliente','fecha_pedido','canal_venta','codigo_promocional','subtotal_productos','costo_envio_cobrado','monto_total','estado_pedido','moneda','fuente'] },
  { file: 'detalle_ventas.csv', sheet: 'Detalle_Ventas', headers: ['id_detalle','id_pedido','id_producto','cantidad','precio_unitario','descuento_pct','monto_bruto','monto_neto','fuente'] },
  { file: 'pagos.csv', sheet: 'Pagos', headers: ['id_pago','id_pedido','fecha_pago','metodo_pago','monto_pagado','referencia_pago','estado_pago','fuente'] },
  { file: 'envios.csv', sheet: 'Envios', headers: ['id_envio','id_pedido','destinatario','direccion_llegada','ciudad','departamento','codigo_postal','pais','transportadora','fecha_despacho','fecha_entrega','costo_logistico','estado_envio','fuente'] },
  { file: 'reembolsos.csv', sheet: 'Reembolsos', headers: ['id_reembolso','id_pedido','id_detalle','fecha_solicitud','motivo','monto_solicitado','monto_aprobado','estado_reembolso','fuente'] },
  { file: 'empleados.csv', sheet: 'Empleados', headers: ['id_empleado','nombre_empleado','area','cargo','fecha_ingreso','tipo_contrato','salario_mensual','estado_empleado','fuente'] },
  { file: 'nomina.csv', sheet: 'Nomina', headers: ['id_nomina','id_empleado','mes','salario_base','comisiones','prestaciones','deducciones','costo_total_empresa','estado_pago','fuente'] },
  { file: 'gastos_operativos.csv', sheet: 'Gastos_Op', headers: ['id_gasto_operativo','fecha_gasto','categoria','proveedor','descripcion','monto','metodo_pago','centro_costo','fuente'] },
  { file: 'gastos_produccion.csv', sheet: 'Gastos_Prod', headers: ['id_gasto_produccion','fecha_gasto','id_producto','etapa_produccion','proveedor','horas','tarifa_hora','monto','descripcion','fuente'] },
  { file: 'campanas_marketing.csv', sheet: 'Campanas', headers: ['id_campana','nombre_campana','id_producto','canal','fecha_inicio','fecha_fin','presupuesto','gasto_real','impresiones','clics','pruebas_atribuidas','compras_atribuidas','ingresos_atribuidos','fuente'] },
  { file: 'pruebas_gratuitas.csv', sheet: 'Pruebas', headers: ['id_prueba','id_cliente','id_producto','fecha_inicio','fecha_fin','id_campana','canal_origen','sistema_operativo','daw','convertida','fecha_conversion','id_pedido_conversion','fuente'] },
  { file: 'licencias.csv', sheet: 'Licencias', headers: ['id_licencia','id_cliente','id_producto','id_pedido','fecha_emision','tipo_licencia','puestos_autorizados','estado_licencia','clave_licencia','fuente'] },
  { file: 'activaciones.csv', sheet: 'Activaciones', headers: ['id_activacion','id_licencia','fecha_activacion','sistema_operativo','version_sistema','daw','version_plugin','equipo_numero','estado_activacion','fuente'] },
  { file: 'soporte.csv', sheet: 'Soporte', headers: ['id_ticket','id_cliente','id_producto','fecha_creacion','categoria','sistema_operativo','daw','prioridad','horas_resolucion','estado_ticket','ciudad_cliente','fuente'] },
  { file: 'tendencias_marketing.csv', sheet: 'Tendencias', headers: ['id_tendencia','semana_inicio','id_producto','pais','interes_busqueda_indice','menciones_sociales','visitas_pagina_producto','pruebas_iniciadas','unidades_vendidas','fuente'] },
];

const DALIA_DATE_FIELDS = new Set([
  'fecha_registro','fecha_lanzamiento','fecha_pedido','fecha_pago','fecha_despacho',
  'fecha_entrega','fecha_solicitud','fecha_ingreso','mes','fecha_gasto','fecha_inicio',
  'fecha_fin','fecha_conversion','fecha_emision','fecha_activacion','fecha_creacion',
  'semana_inicio',
]);

const DALIA_NUMBER_FIELDS = new Set([
  'precio_lista','costo_produccion_unitario','subtotal_productos','costo_envio_cobrado',
  'monto_total','cantidad','precio_unitario','descuento_pct','monto_bruto','monto_neto',
  'monto_pagado','costo_logistico','monto_solicitado','monto_aprobado','salario_mensual',
  'salario_base','comisiones','prestaciones','deducciones','costo_total_empresa',
  'monto','horas','tarifa_hora','presupuesto','gasto_real','impresiones','clics',
  'pruebas_atribuidas','compras_atribuidas','ingresos_atribuidos','puestos_autorizados',
  'equipo_numero','horas_resolucion','interes_busqueda_indice','menciones_sociales',
  'visitas_pagina_producto','pruebas_iniciadas','unidades_vendidas',
]);

const DALIA_CURRENCY_FIELDS = new Set([
  'precio_lista','costo_produccion_unitario','subtotal_productos','costo_envio_cobrado',
  'monto_total','precio_unitario','monto_bruto','monto_neto','monto_pagado',
  'costo_logistico','monto_solicitado','monto_aprobado','salario_mensual','salario_base',
  'comisiones','prestaciones','deducciones','costo_total_empresa','monto','tarifa_hora',
  'presupuesto','gasto_real','ingresos_atribuidos',
]);

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Dalia')
    .addItem('Configurar carpeta de CSV', 'configurarCarpetaCsv')
    .addItem('Actualizar portafolio', 'actualizarPortafolioDesdeCsv')
    .addToUi();
}

function configurarCarpetaCsv() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt(
    'Carpeta de fuentes CSV',
    'Pegue el ID o la URL de la carpeta de Google Drive que contiene los 17 CSV.',
    ui.ButtonSet.OK_CANCEL,
  );
  if (response.getSelectedButton() !== ui.Button.OK) return;
  const text = response.getResponseText().trim();
  const match = text.match(/[-\w]{20,}/);
  if (!match) throw new Error('No se encontró un ID válido de carpeta.');
  DriveApp.getFolderById(match[0]).getName();
  PropertiesService.getDocumentProperties().setProperty('DALIA_CSV_FOLDER_ID', match[0]);
  ui.alert('Carpeta configurada. Use Dalia → Actualizar portafolio.');
}

function actualizarPortafolioDesdeCsv() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('Ya hay una actualización en curso.');
  try {
    const folderId = PropertiesService.getDocumentProperties().getProperty('DALIA_CSV_FOLDER_ID');
    if (!folderId) throw new Error('Primero use Dalia → Configurar carpeta de CSV.');
    const folder = DriveApp.getFolderById(folderId);
    const spreadsheet = SpreadsheetApp.getActive();
    const results = {};

    DALIA_SOURCES.forEach(function (source) {
      const file = latestFileByName_(folder, source.file);
      const parsed = Utilities.parseCsv(file.getBlob().getDataAsString('UTF-8').replace(/^\uFEFF/, ''));
      if (!parsed.length) throw new Error(source.file + ' está vacío.');
      const headers = parsed[0].map(String);
      if (headers.join('|') !== source.headers.join('|')) {
        throw new Error(source.file + ' no tiene las columnas esperadas.');
      }
      const values = parsed.slice(1)
        .filter(function (row) { return row.some(function (value) { return value !== ''; }); })
        .map(function (row) { return convertCsvRow_(headers, row, source.file); });
      const sheet = spreadsheet.getSheetByName(source.sheet);
      if (!sheet) throw new Error('No existe la hoja ' + source.sheet + '.');
      writeSourceSheet_(sheet, headers, values);
      results[source.sheet] = {
        file: source.file,
        rows: values.length,
        updated: file.getLastUpdated(),
        headers: headers,
        values: values,
      };
    });

    rebuildCleanSales_(spreadsheet, results.Detalle_Ventas.rows);
    rebuildSummary_(spreadsheet, results);
    SpreadsheetApp.flush();
    writeRefreshLog_(spreadsheet, results);
    spreadsheet.toast('Fuentes y análisis actualizados desde los CSV.', 'Dalia', 8);
  } finally {
    lock.releaseLock();
  }
}

function latestFileByName_(folder, fileName) {
  const files = folder.getFilesByName(fileName);
  let selected = null;
  while (files.hasNext()) {
    const candidate = files.next();
    if (!selected || candidate.getLastUpdated() > selected.getLastUpdated()) selected = candidate;
  }
  if (!selected) throw new Error('Falta ' + fileName + ' en la carpeta configurada.');
  return selected;
}

function convertCsvRow_(headers, row, fileName) {
  if (row.length !== headers.length) {
    throw new Error(fileName + ' contiene una fila con diferente número de columnas.');
  }
  return headers.map(function (header, index) {
    const value = row[index];
    if (value === '') return '';
    if (DALIA_DATE_FIELDS.has(header)) {
      const parts = value.slice(0, 10).split('-').map(Number);
      if (parts.length !== 3 || parts.some(isNaN)) throw new Error(fileName + ': fecha inválida en ' + header + '.');
      return new Date(parts[0], parts[1] - 1, parts[2]);
    }
    if (DALIA_NUMBER_FIELDS.has(header)) {
      const number = Number(value);
      if (!isFinite(number)) throw new Error(fileName + ': número inválido en ' + header + '.');
      return number;
    }
    return value;
  });
}

function writeSourceSheet_(sheet, headers, values) {
  const requiredRows = Math.max(values.length + 1, 2);
  const requiredColumns = headers.length;
  if (sheet.getMaxRows() < requiredRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < requiredColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), requiredColumns - sheet.getMaxColumns());
  }
  sheet.getDataRange().clearContent();
  sheet.getRange(1, 1, 1, requiredColumns).setValues([headers]);
  for (let start = 0; start < values.length; start += 1500) {
    const chunk = values.slice(start, start + 1500);
    sheet.getRange(start + 2, 1, chunk.length, requiredColumns).setValues(chunk);
  }
  sheet.getRange(1, 1, 1, requiredColumns)
    .setBackground('#242329')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setWrap(true);
  sheet.setFrozenRows(1);
  headers.forEach(function (header, index) {
    if (!values.length) return;
    const range = sheet.getRange(2, index + 1, values.length, 1);
    if (DALIA_DATE_FIELDS.has(header)) range.setNumberFormat('dd/mm/yyyy');
    if (header === 'descuento_pct') range.setNumberFormat('0.0%');
    else if (DALIA_CURRENCY_FIELDS.has(header)) range.setNumberFormat('$#,##0');
    else if (DALIA_NUMBER_FIELDS.has(header)) range.setNumberFormat(header.indexOf('horas') >= 0 ? '#,##0.0' : '#,##0');
  });
}

function rebuildCleanSales_(spreadsheet, detailRows) {
  const sheet = spreadsheet.getSheetByName('Ventas_Limpias');
  const requiredRows = Math.max(detailRows + 1, 2);
  if (sheet.getMaxRows() < requiredRows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows - sheet.getMaxRows());
  }
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, 27).clearContent();
  const formulas = [
    '=ARRAYFORMULA(IF(Detalle_Ventas!A2:A="";"";Detalle_Ventas!A2:A))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!B2:B="";"";Detalle_Ventas!B2:B))',
    '=ARRAYFORMULA(IF(B2:B="";"";VLOOKUP(B2:B;Pedidos!A:C;3;FALSE)))',
    '=ARRAYFORMULA(IF(C2:C="";"";YEAR(C2:C)))',
    '=ARRAYFORMULA(IF(C2:C="";"";DATE(YEAR(C2:C);MONTH(C2:C);1)))',
    '=ARRAYFORMULA(IF(B2:B="";"";VLOOKUP(B2:B;Pedidos!A:B;2;FALSE)))',
    '=ARRAYFORMULA(IF(F2:F="";"";VLOOKUP(F2:F;Clientes!A:C;2;FALSE)&" "&VLOOKUP(F2:F;Clientes!A:C;3;FALSE)))',
    '=ARRAYFORMULA(IF(F2:F="";"";VLOOKUP(F2:F;Clientes!A:F;6;FALSE)))',
    '=ARRAYFORMULA(IF(F2:F="";"";IF(VLOOKUP(F2:F;Clientes!A:K;11;FALSE)="Bogota";"Bogotá";IF(VLOOKUP(F2:F;Clientes!A:K;11;FALSE)="BOGOTÁ D.C.";"Bogotá";IF(VLOOKUP(F2:F;Clientes!A:K;11;FALSE)="Medellin";"Medellín";VLOOKUP(F2:F;Clientes!A:K;11;FALSE))))))',
    '=ARRAYFORMULA(IF(F2:F="";"";VLOOKUP(F2:F;Clientes!A:L;12;FALSE)))',
    '=ARRAYFORMULA(IF(B2:B="";"";VLOOKUP(B2:B;Pedidos!A:D;4;FALSE)))',
    '=ARRAYFORMULA(IF(B2:B="";"";IF(LEFT(LOWER(VLOOKUP(B2:B;Pagos!B:D;3;FALSE));5)="trans";"Transferencia";"Efectivo")))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!C2:C="";"";Detalle_Ventas!C2:C))',
    '=ARRAYFORMULA(IF(M2:M="";"";VLOOKUP(M2:M;Productos!A:B;2;FALSE)))',
    '=ARRAYFORMULA(IF(M2:M="";"";VLOOKUP(M2:M;Productos!A:D;4;FALSE)))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!D2:D="";"";Detalle_Ventas!D2:D))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!E2:E="";"";Detalle_Ventas!E2:E))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!F2:F="";"";Detalle_Ventas!F2:F))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!G2:G="";"";Detalle_Ventas!G2:G))',
    '=ARRAYFORMULA(IF(Detalle_Ventas!H2:H="";"";Detalle_Ventas!H2:H))',
    '=ARRAYFORMULA(IF(A2:A="";"";SUMIF(Reembolsos!C:C;A2:A;Reembolsos!G:G)))',
    '=ARRAYFORMULA(IF(A2:A="";"";T2:T-U2:U))',
    '=ARRAYFORMULA(IF(A2:A="";"";P2:P*VLOOKUP(M2:M;Productos!A:J;10;FALSE)))',
    '=ARRAYFORMULA(IF(A2:A="";"";V2:V-W2:W))',
    '=ARRAYFORMULA(IF(B2:B="";"";IF(MATCH(B2:B;B2:B;0)=ROW(B2:B)-1;1;0)))',
    '=ARRAYFORMULA(IF(F2:F="";"";IF(MATCH(F2:F;F2:F;0)=ROW(F2:F)-1;1;0)))',
    '=ARRAYFORMULA(IF(A2:A="";"";"Modelo preparado Dalia"))',
  ];
  sheet.getRange(2, 1, 1, formulas.length).setFormulas([formulas]);
}

function rebuildSummary_(spreadsheet, results) {
  const summary = spreadsheet.getSheetByName('Resumen');
  summary.getRange('A6').setFormula('=SUM(Ventas_Limpias!V2:V)');
  summary.getRange('C6').setFormula('=SUM(Ventas_Limpias!X2:X)');
  summary.getRange('E6').setFormula('=IFERROR(C6/A6;0)');
  summary.getRange('G6').setFormula('=SUM(Ventas_Limpias!Y2:Y)');
  summary.getRange('I6').setFormula('=SUM(Ventas_Limpias!Z2:Z)');
  summary.getRange('K6').setFormula('=IFERROR(COUNTIF(Pruebas!J2:J;"Sí")/COUNTA(Pruebas!A2:A);0)');

  const productHeaders = results.Productos.headers;
  const productNameIndex = productHeaders.indexOf('producto');
  const productNames = results.Productos.values.map(function (row) { return [row[productNameIndex]]; });
  summary.getRange(10, 1, Math.max(6, productNames.length), 5).clearContent();
  if (productNames.length) summary.getRange(10, 1, productNames.length, 1).setValues(productNames);
  productNames.forEach(function (_, index) {
    const row = index + 10;
    summary.getRange(row, 2).setFormula('=SUMIF(Ventas_Limpias!N:N;A' + row + ';Ventas_Limpias!P:P)');
    summary.getRange(row, 3).setFormula('=SUMIF(Ventas_Limpias!N:N;A' + row + ';Ventas_Limpias!V:V)');
    summary.getRange(row, 4).setFormula('=SUMIF(Ventas_Limpias!N:N;A' + row + ';Ventas_Limpias!X:X)');
    summary.getRange(row, 5).setFormula('=IFERROR(SUMIF(Ventas_Limpias!N:N;A' + row + ';Ventas_Limpias!U:U)/SUMIF(Ventas_Limpias!N:N;A' + row + ';Ventas_Limpias!T:T);0)');
  });

  const orderHeaders = results.Pedidos.headers;
  const dateIndex = orderHeaders.indexOf('fecha_pedido');
  const dates = results.Pedidos.values.map(function (row) { return row[dateIndex]; }).filter(function (value) { return value instanceof Date; });
  if (!dates.length) throw new Error('pedidos.csv no contiene fechas válidas.');
  const first = new Date(Math.min.apply(null, dates.map(function (date) { return date.getTime(); })));
  const last = new Date(Math.max.apply(null, dates.map(function (date) { return date.getTime(); })));
  const months = [];
  let month = new Date(first.getFullYear(), first.getMonth(), 1);
  const lastMonth = new Date(last.getFullYear(), last.getMonth(), 1);
  while (month <= lastMonth) {
    months.push([new Date(month)]);
    month = new Date(month.getFullYear(), month.getMonth() + 1, 1);
  }
  const neededRows = 17 + months.length;
  if (summary.getMaxRows() < neededRows) summary.insertRowsAfter(summary.getMaxRows(), neededRows - summary.getMaxRows());
  summary.getRange(18, 1, summary.getMaxRows() - 17, 3).clearContent();
  summary.getRange(18, 1, months.length, 1).setValues(months).setNumberFormat('mmm-yy');
  months.forEach(function (_, index) {
    const row = index + 18;
    summary.getRange(row, 2).setFormula('=SUMIFS(Ventas_Limpias!V:V;Ventas_Limpias!C:C;">="&A' + row + ';Ventas_Limpias!C:C;"<"&EDATE(A' + row + ';1))');
    summary.getRange(row, 3).setFormula('=SUMIFS(Ventas_Limpias!X:X;Ventas_Limpias!C:C;">="&A' + row + ';Ventas_Limpias!C:C;"<"&EDATE(A' + row + ';1))');
  });
  summary.getRange(18, 2, months.length, 2).setNumberFormat('$#,##0');

  summary.getCharts().forEach(function (chart) {
    const title = String(chart.getOptions().get('title') || '');
    let builder = chart.modify().clearRanges();
    if (title.indexOf('mes') >= 0 || title.indexOf('Mes') >= 0) {
      builder = builder.addRange(summary.getRange(17, 1, months.length + 1, 3));
    } else if (title.indexOf('producto') >= 0 || title.indexOf('Producto') >= 0) {
      builder = builder.addRange(summary.getRange(9, 1, productNames.length + 1, 4));
    } else {
      return;
    }
    summary.updateChart(builder.build());
  });
}

function writeRefreshLog_(spreadsheet, results) {
  let sheet = spreadsheet.getSheetByName('Actualizacion');
  if (!sheet) sheet = spreadsheet.insertSheet('Actualizacion', 3);
  sheet.clear();
  const rows = [['Archivo CSV', 'Hoja actualizada', 'Filas', 'Última modificación en Drive']];
  DALIA_SOURCES.forEach(function (source) {
    const result = results[source.sheet];
    rows.push([source.file, source.sheet, result.rows, result.updated]);
  });
  rows.push([]);
  rows.push(['Actualización completada', new Date(), '', '']);
  sheet.getRange(1, 1, rows.length, 4).setValues(rows);
  sheet.getRange('A1:D1').setBackground('#242329').setFontColor('#FFFFFF').setFontWeight('bold');
  sheet.getRange(2, 4, DALIA_SOURCES.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  sheet.getRange(rows.length, 2).setNumberFormat('dd/mm/yyyy hh:mm');
  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, 4);
  sheet.setTabColor('#B8323C');
}
