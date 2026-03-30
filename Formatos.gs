// ============================================================
// Formatos.gs — Estilos visuales del INVENTARIO
//   - Encabezados
//   - Anchos de columna
//   - Formatos numéricos (COP, porcentaje)
//   - Formato condicional por stock (verde / rojo / gris)
// ============================================================

function aplicarFormatos() {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('INVENTARIO');
  aplicarFormatoHeaders(hoja);
  aplicarAnchoColumnas(hoja);
  aplicarFormatoNumericos(hoja);
  aplicarFormatoCondicional(hoja);
}

function aplicarFormatoHeaders(hoja) {
  hoja.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#1a1a2e')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  hoja.setRowHeight(1, 36);
}

function aplicarAnchoColumnas(hoja) {
  // [índice columna, ancho en píxeles]
  var anchos = [
    [COLS.REF,           90],
    [COLS.NOMBRE,       210],
    [COLS.CATEGORIA,    130],
    [COLS.TALLA,         70],
    [COLS.COLOR,        110],
    [COLS.PRECIO_COMPRA, 140],
    [COLS.PRECIO_VENTA,  130],
    [COLS.STOCK_ACTUAL,  120],
    [COLS.MARGEN,        100],
    [COLS.ESTADO,        110]
  ];
  anchos.forEach(function(par) {
    hoja.setColumnWidth(par[0], par[1]);
  });
}

function aplicarFormatoNumericos(hoja) {
  var filas = 999; // filas 2 a 1000

  // Precios en pesos colombianos — sin decimales, separador de miles
  hoja.getRange(2, COLS.PRECIO_COMPRA, filas, 2)
      .setNumberFormat('$ #,##0');

  // Margen como porcentaje con un decimal
  hoja.getRange(2, COLS.MARGEN, filas, 1)
      .setNumberFormat('0.0%');

  // Stock como entero
  hoja.getRange(2, COLS.STOCK_ACTUAL, filas, 1)
      .setNumberFormat('0');
}

// ----------------------------------------------------------------
// Formato condicional por nivel de stock
// IMPORTANTE: el orden del array define la prioridad.
//   Índice 0 = mayor prioridad.
//   AGOTADO debe ser índice 0 porque stock=0 también cumple stock<3.
// ----------------------------------------------------------------
function aplicarFormatoCondicional(hoja) {
  // Limpiar reglas existentes antes de aplicar
  hoja.clearConditionalFormatRules();

  var rangoFilas = hoja.getRange('A2:J1000');
  var reglas = [];

  // Regla 1 (prioridad alta): Stock = 0 → Gris (AGOTADO)
  reglas.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$H2=0')
      .setBackground('#b7b7b7')
      .setFontColor('#666666')
      .setRanges([rangoFilas])
      .build()
  );

  // Regla 2: Stock entre 1 y 2 → Rojo (STOCK BAJO)
  reglas.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($H2>0,$H2<3)')
      .setBackground('#f4cccc')
      .setFontColor('#990000')
      .setRanges([rangoFilas])
      .build()
  );

  // Regla 3: Stock >= 3 → Verde suave (OK)
  reglas.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$H2>=3')
      .setBackground('#d9ead3')
      .setFontColor('#274e13')
      .setRanges([rangoFilas])
      .build()
  );

  hoja.setConditionalFormatRules(reglas);
}

// Expuesta al menú TIENDA para re-aplicar sin ejecutar el setup completo
function aplicarFormatosInventario() {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('INVENTARIO');
  if (!hoja) {
    SpreadsheetApp.getUi().alert('La hoja INVENTARIO no existe. Ejecute primero "Configurar sistema".');
    return;
  }
  aplicarFormatoCondicional(hoja);
  SpreadsheetApp.getUi().alert('Formatos de inventario actualizados.');
}
