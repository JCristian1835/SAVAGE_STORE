// ============================================================
// Listas.gs — Hoja LISTAS (oculta) con valores para dropdowns
// ============================================================

var LISTAS_DATA = {
  categorias: ['Ropa Mujer', 'Ropa Hombre', 'Tenis'],
  tallas:     ['XS', 'S', 'M', 'L', 'XL', '36', '37', '38', '39', '40', 'Única']
};

function crearHojaListas() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Eliminar hoja existente para evitar duplicados al re-ejecutar
  var existente = ss.getSheetByName('LISTAS');
  if (existente) ss.deleteSheet(existente);

  var hoja = ss.insertSheet('LISTAS');

  // Columna A: Categorías
  hoja.getRange('A1').setValue('CATEGORÍAS');
  hoja.getRange(2, 1, LISTAS_DATA.categorias.length, 1)
      .setValues(LISTAS_DATA.categorias.map(function(v) { return [v]; }));

  // Columna B: Tallas
  hoja.getRange('B1').setValue('TALLAS');
  hoja.getRange(2, 2, LISTAS_DATA.tallas.length, 1)
      .setValues(LISTAS_DATA.tallas.map(function(v) { return [v]; }));

  // Ocultar la hoja — la dueña no necesita verla
  hoja.hideSheet();
}
