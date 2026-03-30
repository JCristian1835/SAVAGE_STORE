// ============================================================
// Inventario.gs — Hoja INVENTARIO: headers y fórmulas
// ============================================================

// Índices de columna (base 1) — usados en todo el proyecto
var COLS = {
  REF:           1,   // A
  NOMBRE:        2,   // B
  CATEGORIA:     3,   // C
  TALLA:         4,   // D
  COLOR:         5,   // E
  PRECIO_COMPRA: 6,   // F
  PRECIO_VENTA:  7,   // G
  STOCK_ACTUAL:  8,   // H
  MARGEN:        9,   // I
  ESTADO:        10   // J
};

var HEADERS = [
  'REF', 'NOMBRE', 'CATEGORÍA', 'TALLA', 'COLOR',
  'PRECIO COMPRA', 'PRECIO VENTA', 'STOCK ACTUAL', 'MARGEN %', 'ESTADO'
];

function crearHojaInventario() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Eliminar hoja existente para re-ejecución limpia
  var existente = ss.getSheetByName('INVENTARIO');
  if (existente) ss.deleteSheet(existente);

  // Crear en posición 0 (primera pestaña)
  var hoja = ss.insertSheet('INVENTARIO', 0);

  // --- Encabezados ---
  hoja.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);

  // --- MARGEN %: fórmula de array en I2 ---
  // Una sola celda cubre las filas 2-1000 automáticamente
  hoja.getRange('I2').setFormula(
    '=ARRAYFORMULA(IF(F2:F1000<>"", (G2:G1000 - F2:F1000) / F2:F1000, ""))'
  );

  // --- ESTADO: fórmula de array en J2 ---
  // Prioridad: AGOTADO (0) > STOCK BAJO (<3) > OK (≥3)
  hoja.getRange('J2').setFormula(
    '=ARRAYFORMULA(IF(H2:H1000="", "", IF(H2:H1000=0, "AGOTADO", IF(H2:H1000<3, "STOCK BAJO", "OK"))))'
  );

  // Fijar fila de encabezado
  hoja.setFrozenRows(1);
}
