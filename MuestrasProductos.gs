// ============================================================
// MuestrasProductos.gs — 5 productos de ejemplo
//
// Los productos están elegidos para mostrar los 3 estados de
// alerta simultáneamente desde el primer uso:
//   - Verde (stock normal ≥ 3): RM-001, RH-001, TN-002
//   - Rojo  (stock bajo 1-2):   RM-002
//   - Gris  (agotado = 0):      TN-001
// ============================================================

function insertarMuestras() {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('INVENTARIO');

  // Columnas A a H (REF, NOMBRE, CATEGORÍA, TALLA, COLOR, PRECIO COMPRA, PRECIO VENTA, STOCK)
  // Las columnas I (MARGEN %) y J (ESTADO) las calcula el ARRAYFORMULA automáticamente.
  var muestras = [
    ['RM-001', 'Blusa Floral Verano',    'Ropa Mujer',  'S',   'Rosa',   35000, 65000,  8],
    ['RM-002', 'Jean Skinny Negro',      'Ropa Mujer',  'M',   'Negro',  60000, 120000, 2],
    ['RH-001', 'Camiseta Básica Blanca', 'Ropa Hombre', 'L',   'Blanco', 25000, 45000,  5],
    ['TN-001', 'Tenis Running Nike',     'Tenis',       '40',  'Azul',   120000, 220000, 0],
    ['TN-002', 'Tenis Casual Adidas',    'Tenis',       '38',  'Blanco', 95000, 180000, 4]
  ];

  hoja.getRange(2, 1, muestras.length, 8).setValues(muestras);
}
