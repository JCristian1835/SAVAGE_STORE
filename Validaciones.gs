// ============================================================
// Validaciones.gs — Listas desplegables y protección de fórmulas
// ============================================================

function aplicarValidaciones() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hoja = ss.getSheetByName('INVENTARIO');
  var listas = ss.getSheetByName('LISTAS');

  var filas = 999; // filas 2 a 1000

  // --- Dropdown CATEGORÍA (columna C) ---
  var rangoCategoria = hoja.getRange(2, COLS.CATEGORIA, filas, 1);
  // LISTAS!A2:A4 contiene las 3 categorías
  var fuenteCategorias = listas.getRange('A2:A4');
  var validacionCategoria = SpreadsheetApp.newDataValidation()
    .requireValueInRange(fuenteCategorias, true)
    .setAllowInvalid(false)
    .setHelpText('Seleccione: Ropa Mujer, Ropa Hombre o Tenis')
    .build();
  rangoCategoria.setDataValidation(validacionCategoria);

  // --- Dropdown TALLA (columna D) ---
  var rangoTalla = hoja.getRange(2, COLS.TALLA, filas, 1);
  // LISTAS!B2:B12 contiene las 11 tallas
  var fuenteTallas = listas.getRange('B2:B12');
  var validacionTalla = SpreadsheetApp.newDataValidation()
    .requireValueInRange(fuenteTallas, true)
    .setAllowInvalid(false)
    .setHelpText('Seleccione la talla del producto')
    .build();
  rangoTalla.setDataValidation(validacionTalla);
}

// ----------------------------------------------------------------
// Proteger las celdas con ARRAYFORMULA (I2 y J2).
// Se usa setWarningOnly(true) porque la protección estricta requiere
// el correo del editor, que no se puede conocer en tiempo de script.
// Esto muestra un aviso si alguien intenta editar esas celdas.
// ----------------------------------------------------------------
function protegerColumnasFormula() {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('INVENTARIO');

  // Proteger celda I2 (ARRAYFORMULA MARGEN %)
  var proteccionMargen = hoja.getRange('I2').protect();
  proteccionMargen.setDescription('Fórmula MARGEN % — no editar');
  proteccionMargen.setWarningOnly(true);

  // Proteger celda J2 (ARRAYFORMULA ESTADO)
  var proteccionEstado = hoja.getRange('J2').protect();
  proteccionEstado.setDescription('Fórmula ESTADO — no editar');
  proteccionEstado.setWarningOnly(true);
}
