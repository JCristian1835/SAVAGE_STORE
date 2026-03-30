// ============================================================
// Codigo.gs — Punto de entrada principal
//
// onOpen()       → Instala el menú TIENDA cada vez que se abre la hoja
// setupCompleto() → Orquesta la creación de todo el sistema (se ejecuta una vez)
// ============================================================

// Agrega el menú personalizado "TIENDA" en la barra de Google Sheets
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('TIENDA')
    .addItem('⚙️  Configurar sistema (solo primera vez)', 'setupCompleto')
    .addSeparator()
    .addItem('🎨 Actualizar formatos de inventario', 'aplicarFormatosInventario')
    .addToUi();
}

// ----------------------------------------------------------------
// setupCompleto() — Configuración inicial del sistema SAVAGE STORE
//
// Orden de ejecución (las dependencias determinan el orden):
//   1. crearHojaListas()         — LISTAS debe existir antes que los dropdowns
//   2. crearHojaInventario()     — Estructura + ARRAYFORMULA
//   3. aplicarFormatos()         — Encabezados, anchos, números, formato condicional
//   4. aplicarValidaciones()     — Dropdowns (depende de LISTAS)
//   5. insertarMuestras()        — Datos de ejemplo visibles al instante
//   6. protegerColumnasFormula() — Protección de I2 y J2 (ARRAYFORMULA debe existir)
// ----------------------------------------------------------------
function setupCompleto() {
  var ui = SpreadsheetApp.getUi();

  var respuesta = ui.alert(
    'Configurar SAVAGE STORE',
    'Esto creará las hojas INVENTARIO y LISTAS con 5 productos de ejemplo.\n\n' +
    '⚠️  Si ya tiene datos, esta acción los borrará.\n\n' +
    '¿Desea continuar?',
    ui.ButtonSet.YES_NO
  );

  if (respuesta !== ui.Button.YES) {
    ui.alert('Configuración cancelada.');
    return;
  }

  try {
    crearHojaListas();          // Listas.gs
    crearHojaInventario();      // Inventario.gs
    aplicarFormatos();          // Formatos.gs
    aplicarValidaciones();      // Validaciones.gs
    insertarMuestras();         // MuestrasProductos.gs
    protegerColumnasFormula();  // Validaciones.gs

    ui.alert(
      '✅ ¡Sistema configurado!',
      'El inventario SAVAGE STORE está listo.\n\n' +
      'Puede ver 5 productos de ejemplo con los 3 colores de alerta:\n' +
      '🟢 Verde = Stock normal\n' +
      '🔴 Rojo  = Stock bajo (< 3 unidades)\n' +
      '⚫ Gris  = Agotado (0 unidades)',
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('❌ Error durante la configuración: ' + e.message);
    Logger.log('setupCompleto error: ' + e.toString());
  }
}
