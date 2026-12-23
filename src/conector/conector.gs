function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('🤖 ANALIZADOR IA')
      .addItem('▶️ Procesar Lote (50 CVs)', 'procesarLoteDesdeMenu')
      .addItem('🔄 Reintentar CVs Fallidos', 'reintentarFallidosDesdeMenu')
      .addItem('🔎 Buscar Candidatos', 'buscarDesdeMenu')
      .addSeparator()
      .addItem('⏰ Activar Procesamiento Continuo', 'activarContinuoDesdeMenu')
      .addItem('🛑 Detener Procesamiento Continuo', 'detenerContinuoDesdeMenu')
      .addSeparator()
      .addItem('🗑️ Limpiar Estados y Reiniciar', 'resetearDesdeMenu')
      .addToUi();
}

// Funciones puente que llaman a la biblioteca "Motor"
function procesarLoteDesdeMenu() {
  Motor.ejecutarAnalisis();
}

function reintentarFallidosDesdeMenu() {
  Motor.reintentarFallidos();
}

function buscarDesdeMenu() {
  Motor.ejecutarBusqueda();
}

function activarContinuoDesdeMenu() {
  Motor.activarProcesoContinuo();
}

function detenerContinuoDesdeMenu() {
  Motor.detenerProcesoContinuo();
}

function resetearDesdeMenu() {
  Motor.resetearTodo();
}

function onEdit(e) {
  if (!e || !e.range) return;
  const hoja = e.source.getActiveSheet();

  if (hoja.getName() !== "Entrada") return;

  const rango = e.range;
  const filaInicio = rango.getRow();
  const numFilas = rango.getNumRows();

  const colID = 1;
  const totalCols = Math.max(hoja.getLastColumn(), 3);

  // 1. Leemos las filas afectadas de un solo golpe (súper rápido)
  const filas = hoja.getRange(filaInicio, 1, numFilas, totalCols).getValues();
  const nuevosIDs = filas.map(fila => [fila[0]]);
  let huboCambios = false;

  // 2. Generamos ID solo en filas que tengan contenido (link o archivo) y aún no tengan ID
  for (let i = 0; i < numFilas; i++) {
    if (filaInicio + i === 1) continue; // Saltea el encabezado

    const idActual = String(filas[i][0] || "").trim();
    const tieneDatos = String(filas[i][1] || "").trim() !== "" || String(filas[i][2] || "").trim() !== "";

    if (idActual === "" && tieneDatos) {
      nuevosIDs[i][0] = Utilities.getUuid().replace(/-/g, "").substring(0, 8);
      huboCambios = true;
    }
  }

  // 3. Escribimos TODO de un solo golpe (instantáneo)
  if (huboCambios) {
    hoja.getRange(filaInicio, colID, numFilas, 1).setValues(nuevosIDs);
  }
}
