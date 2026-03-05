const CONFIG = {
  HOJA_KANBAN: "Tablero",
  HOJA_ARCHIVO: "Archivo",
  PASOS: {
    2: {origen: 1, destino: 3}, 
    4: {origen: 3, destino: 5}, 
    6: {origen: 5, destino: 7, apilar: true}, 
    8: {origen: 7, accion: "ARCHIVAR", confirmar: true} 
  }
};

function onEdit(e) {
  var range = e.range;
  var sheet = range.getSheet();
  
  if (sheet.getName() !== CONFIG.HOJA_KANBAN) return;
  if (range.isChecked() !== true) return; 
  
  var colIndex = range.getColumn();
  var rowIndex = range.getRow();    
  var paso = CONFIG.PASOS[colIndex];
  
  if (!paso) return;

  if (paso.confirmar) {
    var ui = SpreadsheetApp.getUi();
    var respuesta = ui.alert('Mover a la Papelera', '¿Estás seguro de que deseas limpiar esta tarea y enviarla a la hoja "Archivo"?', ui.ButtonSet.YES_NO);
    if (respuesta !== ui.Button.YES) { range.uncheck(); return; }
  }

  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(3000)) {
    range.uncheck();
    e.source.toast("El sistema está ocupado. Intenta de nuevo.");
    return;
  }

  try {
    range.setValue("Cargando..."); 
    SpreadsheetApp.flush(); 
    
    var celdaTarea = sheet.getRange(rowIndex, paso.origen);
    // Usamos RichText para proteger el enlace
    var tareaRichText = celdaTarea.getRichTextValue();
    var tareaTexto = tareaRichText.getText(); 
    var idMochila = celdaTarea.getNote(); 
    
    if (tareaTexto === "") {
      range.removeCheckboxes(); 
      range.clearContent();
      return;
    }

    if (paso.destino) {
      var colDestino = paso.destino;
      var targetRow = paso.apilar ? getLastRowInColumn(sheet, colDestino) + 1 : rowIndex;
      var celdaDestino = sheet.getRange(targetRow, colDestino);
      
      if (!paso.apilar && celdaDestino.getValue() !== "") {
         e.source.toast("Error: La celda destino ya tiene una tarea.");
         range.insertCheckboxes();
         range.uncheck();
         return;
      }

      // Pegamos protegiendo el hipervínculo
      celdaDestino.setRichTextValue(tareaRichText);
      celdaDestino.setNote(idMochila);
      celdaDestino.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      celdaDestino.setVerticalAlignment("top");
      
      sheet.getRange(targetRow, colDestino + 1).insertCheckboxes();
      
      celdaTarea.clearContent();
      celdaTarea.clearNote();
      range.removeCheckboxes(); 
      range.clearContent(); 
    }
    
    else if (paso.accion === "ARCHIVAR") {
      var hojaArchivo = e.source.getSheetByName(CONFIG.HOJA_ARCHIVO);
      if (hojaArchivo) {
        hojaArchivo.appendRow([new Date(), tareaTexto, "Finalizado", idMochila]);
        cerrarHueco(sheet, rowIndex, paso.origen, colIndex);
        e.source.toast("Tarea enviada al Archivo");
      }
    }
  } catch (error) {
    e.source.toast("Error: " + error.message);
    range.insertCheckboxes();
    range.uncheck();
  } finally {
    lock.releaseLock();
  }
}

function regresarTarea() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getActiveSheet();
  var ui = SpreadsheetApp.getUi();

  if (sheet.getName() !== CONFIG.HOJA_KANBAN) return;

  var cell = sheet.getActiveCell();
  var row = cell.getRow();
  var col = cell.getColumn();

  if (col !== 3 && col !== 5 && col !== 7) {
    ui.alert("Selecciona el texto de una tarea en DOING, QA o FINALIZADO.");
    return;
  }

  // Protegemos el enlace en el proceso de Deshacer
  var tareaRichText = cell.getRichTextValue();
  var tareaTexto = tareaRichText.getText();
  var idMochila = cell.getNote();

  if (tareaTexto === "") return;

  var targetCol = col - 2; 
  var targetRow = row;

  if (col === 7) {
    targetRow = encontrarFilaLibreAbsoluta(sheet);
  } else {
    if (sheet.getRange(targetRow, targetCol).getValue() !== "") {
      targetRow = encontrarFilaLibreAbsoluta(sheet);
    }
  }

  var targetCell = sheet.getRange(targetRow, targetCol);
  
  targetCell.setRichTextValue(tareaRichText);
  targetCell.setNote(idMochila);
  targetCell.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  targetCell.setVerticalAlignment("top");

  sheet.getRange(targetRow, targetCol + 1).insertCheckboxes();

  if (col === 7) {
    cerrarHueco(sheet, row, 7, 8); 
  } else {
    cell.clearContent();
    cell.clearNote();
    var celdaCheckboxViejo = sheet.getRange(row, col + 1);
    celdaCheckboxViejo.removeCheckboxes();
    celdaCheckboxViejo.clearContent();
  }

  ss.toast("Tarea regresada con éxito.");
}

function cerrarHueco(sheet, filaHueco, colTexto, colCheckbox) {
  var lastRow = getLastRowInColumn(sheet, colTexto);

  if (lastRow > filaHueco) {
    var numFilas = lastRow - filaHueco;

    // Desplazamiento en bloque protegiendo los enlaces (RichText)
    var rangoAbajo = sheet.getRange(filaHueco + 1, colTexto, numFilas, 1);
    var richTexts = rangoAbajo.getRichTextValues();
    var notas = rangoAbajo.getNotes();

    var rangoDestino = sheet.getRange(filaHueco, colTexto, numFilas, 1);
    rangoDestino.setRichTextValues(richTexts);
    rangoDestino.setNotes(notas);
  }

  sheet.getRange(filaHueco, colCheckbox).insertCheckboxes();

  var celdaTextoFin = sheet.getRange(lastRow, colTexto);
  var celdaCheckFin = sheet.getRange(lastRow, colCheckbox);

  celdaTextoFin.clearContent();
  celdaTextoFin.clearNote();
  celdaCheckFin.removeCheckboxes();
  celdaCheckFin.clearContent();
}

function encontrarFilaLibreAbsoluta(sheet) {
  var maxRow = Math.max(getLastRowInColumn(sheet, 1), getLastRowInColumn(sheet, 3), getLastRowInColumn(sheet, 5));
  if (maxRow >= 2) {
    var dataA = sheet.getRange(2, 1, maxRow - 1).getValues();
    var dataC = sheet.getRange(2, 3, maxRow - 1).getValues();
    var dataE = sheet.getRange(2, 5, maxRow - 1).getValues();
    for (var i = 0; i < dataA.length; i++) {
      if (dataA[i][0] === "" && dataC[i][0] === "" && dataE[i][0] === "") return i + 2; 
    }
  }
  return maxRow + 1;
}

function getLastRowInColumn(sheet, col) {
  var data = sheet.getRange(1, col, sheet.getLastRow() || 1).getValues();
  for (var i = data.length - 1; i >= 0; i--) { if (data[i][0] !== "") return i + 1; }
  return 1;
}