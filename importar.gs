const DOC_ID = 'TU_ID_DE_DOCUMENTO_AQUI'; // MINUTAS 2026
const COL_ID_ARCHIVO = 4; 

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 Sincronización')
    .addItem('📥 Traer Tareas de Docs', 'sincronizarDocs')
    .addSeparator()
    .addItem('⏪ Regresar tarea seleccionada', 'regresarTarea')
    .addToUi();
}

function sincronizarDocs() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheetTablero = ss.getSheetByName("Tablero");
  var sheetArchivo = ss.getSheetByName("Archivo");
  
  var notasTodo = sheetTablero.getRange("A2:A").getNotes().flat();
  var notasDoing = sheetTablero.getRange("C2:C").getNotes().flat();
  var notasQA = sheetTablero.getRange("E2:E").getNotes().flat();
  var notasDone = sheetTablero.getRange("G2:G").getNotes().flat(); 
  
  var idsActivos = notasTodo.concat(notasDoing).concat(notasQA).concat(notasDone).filter(String);

  var idsArchivo = [];
  if (sheetArchivo.getLastRow() > 1) {
    idsArchivo = sheetArchivo.getRange(2, COL_ID_ARCHIVO, sheetArchivo.getLastRow() - 1).getValues().flat().filter(String);
  }

  var idsProhibidos = idsActivos.concat(idsArchivo);
  
  var tareasNuevas = leerDocsApiRapido(DOC_ID);
  var cont = 0;
  
  var maxRow = getFilaAbsoluta(sheetTablero);
  var huecosLibres = [];
  
  if (maxRow >= 2) {
    var dataA = sheetTablero.getRange(2, 1, maxRow - 1).getValues();
    var dataC = sheetTablero.getRange(2, 3, maxRow - 1).getValues();
    var dataE = sheetTablero.getRange(2, 5, maxRow - 1).getValues();
    
    for (var i = 0; i < dataA.length; i++) {
      if (dataA[i][0] === "" && dataC[i][0] === "" && dataE[i][0] === "") {
        huecosLibres.push(i + 2); 
      }
    }
  }
  
  var filaFondo = maxRow + 1; 
  var tabId = "t.pw7lct724iq8"; 
  var urlBase = "https://docs.google.com/document/d/" + DOC_ID + "/edit?tab=" + tabId;
  
  tareasNuevas.forEach(function(t) {
    if (idsProhibidos.indexOf(t.id) === -1) {
      var nextRow = (huecosLibres.length > 0) ? huecosLibres.shift() : filaFondo++;
      var celdaTarea = sheetTablero.getRange(nextRow, 1);
      
      var urlFinal = t.headingId ? urlBase + "#heading=" + t.headingId : urlBase;
      var textoVisible = "📅 " + t.fecha + "\n" + t.tarea + "\n\n🔗 Ver contexto";
      
      var richText = SpreadsheetApp.newRichTextValue()
        .setText(textoVisible)
        .setLinkUrl(textoVisible.indexOf("🔗"), textoVisible.length, urlFinal)
        .build();
      
      celdaTarea.setRichTextValue(richText);
      celdaTarea.setNote(t.id); 
      celdaTarea.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
      celdaTarea.setVerticalAlignment("top");
      
      sheetTablero.getRange(nextRow, 2).insertCheckboxes();
      cont++;
    }
  });
  
  if (cont > 0) ss.toast("Se importaron " + cont + " tareas con formato en bloque.");
  else ss.toast("Todo al día.");
}

// =========================================================
// MOTOR DE LECTURA DE BLOQUES { ... }
// =========================================================
function leerDocsApiRapido(id) {
  try { var doc = Docs.Documents.get(id); } catch(e) { SpreadsheetApp.getUi().alert("Error API"); return []; }
  var content = doc.body.content;
  var tasks = [];
  
  var fechaLimite = null;
  var fechaActualText = "Sin Fecha";
  var lastHeadingId = ""; 
  var mesesDic = {"ene":0, "feb":1, "mar":2, "abr":3, "may":4, "jun":5, "jul":6, "ago":7, "sep":8, "oct":9, "nov":10, "dic":11};

  // Variables para la memoria del bloque (multilínea)
  var inTodoBlock = false;
  var currentTodoText = "";
  var todoDateText = "";
  var todoHeadingId = "";

  for (var i = 0; i < content.length; i++) {
    var item = content[i];
    if (!item.paragraph) continue;
    
    if (item.paragraph.paragraphStyle && item.paragraph.paragraphStyle.headingId) {
      lastHeadingId = item.paragraph.paragraphStyle.headingId;
    }
    
    var lineText = "", lineHasDate = false;
    var currentChipDateObj = null;
    
    // Leemos el texto y convertimos los chips
    for (var j = 0; j < item.paragraph.elements.length; j++) {
      var el = item.paragraph.elements[j];
      if (el.textRun) lineText += el.textRun.content;
      
      else if (el.dateElement) { 
        fechaActualText = el.dateElement.dateElementProperties.displayText; 
        lineHasDate = true; 
        
        var partes = fechaActualText.trim().split(" ");
        if (partes.length >= 3) {
          var dia = parseInt(partes[0], 10);
          var mesStr = partes[1].toLowerCase().substring(0, 3);
          var anio = parseInt(partes[2], 10);
          
          var mesNum = mesesDic[mesStr] !== undefined ? mesesDic[mesStr] : 0;
          currentChipDateObj = new Date(anio, mesNum, dia);
          currentChipDateObj.setHours(0, 0, 0, 0);
        }
      }
      else if (el.person) { lineText += el.person.personProperties.name + " "; }
    }
    
    // Evaluamos límite de velocidad
    if (lineHasDate && currentChipDateObj) {
      if (!fechaLimite) {
        fechaLimite = new Date(currentChipDateObj);
        fechaLimite.setDate(fechaLimite.getDate() - 10);
        fechaLimite.setHours(0, 0, 0, 0);
      }
      if (currentChipDateObj < fechaLimite) break; // CORTOCIRCUITO
    }
    
    if (lineHasDate) continue; 

    // --- LÓGICA DE EXTRACCIÓN CON LLAVES { } ---
    var cleanLine = lineText;
    
    // Si ya estábamos grabando una tarea multilínea...
    if (inTodoBlock) {
      var endIdx = cleanLine.indexOf('}');
      if (endIdx !== -1) {
        // Encontramos el cierre }
        currentTodoText += cleanLine.substring(0, endIdx);
        
        var tareaLimpia = currentTodoText.trim();
        if (tareaLimpia !== "") {
          var uniqueId = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, todoDateText + tareaLimpia));
          tasks.push({ id: uniqueId, fecha: todoDateText, tarea: tareaLimpia, headingId: todoHeadingId });
        }
        
        inTodoBlock = false;
        currentTodoText = "";
        cleanLine = cleanLine.substring(endIdx + 1); // Seguimos evaluando el resto de la línea
      } else {
        // Aún no cierra, seguimos grabando
        currentTodoText += cleanLine;
        continue; 
      }
    }
    
    // Buscamos nuevas tareas en la línea actual usando expresión regular
    var regexStart = /TODO:\s*\{/i;
    var match = regexStart.exec(cleanLine);
    
    while (match) {
      var startIdx = match.index + match[0].length;
      var endIdx = cleanLine.indexOf('}', startIdx);
      
      if (endIdx !== -1) {
        // La tarea abrió y cerró en la misma línea
        var extracted = cleanLine.substring(startIdx, endIdx);
        var tareaLimpia = extracted.trim();
        
        if (tareaLimpia !== "") {
          var uniqueId = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, fechaActualText + tareaLimpia));
          tasks.push({ id: uniqueId, fecha: fechaActualText, tarea: tareaLimpia, headingId: lastHeadingId });
        }
        
        cleanLine = cleanLine.substring(endIdx + 1);
        match = regexStart.exec(cleanLine); // Buscamos si hay OTRA tarea más en la misma línea
      } else {
        // Abrió pero no cerró (tarea multilínea detectada)
        inTodoBlock = true;
        currentTodoText = cleanLine.substring(startIdx);
        todoDateText = fechaActualText;
        todoHeadingId = lastHeadingId;
        break; // Pasamos a la siguiente línea del documento
      }
    }
  }

  return tasks;
}

function getFilaAbsoluta(sheet) {
  var maxA = getLastRowInColumn(sheet, 1);
  var maxC = getLastRowInColumn(sheet, 3);
  var maxE = getLastRowInColumn(sheet, 5);
  return Math.max(maxA, maxC, maxE);
}

function getLastRowInColumn(sheet, col) {
  var data = sheet.getRange(1, col, sheet.getLastRow() || 1).getValues();
  for (var i = data.length - 1; i >= 0; i--) { if (data[i][0] !== "") return i + 1; }
  return 1;
}