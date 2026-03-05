# 🚀 Automatización Docs → Kanban Sheet

Sistema de automatización para **Google Apps Script** que extrae tareas pendientes de un documento Google Docs (minutas) y las importa a un tablero Kanban en Google Sheets, con flujo de estados controlado por checkboxes.

---

## 📋 ¿Qué hace este sistema?

1. **Lee el documento de minutas** (Google Docs) y extrae todas las tareas marcadas con la sintaxis `TODO: { descripción }`.
2. **Las importa al tablero Kanban** en Google Sheets, evitando duplicados mediante un ID único por tarea.
3. **Gestiona el flujo Kanban** (TODO → DOING → QA → FINALIZADO) con checkboxes. Al marcar uno, la tarea avanza automáticamente al siguiente estado.
4. **Archiva las tareas finalizadas** en una hoja separada para registro histórico.
5. **Permite regresar tareas** a un estado anterior desde el menú personalizado.

---

## 📁 Archivos

| Archivo | Descripción |
|---|---|
| `importar.gs` | Motor de lectura del Google Doc y sincronización al Tablero |
| `kanban.gs` | Lógica del flujo Kanban: avance de estados, archivo y retroceso |

---

## 🗂️ Estructura del Spreadsheet

El sistema espera las siguientes hojas dentro del Google Spreadsheet:

### Hoja: `Tablero` (Kanban)

| Col A | Col B | Col C | Col D | Col E | Col F | Col G | Col H |
|-------|-------|-------|-------|-------|-------|-------|-------|
| TODO  | ✅    | DOING | ✅    | QA    | ✅    | DONE  | ✅    |

- Las columnas impares (A, C, E, G) contienen el **texto de la tarea** con un hipervínculo al contexto en el Doc.
- Las columnas pares (B, D, F, H) contienen **checkboxes** para avanzar la tarea al siguiente estado.
- Cada celda de tarea almacena un **ID único** en su nota (invisible) para evitar re-importaciones.

### Hoja: `Archivo`

Registro histórico de tareas finalizadas con las columnas:

| Fecha | Tarea | Estado | ID |
|-------|-------|--------|----|
| Timestamp | Texto completo | "Finalizado" | ID único MD5 |

---

## ✍️ Sintaxis de tareas en Google Docs

Las tareas deben escribirse en el documento de minutas con el siguiente formato:

```
TODO: { Descripción de la tarea }
```

**Ejemplos válidos:**

```
TODO: { Revisar el reporte mensual de ventas }

TODO: { Contactar al proveedor y solicitar cotización }

TODO: {
  Tarea multilínea que
  ocupa varias líneas
}
```

> **Nota:** La sintaxis es case-insensitive (`todo:`, `TODO:`, `Todo:` son equivalentes).

### Contexto de fecha

El sistema asocia la fecha más reciente encontrada en el documento (chip de fecha de Google Docs) a las tareas que aparecen debajo de ella. Si no hay fecha, se asigna `"Sin Fecha"`.

### Límite de proceso

Para optimizar el rendimiento, el sistema solo procesa tareas con una fecha de no más de **10 días antes de la primera fecha encontrada** en el documento, ignorando contenido más antiguo.

---

## ⚙️ Primeros pasos

### 1. Crear el proyecto en Apps Script

1. Abre tu **Google Spreadsheet** (el tablero Kanban).
2. Ve a **Extensiones → Apps Script**.
3. Crea dos archivos `.gs` y pega el contenido de `importar.gs` y `kanban.gs` respectivamente.

### 2. Habilitar la API de Google Docs

1. En el editor de Apps Script, ve a **Servicios (+)**.
2. Busca **Google Docs API** y habilítala.

### 3. Configurar el ID del documento de minutas

En `importar.gs`, línea 1, reemplaza el valor de `DOC_ID` con el ID de tu documento Google Docs:

```javascript
const DOC_ID = 'TU_ID_DE_DOCUMENTO_AQUI';
```

El ID se encuentra en la URL del documento:
```
https://docs.google.com/document/d/[ESTE_ES_EL_ID]/edit
```

### 4. Crear las hojas del Spreadsheet

Asegúrate de tener dos hojas con exactamente estos nombres:
- `Tablero`
- `Archivo`

### 5. (Opcional) Configurar el Tab de enlace

En `importar.gs`, línea 52, ajusta el `tabId` si tu documento tiene pestañas (tabs) específicos:

```javascript
var tabId = "t.TU_TAB_ID_AQUI";
```

---

## 🖱️ Uso

Una vez instalado, al abrir el Google Spreadsheet aparecerá el menú **🚀 Sincronización** en la barra de herramientas.

### Importar tareas desde el Doc

**🚀 Sincronización → 📥 Traer Tareas de Docs**

Extrae todas las tareas `TODO: { }` del documento que no estén ya en el tablero ni en el archivo histórico.

### Avanzar una tarea en el Kanban

Marca el **checkbox** (✅) a la derecha de cualquier tarea para moverla automáticamente al siguiente estado:

```
TODO ──✅──▶ DOING ──✅──▶ QA ──✅──▶ FINALIZADO ──✅──▶ Archivo
```

> Al intentar finalizar una tarea (moverla al Archivo), el sistema pedirá **confirmación**.

### Regresar una tarea al estado anterior

1. Haz clic en la celda con el **texto** de la tarea (en DOING, QA o FINALIZADO).
2. Ve a **🚀 Sincronización → ⏪ Regresar tarea seleccionada**.

---

## 🔒 Manejo de concurrencia

El sistema usa `LockService` de Google Apps Script para evitar condiciones de carrera cuando múltiples usuarios editan el tablero simultáneamente. Si el lock no está disponible en 3 segundos, la operación se cancela con un aviso.

---

## 🧠 Lógica de IDs únicos (deduplicación)

Cada tarea recibe un ID generado con:

```
MD5( fechaTexto + textoTarea )  →  Base64 Web Safe
```

Este ID se guarda en la **nota** de la celda (invisible al usuario). Antes de importar, el sistema compara contra:
- IDs activos en el tablero (cualquier columna con tareas).
- IDs en la hoja Archivo.

Si el ID ya existe, la tarea **no se importa de nuevo**.
