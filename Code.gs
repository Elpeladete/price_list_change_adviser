// ============================================================
//  PRICE LIST CHANGE ADVISER
//  Monitorea una carpeta de Google Drive y notifica vía WhatsApp
//  usando la API de Wazzup ante cualquier cambio, indicando
//  qué archivo fue modificado y por quién.
//
//  Estrategia: script STANDALONE con polling cada 1 minuto.
//  Funciona con .xlsx, Google Sheets y cualquier formato.
//  Solo requiere acceso de lectura a la carpeta.
//  Debounce de 5 minutos: espera inactividad antes de notificar.
//
//  INSTALACIÓN (ejecutar una sola vez en orden):
//    1. Ejecutar setApiKey() con tu API key real.
//    2. Ejecutar initSnapshot() para registrar el estado inicial.
//    3. Ejecutar installTriggers().
//    4. Autorizar los permisos cuando Google lo solicite.
// ============================================================

// ------------------------------------------------------------
//  CONFIGURACIÓN
// ------------------------------------------------------------
var CONFIG = {
  // ID de la carpeta a monitorear (extraído de la URL de Drive)
  folderId: "12kTBaAyDyQdANVggJ-QiMZsjIvDY9CyK",

  // UUID del canal de WhatsApp en Wazzup
  // Panel Wazzup → Canales → tu canal → ID
  channelId: "5d636b50-9ebc-4690-8c8c-ad6fb44bbcc7",

  // Tipo de chat
  chatType: "whatsgroup",

  // ID del grupo de WhatsApp
  chatId: "120363386883749866",

  // Minutos de inactividad antes de enviar el aviso
  debounceMinutes: 5,
};

// Claves internas de PropertiesService (no modificar)
var PROPS = {
  apiKey:         "WAZZUP_API_KEY",
  snapshot:       "FOLDER_SNAPSHOT",       // JSON: estado de todos los archivos
  lastChangeTime: "LAST_CHANGE_TIMESTAMP", // momento del último cambio detectado
  pendingChanges: "PENDING_CHANGES",       // JSON: cambios acumulados sin notificar
  notified:       "NOTIFIED_FOR_BATCH",
};


// ============================================================
//  SETUP — ejecutar estos solo una vez, manualmente
// ============================================================

/**
 * Guarda la API key de Wazzup en las propiedades del script.
 * Reemplazá el valor antes de ejecutar.
 */
function setApiKey() {
  var apiKey = "9a807d7e759044d78ae1049e5ef2e273"; // ← ejecutar y luego borrar el valor
  PropertiesService.getScriptProperties().setProperty(PROPS.apiKey, apiKey);
  Logger.log("API key guardada correctamente.");
}

/**
 * Registra el estado actual de la carpeta como línea base.
 * Ejecutar UNA VEZ antes de installTriggers().
 */
function initSnapshot() {
  var snapshot = buildFolderSnapshot();
  var props = PropertiesService.getScriptProperties();
  props.setProperty(PROPS.snapshot, JSON.stringify(snapshot));
  props.deleteProperty(PROPS.lastChangeTime);
  props.deleteProperty(PROPS.pendingChanges);
  props.deleteProperty(PROPS.notified);
  var count = Object.keys(snapshot).length;
  Logger.log("Snapshot inicial guardado. Archivos registrados: " + count);
  for (var id in snapshot) {
    Logger.log("  - " + snapshot[id].n + " (modificado: " + new Date(snapshot[id].t).toLocaleString() + ")");
  }
}

/**
 * Instala el trigger de polling (cada 1 minuto).
 * Ejecutar manualmente UNA SOLA VEZ después de initSnapshot().
 */
function installTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === "pollForChanges") {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger("pollForChanges")
    .timeBased()
    .everyMinutes(1)
    .create();
  Logger.log("Trigger de polling instalado: pollForChanges cada 1 minuto.");
}

/**
 * Elimina todos los triggers y resetea el estado.
 */
function uninstallTriggers() {
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    ScriptApp.deleteTrigger(triggers[i]);
  }
  var props = PropertiesService.getScriptProperties();
  props.deleteProperty(PROPS.lastChangeTime);
  props.deleteProperty(PROPS.pendingChanges);
  props.deleteProperty(PROPS.notified);
  Logger.log("Todos los triggers eliminados.");
}


// ============================================================
//  LÓGICA PRINCIPAL
// ============================================================

/**
 * Función invocada por el trigger cada 1 minuto.
 * Compara el estado actual de la carpeta con el snapshot guardado.
 * Acumula cambios (quién modificó qué) y envía notificación
 * después de N minutos de inactividad.
 */
function pollForChanges() {
  var props = PropertiesService.getScriptProperties();
  var now = new Date().getTime();

  var storedSnapshotStr = props.getProperty(PROPS.snapshot);
  var storedSnapshot = storedSnapshotStr ? JSON.parse(storedSnapshotStr) : {};
  var currentSnapshot = buildFolderSnapshot();

  var changes = detectChanges(storedSnapshot, currentSnapshot);

  if (changes.length > 0) {
    // Acumular cambios en pendingChanges (keyed by fileId para evitar duplicados)
    var pendingStr = props.getProperty(PROPS.pendingChanges);
    var pending = pendingStr ? JSON.parse(pendingStr) : {};

    for (var i = 0; i < changes.length; i++) {
      var c = changes[i];
      pending[c.id] = c; // sobrescribe si el mismo archivo cambió de nuevo
      Logger.log("Cambio detectado → " + c.event + ": \"" + c.name + "\" por " + c.modifiedBy);
    }

    props.setProperty(PROPS.snapshot, JSON.stringify(currentSnapshot));
    props.setProperty(PROPS.lastChangeTime, now.toString());
    props.setProperty(PROPS.pendingChanges, JSON.stringify(pending));
    props.setProperty(PROPS.notified, "false");
    return;
  }

  // Sin cambios nuevos: verificar si debemos enviar la notificación pendiente
  var notified = props.getProperty(PROPS.notified);
  if (notified === "true") return;

  var lastChangeStr = props.getProperty(PROPS.lastChangeTime);
  if (!lastChangeStr) return;

  var minutesElapsed = (now - parseInt(lastChangeStr, 10)) / 60000;

  if (minutesElapsed >= CONFIG.debounceMinutes) {
    var pendingStr2 = props.getProperty(PROPS.pendingChanges);
    var pending2 = pendingStr2 ? JSON.parse(pendingStr2) : {};
    var changeList = Object.values ? Object.values(pending2) : objValues(pending2);

    if (changeList.length === 0) {
      props.setProperty(PROPS.notified, "true");
      return;
    }

    var message = formatMessage(changeList);
    Logger.log("Enviando notificación con " + changeList.length + " cambio(s)...");

    var result = sendWazzupMessage(message);
    if (result.success) {
      Logger.log("Mensaje enviado. messageId: " + result.messageId);
      props.setProperty(PROPS.notified, "true");
      props.deleteProperty(PROPS.pendingChanges);
    } else {
      Logger.log("Error al enviar: " + result.error);
    }
  } else {
    Logger.log(
      "Cambios pendientes. Tiempo transcurrido: " +
      minutesElapsed.toFixed(1) + " / " + CONFIG.debounceMinutes + " min."
    );
  }
}

/**
 * Obtiene el estado actual de todos los archivos de la carpeta.
 * @returns {Object} { fileId: { n: name, t: modifiedTime_ms, by: modifierName, email: modifierEmail } }
 */
function buildFolderSnapshot() {
  var snapshot = {};
  collectFilesRecursive(DriveApp.getFolderById(CONFIG.folderId), snapshot);
  return snapshot;
}

/**
 * Recorre una carpeta y todas sus subcarpetas de forma recursiva,
 * agregando cada archivo al snapshot.
 */
function collectFilesRecursive(folder, snapshot) {
  // Archivos en esta carpeta
  var files = folder.getFiles();
  while (files.hasNext()) {
    var file = files.next();
    var fileId = file.getId();
    var modName  = "Desconocido";
    var modEmail = "";

    try {
      var meta = Drive.Files.get(fileId, { fields: "lastModifyingUser" });
      if (meta.lastModifyingUser) {
        modName  = meta.lastModifyingUser.displayName || meta.lastModifyingUser.emailAddress || "Desconocido";
        modEmail = meta.lastModifyingUser.emailAddress || "";
      }
    } catch (e) {
      // si el archivo no soporta este campo, continuar sin info de usuario
    }

    snapshot[fileId] = {
      n:     file.getName(),
      t:     file.getLastUpdated().getTime(),
      by:    modName,
      email: modEmail,
    };
  }

  // Subcarpetas: recursión
  var subfolders = folder.getFolders();
  while (subfolders.hasNext()) {
    collectFilesRecursive(subfolders.next(), snapshot);
  }
}

/**
 * Compara dos snapshots y devuelve los cambios detectados.
 * @returns {Array} lista de objetos de cambio
 */
function detectChanges(oldSnap, newSnap) {
  var changes = [];
  var now = new Date();

  // Archivos nuevos o modificados
  for (var id in newSnap) {
    var newFile = newSnap[id];
    if (!oldSnap[id]) {
      changes.push({
        id:         id,
        name:       newFile.n,
        event:      "Archivo agregado",
        modifiedBy: newFile.by,
        email:      newFile.email,
        modifiedAt: new Date(newFile.t).toLocaleString(),
      });
    } else if (newFile.t !== oldSnap[id].t) {
      changes.push({
        id:         id,
        name:       newFile.n,
        event:      "Archivo modificado",
        modifiedBy: newFile.by,
        email:      newFile.email,
        modifiedAt: new Date(newFile.t).toLocaleString(),
      });
    }
  }

  // Archivos eliminados o movidos fuera de la carpeta
  for (var oldId in oldSnap) {
    if (!newSnap[oldId]) {
      changes.push({
        id:         oldId,
        name:       oldSnap[oldId].n,
        event:      "Archivo eliminado/movido",
        modifiedBy: "—",
        email:      "",
        modifiedAt: now.toLocaleString(),
      });
    }
  }

  return changes;
}

/**
 * Formatea la lista de cambios en un mensaje de WhatsApp legible.
 * @param {Array} changeList
 * @returns {string}
 */
function formatMessage(changeList) {
  var lines = [];
  lines.push("⚠️ *Cambios detectados en la carpeta de listas de precios*");
  lines.push("");

  for (var i = 0; i < changeList.length; i++) {
    var c = changeList[i];
    lines.push("📄 *" + c.name + "*");
    lines.push("   • " + c.event);
    lines.push("   • Por: " + c.modifiedBy + (c.email ? " (" + c.email + ")" : ""));
    lines.push("   • Fecha: " + c.modifiedAt);
    if (i < changeList.length - 1) lines.push("");
  }

  return lines.join("\n");
}

// Polyfill para Object.values (Apps Script usa V8 pero por compatibilidad)
function objValues(obj) {
  return Object.keys(obj).map(function(k) { return obj[k]; });
}


// ============================================================
//  API WAZZUP
// ============================================================

/**
 * Realiza el POST a la API de Wazzup para enviar el mensaje al grupo.
 */
function sendWazzupMessage(text) {
  var apiKey = PropertiesService.getScriptProperties().getProperty(PROPS.apiKey);

  if (!apiKey) {
    return { success: false, messageId: null, error: "API key no configurada. Ejecutar setApiKey() primero." };
  }

  var payload = JSON.stringify({
    channelId: CONFIG.channelId,
    chatType:  CONFIG.chatType,
    chatId:    CONFIG.chatId,
    text:      text,
  });

  var options = {
    method:             "post",
    contentType:        "application/json",
    headers: {
      "Authorization": "Bearer " + apiKey,
    },
    payload:            payload,
    muteHttpExceptions: true,
  };

  try {
    var response = UrlFetchApp.fetch("https://api.wazzup24.com/v3/message", options);
    var code = response.getResponseCode();
    var body = JSON.parse(response.getContentText());

    if (code === 201) {
      return { success: true, messageId: body.messageId, error: null };
    } else {
      return { success: false, messageId: null, error: "HTTP " + code + " — " + JSON.stringify(body) };
    }
  } catch (err) {
    return { success: false, messageId: null, error: err.toString() };
  }
}


// ============================================================
//  UTILIDADES DE DIAGNÓSTICO
// ============================================================

/**
 * Envía un mensaje de prueba inmediatamente para verificar
 * que la API key y el chatId son correctos.
 */
function testSendMessage() {
  var result = sendWazzupMessage("🔧 Mensaje de prueba desde Price List Change Adviser.");
  if (result.success) {
    Logger.log("✅ Prueba exitosa. messageId: " + result.messageId);
  } else {
    Logger.log("❌ Error en prueba: " + result.error);
  }
}

/**
 * Muestra el estado completo del script en los logs.
 */
function showStatus() {
  var props = PropertiesService.getScriptProperties();
  var hasKey      = !!props.getProperty(PROPS.apiKey);
  var snapStr     = props.getProperty(PROPS.snapshot);
  var lastChange  = props.getProperty(PROPS.lastChangeTime);
  var pendingStr  = props.getProperty(PROPS.pendingChanges);
  var notified    = props.getProperty(PROPS.notified);

  var fileCount   = snapStr ? Object.keys(JSON.parse(snapStr)).length : 0;
  var pendCount   = pendingStr ? Object.keys(JSON.parse(pendingStr)).length : 0;

  var triggers = ScriptApp.getProjectTriggers();
  var triggerList = triggers.map(function(t) {
    return t.getHandlerFunction() + " (" + t.getEventType() + ") [" + t.getUniqueId() + "]";
  });

  Logger.log("=== Estado del script ===");
  Logger.log("API key configurada:      " + (hasKey ? "SÍ" : "NO ← ejecutar setApiKey()"));
  Logger.log("Archivos en snapshot:     " + (snapStr ? fileCount : "ninguno ← ejecutar initSnapshot()"));
  Logger.log("Último cambio detectado:  " + (lastChange ? new Date(parseInt(lastChange, 10)).toLocaleString() : "ninguno"));
  Logger.log("Cambios pendientes:       " + pendCount);
  Logger.log("Notificación enviada:     " + (notified || "n/a"));
  Logger.log("Triggers activos (" + triggers.length + "):");
  triggerList.forEach(function(t) { Logger.log("  - " + t); });
  Logger.log("CONFIG.folderId:          " + CONFIG.folderId);
  Logger.log("CONFIG.channelId:         " + CONFIG.channelId);
  Logger.log("CONFIG.chatId:            " + CONFIG.chatId);
  Logger.log("CONFIG.debounceMinutes:   " + CONFIG.debounceMinutes);
}
