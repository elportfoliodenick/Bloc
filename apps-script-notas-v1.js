// ============================================================================
// MI BLOC PRO - Servidor Google Apps Script (v1)
// Sincronización multiusuario de Carpetas (orden manual) y Notas + Tablas Excel
// ============================================================================
const API_VERSION = 1;
const PIN_INICIAL = "1234"; // Cambia esta contraseña inicial si quieres
const OVERFLOW_LIMIT = 45000; // Google Sheets admite 50.000 chars por celda
const OVERFLOW_FOLDER_NAME = "MiBlocPro_NotasLargas";

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    const action = String(p.action || "ping").trim();

    if (action === "ping") {
      return jsonOut({ ok: true, apiVersion: API_VERSION, app: "MiBlocPro" });
    }

    const perfil = normalizarPerfil(p.perfil);
    const pin = String(p.pin || "").trim();
    if (!perfil || !pin) {
      return jsonOut({ ok: false, error: "Falta perfil o contraseña", apiVersion: API_VERSION });
    }

    asegurarEstructura();

    if (action === "login" || action === "pull") {
      const auth = verificarPerfil(perfil, pin);
      if (!auth.ok) return jsonOut({ ok: false, error: auth.error, apiVersion: API_VERSION });
      const data = leerDatosPerfil(auth.perfil);
      return jsonOut({
        ok: true,
        apiVersion: API_VERSION,
        perfil: auth.perfil,
        folders: data.folders,
        notes: data.notes,
        serverTime: Date.now()
      });
    }

    return jsonOut({ ok: false, error: "Acción GET no reconocida", apiVersion: API_VERSION });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err.message || err), apiVersion: API_VERSION });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const action = String(body.action || "sync").trim();

    asegurarEstructura();

    if (action === "register") {
      const perfil = normalizarPerfil(body.perfil);
      const pin = String(body.pin || "").trim();
      if (!perfil || perfil.length < 2) {
        return jsonOut({ ok: false, error: "El nombre de perfil debe tener al menos 2 caracteres", apiVersion: API_VERSION });
      }
      if (!pin || pin.length < 3) {
        return jsonOut({ ok: false, error: "La contraseña debe tener al menos 3 caracteres", apiVersion: API_VERSION });
      }
      const res = crearPerfil(perfil, pin);
      if (!res.ok) return jsonOut({ ok: false, error: res.error, apiVersion: API_VERSION });
      return jsonOut({
        ok: true,
        apiVersion: API_VERSION,
        perfil: res.perfil,
        folders: [],
        notes: [],
        serverTime: Date.now()
      });
    }

    const perfil = normalizarPerfil(body.perfil);
    const pin = String(body.pin || "").trim();
    const auth = verificarPerfil(perfil, pin);
    if (!auth.ok) return jsonOut({ ok: false, error: auth.error, apiVersion: API_VERSION });

    if (action === "sync") {
      const clientFolders = Array.isArray(body.folders) ? body.folders : [];
      const clientNotes = Array.isArray(body.notes) ? body.notes : [];
      const lastSyncAt = Number(body.lastSyncAt) || 0;

      const merged = sincronizarPerfil(auth.perfil, clientFolders, clientNotes, lastSyncAt);
      return jsonOut({
        ok: true,
        apiVersion: API_VERSION,
        perfil: auth.perfil,
        folders: merged.folders,
        notes: merged.notes,
        conflicts: merged.conflicts,
        serverTime: Date.now()
      });
    }

    if (action === "changePin") {
      const newPin = String(body.newPin || "").trim();
      if (newPin.length < 3) {
        return jsonOut({ ok: false, error: "La nueva contraseña es muy corta", apiVersion: API_VERSION });
      }
      cambiarPinPerfil(auth.perfil, newPin);
      return jsonOut({ ok: true, apiVersion: API_VERSION, message: "Contraseña actualizada" });
    }

    return jsonOut({ ok: false, error: "Acción POST no reconocida", apiVersion: API_VERSION });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err.message || err), apiVersion: API_VERSION });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// ============================================================================
// ESTRUCTURA DE HOJAS EN GOOGLE SHEETS
// ============================================================================
function asegurarEstructura() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let shPerfiles = ss.getSheetByName("Perfiles");
  if (!shPerfiles) {
    shPerfiles = ss.insertSheet("Perfiles");
    shPerfiles.appendRow(["perfil", "pin", "creadoEn", "ultimoAcceso"]);
    shPerfiles.getRange(1, 1, 1, 4).setFontWeight("bold");
    shPerfiles.setFrozenRows(1);
    shPerfiles.appendRow(["Principal", PIN_INICIAL, Date.now(), Date.now()]);
  }

  let shCarpetas = ss.getSheetByName("Carpetas");
  if (!shCarpetas) {
    shCarpetas = ss.insertSheet("Carpetas");
    shCarpetas.appendRow(["perfil", "id", "nombre", "orden", "updatedAt", "deleted"]);
    shCarpetas.getRange(1, 1, 1, 6).setFontWeight("bold");
    shCarpetas.setFrozenRows(1);
  }

  let shNotas = ss.getSheetByName("Notas");
  if (!shNotas) {
    shNotas = ss.insertSheet("Notas");
    shNotas.appendRow(["perfil", "id", "folderId", "titulo", "contenido", "textoPlano", "orden", "updatedAt", "deleted", "driveFileId"]);
    shNotas.getRange(1, 1, 1, 10).setFontWeight("bold");
    shNotas.setFrozenRows(1);
  }
}

function normalizarPerfil(nombre) {
  return String(nombre || "").trim().slice(0, 40);
}

function verificarPerfil(perfil, pin) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Perfiles");
  const rows = sh.getDataRange().getValues();
  const target = perfil.toLowerCase();

  for (let i = 1; i < rows.length; i++) {
    const pName = String(rows[i][0] || "").trim();
    const pPin = String(rows[i][1] || "").trim();
    if (pName.toLowerCase() === target) {
      if (pPin !== pin) return { ok: false, error: "Contraseña incorrecta" };
      sh.getRange(i + 1, 4).setValue(Date.now());
      return { ok: true, perfil: pName };
    }
  }
  return { ok: false, error: "El perfil '" + perfil + "' no existe. Puedes crearlo nuevo." };
}

function crearPerfil(perfil, pin) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Perfiles");
  const rows = sh.getDataRange().getValues();
  const target = perfil.toLowerCase();

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim().toLowerCase() === target) {
      return { ok: false, error: "Ese nombre de perfil ya existe" };
    }
  }
  const now = Date.now();
  sh.appendRow([perfil, pin, now, now]);
  return { ok: true, perfil: perfil };
}

function cambiarPinPerfil(perfil, newPin) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Perfiles");
  const rows = sh.getDataRange().getValues();
  const target = perfil.toLowerCase();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || "").trim().toLowerCase() === target) {
      sh.getRange(i + 1, 2).setValue(newPin);
      return;
    }
  }
}

// ============================================================================
// OVERFLOW EN GOOGLE DRIVE PARA NOTAS MUY LARGAS (>45.000 CARACTERES)
// ============================================================================
function getOverflowFolder() {
  const it = DriveApp.getFoldersByName(OVERFLOW_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(OVERFLOW_FOLDER_NAME);
}

function guardarContenidoOverflow(noteId, contenido, existingFileId) {
  const folder = getOverflowFolder();
  if (existingFileId) {
    try {
      const f = DriveApp.getFileById(existingFileId);
      f.setContent(contenido);
      return existingFileId;
    } catch (_) {}
  }
  const file = folder.createFile("nota_" + noteId + ".html", contenido, MimeType.PLAIN_TEXT);
  return file.getId();
}

function leerContenidoOverflow(fileId) {
  if (!fileId) return "";
  try {
    return DriveApp.getFileById(fileId).getBlob().getDataAsString("UTF-8");
  } catch (_) {
    return "";
  }
}

// ============================================================================
// LECTURA Y SINCRONIZACIÓN CON RESOLUCIÓN DE CONFLICTOS
// ============================================================================
function leerDatosPerfil(perfil) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const target = perfil.toLowerCase();

  const shC = ss.getSheetByName("Carpetas");
  const cRows = shC.getDataRange().getValues();
  const folders = [];
  for (let i = 1; i < cRows.length; i++) {
    if (String(cRows[i][0] || "").trim().toLowerCase() === target) {
      folders.push({
        id: String(cRows[i][1] || ""),
        name: String(cRows[i][2] || "General"),
        order: Number(cRows[i][3]) || 0,
        updatedAt: Number(cRows[i][4]) || 0,
        deleted: cRows[i][5] === true || String(cRows[i][5]).toUpperCase() === "TRUE"
      });
    }
  }

  const shN = ss.getSheetByName("Notas");
  const nRows = shN.getDataRange().getValues();
  const notes = [];
  for (let i = 1; i < nRows.length; i++) {
    if (String(nRows[i][0] || "").trim().toLowerCase() === target) {
      const driveId = String(nRows[i][9] || "").trim();
      let content = String(nRows[i][4] || "");
      if (driveId) {
        const overflow = leerContenidoOverflow(driveId);
        if (overflow) content = overflow;
      }
      notes.push({
        id: String(nRows[i][1] || ""),
        folderId: String(nRows[i][2] || ""),
        title: String(nRows[i][3] || "Sin título"),
        content: content,
        plainText: String(nRows[i][5] || ""),
        order: Number(nRows[i][6]) || 0,
        updatedAt: Number(nRows[i][7]) || 0,
        deleted: nRows[i][8] === true || String(nRows[i][8]).toUpperCase() === "TRUE",
        driveFileId: driveId
      });
    }
  }

  return { folders: folders, notes: notes };
}

function sincronizarPerfil(perfil, clientFolders, clientNotes, lastSyncAt) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const target = perfil.toLowerCase();
  const conflicts = [];

  // --- 1. MERGE CARPETAS ---
  const shC = ss.getSheetByName("Carpetas");
  const cRows = shC.getDataRange().getValues();
  const remoteFolderMap = {};
  const otherFolderRows = [];

  for (let i = 1; i < cRows.length; i++) {
    if (String(cRows[i][0] || "").trim().toLowerCase() === target) {
      const f = {
        id: String(cRows[i][1] || ""),
        name: String(cRows[i][2] || "General"),
        order: Number(cRows[i][3]) || 0,
        updatedAt: Number(cRows[i][4]) || 0,
        deleted: cRows[i][5] === true || String(cRows[i][5]).toUpperCase() === "TRUE"
      };
      if (f.id) remoteFolderMap[f.id] = f;
    } else {
      otherFolderRows.push(cRows[i]);
    }
  }

  const hasRemoteFolders = Object.keys(remoteFolderMap).length > 0;
  clientFolders.forEach(function(cf) {
    if (!cf || !cf.id) return;
    const cUpd = Number(cf.updatedAt) || 0;
    // Ignorar datos de ejemplo vacíos (updatedAt === 0) si ya existen datos reales en la nube
    if (cUpd === 0 && hasRemoteFolders) return;

    const rf = remoteFolderMap[cf.id];
    if (!rf || cUpd >= rf.updatedAt) {
      remoteFolderMap[cf.id] = {
        id: String(cf.id),
        name: String(cf.name || "Sin nombre"),
        order: Number(cf.order) || 0,
        updatedAt: cUpd || Date.now(),
        deleted: !!cf.deleted
      };
    }
  });

  const mergedFolders = Object.keys(remoteFolderMap).map(function(k) { return remoteFolderMap[k]; });
  const newFolderRows = otherFolderRows.concat(mergedFolders.map(function(f) {
    return [perfil, f.id, f.name, f.order, f.updatedAt, f.deleted];
  }));

  reescribirHoja(shC, ["perfil", "id", "nombre", "orden", "updatedAt", "deleted"], newFolderRows);

  // --- 2. MERGE NOTAS (CON PROTECCIÓN ANTI-CONFLICTOS) ---
  const shN = ss.getSheetByName("Notas");
  const nRows = shN.getDataRange().getValues();
  const remoteNoteMap = {};
  const otherNoteRows = [];

  for (let i = 1; i < nRows.length; i++) {
    if (String(nRows[i][0] || "").trim().toLowerCase() === target) {
      const driveId = String(nRows[i][9] || "").trim();
      let content = String(nRows[i][4] || "");
      if (driveId) {
        const overflow = leerContenidoOverflow(driveId);
        if (overflow) content = overflow;
      }
      const n = {
        id: String(nRows[i][1] || ""),
        folderId: String(nRows[i][2] || ""),
        title: String(nRows[i][3] || "Sin título"),
        content: content,
        plainText: String(nRows[i][5] || ""),
        order: Number(nRows[i][6]) || 0,
        updatedAt: Number(nRows[i][7]) || 0,
        deleted: nRows[i][8] === true || String(nRows[i][8]).toUpperCase() === "TRUE",
        driveFileId: driveId
      };
      if (n.id) remoteNoteMap[n.id] = n;
    } else {
      otherNoteRows.push(nRows[i]);
    }
  }

  const hasRemoteNotes = Object.keys(remoteNoteMap).length > 0;
  clientNotes.forEach(function(cn) {
    if (!cn || !cn.id) return;
    const cUpd = Number(cn.updatedAt) || 0;
    if (cUpd === 0 && hasRemoteNotes) return;

    const rn = remoteNoteMap[cn.id];
    if (!rn) {
      remoteNoteMap[cn.id] = {
        id: String(cn.id),
        folderId: String(cn.folderId || ""),
        title: String(cn.title || "Sin título"),
        content: String(cn.content || ""),
        plainText: String(cn.plainText || "").slice(0, 40000),
        order: Number(cn.order) || 0,
        updatedAt: cUpd || Date.now(),
        deleted: !!cn.deleted,
        driveFileId: ""
      };
      return;
    }

    // Detectar conflicto real: ambos modificados después del último sync y contenido distinto
    const bothEdited = lastSyncAt > 0 && cUpd > lastSyncAt && rn.updatedAt > lastSyncAt;
    const diffContent = String(cn.content || "") !== String(rn.content || "");
    if (bothEdited && diffContent && !cn.deleted && !rn.deleted) {
      const loser = cUpd >= rn.updatedAt ? rn : cn;
      const copyId = "note_conf_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
      remoteNoteMap[copyId] = {
        id: copyId,
        folderId: String(loser.folderId || rn.folderId || ""),
        title: String(loser.title || "Nota") + " (copia conflicto)",
        content: String(loser.content || ""),
        plainText: String(loser.plainText || "").slice(0, 40000),
        order: (Number(loser.order) || 0) + 0.5,
        updatedAt: Date.now(),
        deleted: false,
        driveFileId: ""
      };
      conflicts.push(rn.title);
    }

    if (cUpd >= rn.updatedAt) {
      remoteNoteMap[cn.id] = {
        id: String(cn.id),
        folderId: String(cn.folderId || ""),
        title: String(cn.title || "Sin título"),
        content: String(cn.content || ""),
        plainText: String(cn.plainText || "").slice(0, 40000),
        order: Number(cn.order) || 0,
        updatedAt: cUpd,
        deleted: !!cn.deleted,
        driveFileId: rn.driveFileId || ""
      };
    }
  });

  const mergedNotes = Object.keys(remoteNoteMap).map(function(k) { return remoteNoteMap[k]; });
  const newNoteRows = otherNoteRows.concat(mergedNotes.map(function(n) {
    let cellContent = n.content;
    let driveId = n.driveFileId || "";
    if (cellContent.length > OVERFLOW_LIMIT) {
      driveId = guardarContenidoOverflow(n.id, cellContent, driveId);
      n.driveFileId = driveId;
      cellContent = "[Almacenado en Google Drive: " + driveId + "]";
    } else if (driveId) {
      // Si se redujo de tamaño, volver a guardar en la celda
      driveId = "";
      n.driveFileId = "";
    }
    return [
      perfil,
      n.id,
      n.folderId,
      n.title,
      cellContent,
      String(n.plainText || "").slice(0, 40000),
      n.order,
      n.updatedAt,
      n.deleted,
      driveId
    ];
  }));

  reescribirHoja(
    shN,
    ["perfil", "id", "folderId", "titulo", "contenido", "textoPlano", "orden", "updatedAt", "deleted", "driveFileId"],
    newNoteRows
  );

  return { folders: mergedFolders, notes: mergedNotes, conflicts: conflicts };
}

function reescribirHoja(sheet, headers, rows) {
  sheet.clearContents();
  const all = [headers].concat(rows);
  sheet.getRange(1, 1, all.length, headers.length).setValues(all);
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
