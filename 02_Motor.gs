/**
 * ═══════════════════════════════════════════════════════════════
 * MOTOR DE PLANTILLAS — Proyecto Hefesto
 * Archivo: 02_Motor.gs
 * Propósito: CRUD de plantillas, escaneo de tags, generación
 * ═══════════════════════════════════════════════════════════════
 */

// ─── CATÁLOGO DE PLANTILLAS ─────────────────────────────────────

/**
 * Retorna todas las plantillas registradas.
 */
function obtenerPlantillas() {
  const data = leerTablaMotor(MOTOR_HOJAS.PLANTILLAS);
  return data
    .filter(row => row[0]) // Tiene ID
    .map(row => ({
      idPlantilla:    row[0],
      nombre:         row[1] || "",
      descripcion:    row[2] || "",
      idGoogleDoc:    row[3] || "",
      carpetaDefault: row[4] || "",
      camposJson:     row[5] || "[]",
      fechaCreacion:  _fmtFecha(row[6]),
      ultimaMod:      _fmtFecha(row[7]),
      activa:         row[8] === true || row[8] === "TRUE" || row[8] === "Activa"
    }));
}

/**
 * Registra una nueva plantilla en la BD.
 * @param {Object} datos - { nombre, descripcion, urlGoogleDoc, carpetaDefault }
 */
function registrarPlantilla(datos) {
  if (!datos.nombre || !datos.urlGoogleDoc) {
    return { success: false, message: "Nombre y URL del Google Doc son obligatorios." };
  }

  // Extraer ID del Google Doc desde la URL
  const idDoc = _extraerIdDeUrl(datos.urlGoogleDoc);
  if (!idDoc) {
    return { success: false, message: "No se pudo extraer el ID del Google Doc desde la URL proporcionada." };
  }

  // Verificar que el Doc existe y es accesible
  try {
    DocumentApp.openById(idDoc);
  } catch (e) {
    return { success: false, message: "No se puede acceder al Google Doc. Verifique que la URL es correcta y que tiene permisos de edición." };
  }

  // Escanear tags del documento
  let campos;
  try {
    campos = escanearTagsDocumento(idDoc);
  } catch (e) {
    return { success: false, message: "Error al escanear tags: " + e.message };
  }

  // Extraer ID de carpeta default (si viene)
  let idCarpeta = "";
  if (datos.carpetaDefault) {
    idCarpeta = _extraerIdDeUrl(datos.carpetaDefault) || datos.carpetaDefault;
  }

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const timestamp = new Date();
    const id = "TPL-" + timestamp.getTime();

    hoja.appendRow([
      id,                               // A: ID_PLANTILLA
      datos.nombre.trim(),              // B: NOMBRE
      (datos.descripcion || "").trim(), // C: DESCRIPCION
      idDoc,                            // D: ID_GOOGLE_DOC
      idCarpeta,                        // E: CARPETA_DESTINO_DEFAULT
      JSON.stringify(campos),           // F: CAMPOS_JSON
      timestamp,                        // G: FECHA_CREACION
      timestamp,                        // H: ULTIMA_MODIFICACION
      "Activa"                          // I: ACTIVA
    ]);

    return { idPlantilla: id, campos: campos, cantidadTags: campos.length };
  });
}

/**
 * Actualiza una plantilla existente.
 */
function actualizarPlantilla(datos) {
  if (!datos.idPlantilla) {
    return { success: false, message: "ID de plantilla es obligatorio." };
  }

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    let indiceFila = -1;

    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === datos.idPlantilla) {
        indiceFila = i + 1;
        break;
      }
    }
    if (indiceFila === -1) throw new Error("Plantilla no encontrada: " + datos.idPlantilla);

    if (datos.nombre) hoja.getRange(indiceFila, 2).setValue(datos.nombre.trim());
    if (datos.descripcion !== undefined) hoja.getRange(indiceFila, 3).setValue(datos.descripcion.trim());
    if (datos.carpetaDefault !== undefined) {
      const idCarpeta = _extraerIdDeUrl(datos.carpetaDefault) || datos.carpetaDefault;
      hoja.getRange(indiceFila, 5).setValue(idCarpeta);
    }
    if (datos.activa !== undefined) {
      hoja.getRange(indiceFila, 9).setValue(datos.activa ? "Activa" : "Inactiva");
    }

    hoja.getRange(indiceFila, 8).setValue(new Date()); // Ultima modificación

    return { ok: true };
  });
}

/**
 * Re-escanea los tags de una plantilla (si el Doc fue editado).
 */
function reescanearPlantilla(idPlantilla) {
  const plantillas = obtenerPlantillas();
  const pl = plantillas.find(p => p.idPlantilla === idPlantilla);
  if (!pl) return { success: false, message: "Plantilla no encontrada." };

  let campos;
  try {
    campos = escanearTagsDocumento(pl.idGoogleDoc);
  } catch (e) {
    return { success: false, message: "Error al escanear: " + e.message };
  }

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idPlantilla) {
        hoja.getRange(i + 1, 6).setValue(JSON.stringify(campos));
        hoja.getRange(i + 1, 8).setValue(new Date());
        break;
      }
    }
    return { campos: campos, cantidadTags: campos.length };
  });
}


// ─── ESCANEO AUTOMÁTICO DE TAGS ─────────────────────────────────

/**
 * Abre un Google Doc y extrae todos los tags <<TAG>> encontrados.
 * Retorna un array de objetos con metadata del campo.
 * @param {string} idDoc - ID del Google Doc plantilla
 * @returns {Array<{tag: string, nombre: string, tipo: string, requerido: boolean}>}
 */
function escanearTagsDocumento(idDoc) {
  const doc = DocumentApp.openById(idDoc);
  const tagsSet = new Set();

  // Escanear body
  const bodyText = doc.getBody().getText();
  _extraerTags(bodyText, tagsSet);

  // Escanear header si existe
  const header = doc.getHeader();
  if (header) _extraerTags(header.getText(), tagsSet);

  // Escanear footer si existe
  const footer = doc.getFooter();
  if (footer) _extraerTags(footer.getText(), tagsSet);

  // Convertir a array de campos con metadata inferida
  const campos = [];
  tagsSet.forEach(tag => {
    campos.push({
      tag: tag,                                    // Tag completo: <<NOMBRE_FISCAL>>
      nombre: _humanizarNombreTag(tag),           // Nombre legible: "Nombre Fiscal"
      tipo: _inferirTipoCampo(tag),               // "texto" | "fecha" | "numero" | "textarea"
      requerido: true                              // Por defecto todos requeridos
    });
  });

  return campos;
}

/**
 * Extrae tags con formato <<ALGO>> de un texto.
 */
function _extraerTags(texto, setDestino) {
  const regex = /<<([^>]+)>>/g;
  let match;
  while ((match = regex.exec(texto)) !== null) {
    setDestino.add(match[0]); // Tag completo: <<NOMBRE>>
  }
}

/**
 * Convierte <<NOMBRE_FISCAL>> → "Nombre Fiscal"
 */
function _humanizarNombreTag(tag) {
  return tag
    .replace(/<<|>>/g, "")
    .replace(/_/g, " ")
    .replace(/\b\w/g, c => c.toUpperCase())
    .trim();
}

/**
 * Infiere el tipo de input basado en el nombre del tag.
 */
function _inferirTipoCampo(tag) {
  const nombre = tag.toUpperCase();
  if (nombre.includes("FECHA")) return "fecha";
  if (nombre.includes("NUMERO") || nombre.includes("NUM") || nombre.includes("GRADO") || nombre.includes("RUT")) return "texto";
  if (nombre.includes("TEXTO_INICIO") || nombre.includes("DESCRIPCION") || nombre.includes("OBSERVACION") || nombre.includes("CONSIDERANDO")) return "textarea";
  return "texto";
}


// ─── GENERACIÓN DE DOCUMENTOS ───────────────────────────────────

/**
 * Genera un documento a partir de una plantilla y datos del formulario.
 * @param {string} idPlantilla - ID de la plantilla registrada
 * @param {Object} datosFormulario - { "<<TAG>>": "valor", ... }
 * @param {Object} opciones - { nombreArchivo, carpetaDestino, formato }
 *   formato: "gdoc" | "docx" | "ambos"
 * @returns {Object} { success, linkDoc, linkDocx, nombreArchivo }
 */
function generarDocumento(idPlantilla, datosFormulario, opciones) {
  // 1. Obtener datos de la plantilla
  const plantillas = obtenerPlantillas();
  const pl = plantillas.find(p => p.idPlantilla === idPlantilla);
  if (!pl) return { success: false, message: "Plantilla no encontrada." };
  if (!pl.activa) return { success: false, message: "Esta plantilla está desactivada." };

  const idDocOriginal = pl.idGoogleDoc;
  const formato = (opciones && opciones.formato) || "docx";

  // 2. Determinar carpeta destino
  let carpetaDestino;
  try {
    const idCarpeta = (opciones && opciones.carpetaDestino)
      ? (_extraerIdDeUrl(opciones.carpetaDestino) || opciones.carpetaDestino)
      : pl.carpetaDefault;

    if (idCarpeta) {
      carpetaDestino = DriveApp.getFolderById(idCarpeta);
    } else {
      carpetaDestino = DriveApp.getRootFolder();
    }
  } catch (e) {
    return { success: false, message: "No se pudo acceder a la carpeta destino: " + e.message };
  }

  // 3. Determinar nombre del archivo
  const nombreBase = (opciones && opciones.nombreArchivo)
    ? opciones.nombreArchivo.trim()
    : pl.nombre + " - " + new Date().toISOString().split("T")[0];
  const nombreLimpio = nombreBase.replace(/[\/\\:*?"<>|]/g, "-").substring(0, 120);

  // 4. Copiar plantilla
  let copia;
  try {
    const original = DriveApp.getFileById(idDocOriginal);
    copia = original.makeCopy(nombreLimpio, carpetaDestino);
  } catch (e) {
    return { success: false, message: "Error al copiar la plantilla: " + e.message };
  }

  // 5. Reemplazar tags
  try {
    const doc = DocumentApp.openById(copia.getId());
    const body = doc.getBody();
    const header = doc.getHeader();
    const footer = doc.getFooter();

    for (const [tag, valor] of Object.entries(datosFormulario)) {
      const valorLimpio = (valor !== null && valor !== undefined) ? String(valor) : "";
      body.replaceText(_escaparRegex(tag), valorLimpio);
      if (header) header.replaceText(_escaparRegex(tag), valorLimpio);
      if (footer) footer.replaceText(_escaparRegex(tag), valorLimpio);
    }

    doc.saveAndClose();
  } catch (e) {
    // Limpiar copia si falla el reemplazo
    try { DriveApp.getFileById(copia.getId()).setTrashed(true); } catch(x) {}
    return { success: false, message: "Error al reemplazar tags: " + e.message };
  }

  // 6. Exportar según formato
  const resultado = {
    success: true,
    nombreArchivo: nombreLimpio,
    linkGDoc: null,
    linkDocx: null,
    linkDescarga: null
  };

  if (formato === "gdoc") {
    // Solo mantener el Google Doc
    resultado.linkGDoc = copia.getUrl();

  } else if (formato === "docx" || formato === "ambos") {
    // Exportar como .docx
    try {
      const blob = _exportarComoDocx(copia.getId(), nombreLimpio);
      const archivoDocx = carpetaDestino.createFile(blob);
      resultado.linkDocx = archivoDocx.getUrl();
      resultado.linkDescarga = archivoDocx.getDownloadUrl();

      if (formato === "docx") {
        // Eliminar la copia Google Doc intermedia
        copia.setTrashed(true);
      } else {
        // Mantener ambos
        resultado.linkGDoc = copia.getUrl();
      }
    } catch (e) {
      // Si falla la exportación, mantener el Google Doc como fallback
      resultado.linkGDoc = copia.getUrl();
      resultado.advertencia = "No se pudo exportar como .docx: " + e.message + ". Se mantuvo el Google Doc.";
    }
  }

  return resultado;
}

/**
 * Exporta un Google Doc como blob .docx
 */
function _exportarComoDocx(idDoc, nombre) {
  const url = "https://docs.google.com/document/d/" + idDoc + "/export?format=docx";
  const token = ScriptApp.getOAuthToken();
  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: "Bearer " + token },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error("Error HTTP " + response.getResponseCode() + " al exportar.");
  }

  const blob = response.getBlob();
  blob.setName(nombre + ".docx");
  return blob;
}


// ─── UTILIDADES INTERNAS ────────────────────────────────────────

function _extraerIdDeUrl(url) {
  if (!url) return null;
  // Google Docs: /document/d/ID/
  let match = String(url).match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];
  // Google Drive folders: /folders/ID
  match = String(url).match(/folders\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];
  // ID suelto (25+ caracteres alfanuméricos)
  match = String(url).match(/^([a-zA-Z0-9_-]{25,})$/);
  if (match) return match[1];
  return null;
}

function _escaparRegex(texto) {
  return texto.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function _fmtFecha(val) {
  if (!val) return "";
  try {
    const d = val instanceof Date ? val : new Date(val);
    if (isNaN(d.getTime())) return String(val);
    return Utilities.formatDate(d, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm");
  } catch (e) {
    return String(val);
  }
}


// ─── FUNCIÓN DE APOYO: LISTAR CARPETAS PARA EL PICKER ──────────

/**
 * Lista carpetas raíz del Drive para el selector de destino.
 */
function listarCarpetasRaiz() {
  try {
    const raiz = DriveApp.getRootFolder();
    const iter = raiz.getFolders();
    const carpetas = [];
    let count = 0;
    while (iter.hasNext() && count < 50) {
      const f = iter.next();
      carpetas.push({ id: f.getId(), nombre: f.getName(), url: f.getUrl() });
      count++;
    }
    carpetas.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    return { success: true, carpetas: carpetas };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

/**
 * Lista subcarpetas dentro de una carpeta.
 */
function listarSubcarpetas(idCarpeta) {
  try {
    const carpeta = DriveApp.getFolderById(idCarpeta);
    const iter = carpeta.getFolders();
    const subcarpetas = [];
    while (iter.hasNext()) {
      const f = iter.next();
      subcarpetas.push({ id: f.getId(), nombre: f.getName(), url: f.getUrl() });
    }
    subcarpetas.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    return { success: true, carpetas: subcarpetas, nombrePadre: carpeta.getName() };
  } catch (e) {
    return { success: false, message: e.message };
  }
}