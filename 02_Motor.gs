/**
 * ═══════════════════════════════════════════════════════════════
 * MOTOR DE PLANTILLAS — Proyecto Hefesto v2
 * Archivo: 02_Motor.gs
 * Propósito: CRUD de plantillas, escaneo de tags {{CAMPO}},
 *            gestión híbrida de campos, Bases de Contenido,
 *            generación de documentos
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
 * Crea una plantilla DESDE CERO en Hefesto.
 * Genera un Google Doc con los marcadores {{CAMPO}} insertados.
 * @param {Object} datos - { nombre, descripcion, campos[], carpetaDefault }
 *   campos: [{ tag, nombre, tipo, requerido }]
 */
function crearPlantillaDesdeHefesto(datos) {
  if (!datos.nombre) {
    return { success: false, message: "El nombre de la plantilla es obligatorio." };
  }
  if (!datos.campos || datos.campos.length === 0) {
    return { success: false, message: "Debe definir al menos un campo para la plantilla." };
  }

  // 1. Determinar carpeta donde se guardará el Google Doc plantilla
  let carpetaDoc;
  let idCarpeta = "";
  try {
    if (datos.carpetaDefault) {
      idCarpeta = _extraerIdDeUrl(datos.carpetaDefault) || datos.carpetaDefault;
      carpetaDoc = DriveApp.getFolderById(idCarpeta);
    } else {
      carpetaDoc = DriveApp.getRootFolder();
    }
  } catch (e) {
    return { success: false, message: "No se pudo acceder a la carpeta destino: " + e.message };
  }

  // 2. Crear el Google Doc
  let doc;
  try {
    doc = DocumentApp.create("[Plantilla] " + datos.nombre.trim());
  } catch (e) {
    return { success: false, message: "Error al crear el Google Doc: " + e.message };
  }

  const idDoc = doc.getId();

  // 3. Poblar el documento con los marcadores
  try {
    const body = doc.getBody();

    // Título
    body.clear();
    var titulo = body.appendParagraph(datos.nombre.trim());
    titulo.setHeading(DocumentApp.ParagraphHeading.HEADING1);
    titulo.setAlignment(DocumentApp.HorizontalAlignment.CENTER);

    body.appendParagraph(""); // Línea en blanco

    // Instrucción para el usuario
    var instruccion = body.appendParagraph(
      "📝 Este documento fue generado por Hefesto. " +
      "Edite el formato visual (fuentes, tablas, márgenes) y mueva los marcadores {{CAMPO}} donde corresponda."
    );
    instruccion.editAsText().setFontSize(10).setItalic(true).setForegroundColor("#888888");

    body.appendParagraph(""); // Línea en blanco
    body.appendParagraph("─".repeat(50)).setAlignment(DocumentApp.HorizontalAlignment.CENTER);
    body.appendParagraph(""); // Línea en blanco

    // Insertar cada campo como marcador
    datos.campos.forEach(function(campo) {
      // Normalizar tag
      var tag = campo.tag.trim().toUpperCase().replace(/\s+/g, "_");
      if (!tag.startsWith("{{")) tag = "{{" + tag;
      if (!tag.endsWith("}}")) tag = tag + "}}";

      var linea = body.appendParagraph(campo.nombre + ": " + tag);
      linea.editAsText().setFontSize(12);

      // Destacar el tag visualmente
      var texto = linea.getText();
      var inicio = texto.indexOf(tag);
      if (inicio >= 0) {
        linea.editAsText().setBold(inicio, inicio + tag.length - 1, true);
        linea.editAsText().setForegroundColor(inicio, inicio + tag.length - 1, "#2563eb");
      }

      body.appendParagraph(""); // Espacio entre campos
    });

    body.appendParagraph("─".repeat(50)).setAlignment(DocumentApp.HorizontalAlignment.CENTER);

    doc.saveAndClose();
  } catch (e) {
    // Si falla la edición, eliminar el Doc creado
    try { DriveApp.getFileById(idDoc).setTrashed(true); } catch (x) {}
    return { success: false, message: "Error al crear el contenido del documento: " + e.message };
  }

  // 4. Mover a la carpeta destino (si se especificó)
  if (idCarpeta) {
    try {
      var archivo = DriveApp.getFileById(idDoc);
      carpetaDoc.addFile(archivo);
      DriveApp.getRootFolder().removeFile(archivo);
    } catch (e) {
      // No fatal: el doc queda en la raíz
    }
  }

  // 5. Construir array de campos normalizado
  const camposNormalizados = datos.campos.map(function(campo) {
    var tag = campo.tag.trim().toUpperCase().replace(/\s+/g, "_");
    if (!tag.startsWith("{{")) tag = "{{" + tag;
    if (!tag.endsWith("}}")) tag = tag + "}}";

    return {
      tag: tag,
      nombre: campo.nombre.trim(),
      tipo: campo.tipo || "texto",
      requerido: campo.requerido !== false,
      origen: "doc",
      idBaseContenido: campo.idBaseContenido || null
    };
  });

  // 6. Registrar en la BD
  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const timestamp = new Date();
    const id = "TPL-" + timestamp.getTime();

    hoja.appendRow([
      id,
      datos.nombre.trim(),
      (datos.descripcion || "").trim(),
      idDoc,
      idCarpeta,
      JSON.stringify(camposNormalizados),
      timestamp,
      timestamp,
      "Activa"
    ]);

    return {
      idPlantilla: id,
      campos: camposNormalizados,
      cantidadTags: camposNormalizados.length,
      linkDoc: "https://docs.google.com/document/d/" + idDoc + "/edit"
    };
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
 * Re-escanea los tags de una plantilla (MERGE HÍBRIDO).
 * - Actualiza campos con origen "doc"
 * - Preserva campos con origen "manual"
 */
function reescanearPlantilla(idPlantilla) {
  const plantillas = obtenerPlantillas();
  const pl = plantillas.find(p => p.idPlantilla === idPlantilla);
  if (!pl) return { success: false, message: "Plantilla no encontrada." };

  // Leer campos actuales
  let camposActuales = [];
  try {
    camposActuales = JSON.parse(pl.camposJson);
  } catch (e) {
    camposActuales = [];
  }

  // Escanear Doc para obtener campos "doc" frescos
  let camposDoc;
  try {
    camposDoc = escanearTagsDocumento(pl.idGoogleDoc);
  } catch (e) {
    return { success: false, message: "Error al escanear: " + e.message };
  }

  // Preservar metadatos editados de campos doc existentes
  const mapaExistentes = {};
  camposActuales.forEach(c => {
    if (c.origen === "doc") {
      mapaExistentes[c.tag] = c;
    }
  });

  // Merge: campos doc frescos con metadatos preservados
  const camposDocMerged = camposDoc.map(nuevoDoc => {
    const existente = mapaExistentes[nuevoDoc.tag];
    if (existente) {
      // Preservar ediciones del usuario (nombre, tipo, requerido, base vinculada)
      return {
        tag: nuevoDoc.tag,
        nombre: existente.nombre || nuevoDoc.nombre,
        tipo: existente.tipo || nuevoDoc.tipo,
        requerido: existente.requerido !== undefined ? existente.requerido : nuevoDoc.requerido,
        origen: "doc",
        idBaseContenido: existente.idBaseContenido || null
      };
    }
    return nuevoDoc; // Campo doc nuevo
  });

  // Preservar todos los campos manuales
  const camposManuales = camposActuales.filter(c => c.origen === "manual");

  // Resultado final: doc merged + manuales
  const camposFinales = camposDocMerged.concat(camposManuales);

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idPlantilla) {
        hoja.getRange(i + 1, 6).setValue(JSON.stringify(camposFinales));
        hoja.getRange(i + 1, 8).setValue(new Date());
        break;
      }
    }
    return {
      campos: camposFinales,
      cantidadTags: camposFinales.length,
      camposDoc: camposDocMerged.length,
      camposManuales: camposManuales.length
    };
  });
}


// ─── ESCANEO AUTOMÁTICO DE TAGS ─────────────────────────────────

/**
 * Abre un Google Doc y extrae todos los tags {{CAMPO}} encontrados.
 * Retorna un array de objetos con metadata del campo.
 * @param {string} idDoc - ID del Google Doc plantilla
 * @returns {Array<{tag, nombre, tipo, requerido, origen, idBaseContenido}>}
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
      tag: tag,                                    // Tag completo: {{NOMBRE_FISCAL}}
      nombre: _humanizarNombreTag(tag),           // Nombre legible: "Nombre Fiscal"
      tipo: _inferirTipoCampo(tag),               // "texto" | "fecha" | "numero" | "textarea"
      requerido: true,                             // Por defecto todos requeridos
      origen: "doc",                               // Detectado desde el documento
      idBaseContenido: null                         // Sin base vinculada inicialmente
    });
  });

  return campos;
}

/**
 * Extrae tags con formato {{ALGO}} de un texto.
 */
function _extraerTags(texto, setDestino) {
  const regex = /\{\{([^}]+)\}\}/g;
  let match;
  while ((match = regex.exec(texto)) !== null) {
    setDestino.add(match[0]); // Tag completo: {{NOMBRE}}
  }
}

/**
 * Convierte {{NOMBRE_FISCAL}} → "Nombre Fiscal"
 */
function _humanizarNombreTag(tag) {
  return tag
    .replace(/\{\{|\}\}/g, "")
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


// ─── GESTIÓN DE CAMPOS (HÍBRIDA) ───────────────────────────────

/**
 * Agrega un campo manual a una plantilla.
 * @param {string} idPlantilla
 * @param {Object} campo - { tag, nombre, tipo, requerido, idBaseContenido }
 */
function agregarCampoManual(idPlantilla, campo) {
  if (!campo.tag || !campo.nombre) {
    return { success: false, message: "Tag y nombre del campo son obligatorios." };
  }

  // Normalizar tag al formato {{TAG}}
  let tagNormalizado = campo.tag.trim().toUpperCase().replace(/\s+/g, "_");
  if (!tagNormalizado.startsWith("{{")) tagNormalizado = "{{" + tagNormalizado;
  if (!tagNormalizado.endsWith("}}")) tagNormalizado = tagNormalizado + "}}";

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    let indiceFila = -1;
    let camposJson = "[]";

    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idPlantilla) {
        indiceFila = i + 1;
        camposJson = allData[i][5] || "[]";
        break;
      }
    }
    if (indiceFila === -1) throw new Error("Plantilla no encontrada.");

    let campos = [];
    try { campos = JSON.parse(camposJson); } catch (e) { campos = []; }

    // Verificar duplicado
    if (campos.some(c => c.tag === tagNormalizado)) {
      throw new Error("Ya existe un campo con el tag " + tagNormalizado);
    }

    campos.push({
      tag: tagNormalizado,
      nombre: campo.nombre.trim(),
      tipo: campo.tipo || "texto",
      requerido: campo.requerido !== false,
      origen: "manual",
      idBaseContenido: campo.idBaseContenido || null
    });

    hoja.getRange(indiceFila, 6).setValue(JSON.stringify(campos));
    hoja.getRange(indiceFila, 8).setValue(new Date());

    return { campos: campos, cantidadTotal: campos.length };
  });
}

/**
 * Edita propiedades de un campo existente.
 * @param {string} idPlantilla
 * @param {number} indiceCampo - Índice del campo en el array
 * @param {Object} cambios - { nombre, tipo, requerido, idBaseContenido }
 */
function editarCampo(idPlantilla, indiceCampo, cambios) {
  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    let indiceFila = -1;
    let camposJson = "[]";

    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idPlantilla) {
        indiceFila = i + 1;
        camposJson = allData[i][5] || "[]";
        break;
      }
    }
    if (indiceFila === -1) throw new Error("Plantilla no encontrada.");

    let campos = [];
    try { campos = JSON.parse(camposJson); } catch (e) { campos = []; }

    if (indiceCampo < 0 || indiceCampo >= campos.length) {
      throw new Error("Índice de campo fuera de rango.");
    }

    const campo = campos[indiceCampo];

    if (cambios.nombre !== undefined) campo.nombre = cambios.nombre.trim();
    if (cambios.tipo !== undefined) campo.tipo = cambios.tipo;
    if (cambios.requerido !== undefined) campo.requerido = cambios.requerido;
    if (cambios.idBaseContenido !== undefined) {
      campo.idBaseContenido = cambios.idBaseContenido || null;
      // Si se vincula una base, cambiar tipo a "seleccion"
      if (campo.idBaseContenido) {
        campo.tipo = "seleccion";
      }
    }

    campos[indiceCampo] = campo;
    hoja.getRange(indiceFila, 6).setValue(JSON.stringify(campos));
    hoja.getRange(indiceFila, 8).setValue(new Date());

    return { campos: campos };
  });
}

/**
 * Elimina un campo manual de una plantilla.
 * Solo permite eliminar campos con origen "manual".
 */
function eliminarCampoManual(idPlantilla, indiceCampo) {
  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.PLANTILLAS);
    const allData = hoja.getDataRange().getValues();
    let indiceFila = -1;
    let camposJson = "[]";

    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idPlantilla) {
        indiceFila = i + 1;
        camposJson = allData[i][5] || "[]";
        break;
      }
    }
    if (indiceFila === -1) throw new Error("Plantilla no encontrada.");

    let campos = [];
    try { campos = JSON.parse(camposJson); } catch (e) { campos = []; }

    if (indiceCampo < 0 || indiceCampo >= campos.length) {
      throw new Error("Índice de campo fuera de rango.");
    }

    if (campos[indiceCampo].origen !== "manual") {
      throw new Error("Solo se pueden eliminar campos manuales. Los campos detectados del documento se gestionan re-escaneando.");
    }

    campos.splice(indiceCampo, 1);
    hoja.getRange(indiceFila, 6).setValue(JSON.stringify(campos));
    hoja.getRange(indiceFila, 8).setValue(new Date());

    return { campos: campos, cantidadTotal: campos.length };
  });
}


// ─── BASES DE CONTENIDO (GLOBALES) ─────────────────────────────

/**
 * Retorna todas las bases de contenido.
 */
function obtenerBasesContenido() {
  let data;
  try {
    data = leerTablaMotor(MOTOR_HOJAS.BASES_CONTENIDO);
  } catch (e) {
    // Si la hoja no existe aún, retornar vacío
    return [];
  }
  return data
    .filter(row => row[0])
    .map(row => ({
      idBase:         row[0],
      nombre:         row[1] || "",
      descripcion:    row[2] || "",
      itemsJson:      row[3] || "[]",
      fechaCreacion:  _fmtFecha(row[4]),
      ultimaMod:      _fmtFecha(row[5])
    }));
}

/**
 * Crea una nueva Base de Contenido.
 * @param {Object} datos - { nombre, descripcion, items[] }
 */
function crearBaseContenido(datos) {
  if (!datos.nombre) {
    return { success: false, message: "El nombre de la base es obligatorio." };
  }

  const items = datos.items || [];

  return transaccionSeguraMotor((db) => {
    let hoja = db.getSheetByName(MOTOR_HOJAS.BASES_CONTENIDO);

    // Si la hoja no existe, crearla con encabezados
    if (!hoja) {
      hoja = db.insertSheet(MOTOR_HOJAS.BASES_CONTENIDO);
      hoja.getRange(1, 1, 1, 6).setValues([[
        "ID_BASE", "NOMBRE", "DESCRIPCION", "ITEMS_JSON", "FECHA_CREACION", "ULTIMA_MODIFICACION"
      ]]);
      hoja.getRange(1, 1, 1, 6).setFontWeight("bold");
    }

    const timestamp = new Date();
    const id = "BASE-" + timestamp.getTime();

    hoja.appendRow([
      id,
      datos.nombre.trim(),
      (datos.descripcion || "").trim(),
      JSON.stringify(items),
      timestamp,
      timestamp
    ]);

    return { idBase: id, cantidadItems: items.length };
  });
}

/**
 * Actualiza una Base de Contenido existente.
 * @param {Object} datos - { idBase, nombre, descripcion, items[] }
 */
function actualizarBaseContenido(datos) {
  if (!datos.idBase) {
    return { success: false, message: "ID de la base es obligatorio." };
  }

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.BASES_CONTENIDO);
    if (!hoja) throw new Error("No existe la hoja de Bases de Contenido.");

    const allData = hoja.getDataRange().getValues();
    let indiceFila = -1;

    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === datos.idBase) {
        indiceFila = i + 1;
        break;
      }
    }
    if (indiceFila === -1) throw new Error("Base no encontrada: " + datos.idBase);

    if (datos.nombre) hoja.getRange(indiceFila, 2).setValue(datos.nombre.trim());
    if (datos.descripcion !== undefined) hoja.getRange(indiceFila, 3).setValue(datos.descripcion.trim());
    if (datos.items !== undefined) hoja.getRange(indiceFila, 4).setValue(JSON.stringify(datos.items));
    hoja.getRange(indiceFila, 6).setValue(new Date());

    return { ok: true, cantidadItems: datos.items ? datos.items.length : null };
  });
}

/**
 * Elimina una Base de Contenido.
 * Verifica que no esté vinculada a ningún campo.
 */
function eliminarBaseContenido(idBase) {
  // Verificar dependencias
  const plantillas = obtenerPlantillas();
  const dependencias = [];

  plantillas.forEach(pl => {
    let campos = [];
    try { campos = JSON.parse(pl.camposJson); } catch (e) {}
    campos.forEach(c => {
      if (c.idBaseContenido === idBase) {
        dependencias.push(pl.nombre + " → " + c.nombre);
      }
    });
  });

  if (dependencias.length > 0) {
    return {
      success: false,
      message: "No se puede eliminar. Esta base está vinculada a campos:\n" + dependencias.join("\n")
    };
  }

  return transaccionSeguraMotor((db) => {
    const hoja = db.getSheetByName(MOTOR_HOJAS.BASES_CONTENIDO);
    if (!hoja) throw new Error("No existe la hoja de Bases de Contenido.");

    const allData = hoja.getDataRange().getValues();
    for (let i = 1; i < allData.length; i++) {
      if (allData[i][0] === idBase) {
        hoja.deleteRow(i + 1);
        return { ok: true };
      }
    }
    throw new Error("Base no encontrada.");
  });
}

/**
 * Retorna los ítems de una Base de Contenido específica.
 * (Usado por el frontend para poblar dropdowns)
 */
function obtenerItemsBase(idBase) {
  const bases = obtenerBasesContenido();
  const base = bases.find(b => b.idBase === idBase);
  if (!base) return { success: false, message: "Base no encontrada." };

  let items = [];
  try { items = JSON.parse(base.itemsJson); } catch (e) { items = []; }
  return { success: true, items: items, nombre: base.nombre };
}

/**
 * Retorna los ítems de múltiples bases de contenido de una vez.
 * (Optimización: una sola llamada al backend para cargar todos los dropdowns)
 * @param {Array<string>} idsBase - Array de IDs de bases
 */
function obtenerItemsMultiplesBases(idsBase) {
  if (!idsBase || idsBase.length === 0) return {};

  const bases = obtenerBasesContenido();
  const resultado = {};

  idsBase.forEach(id => {
    const base = bases.find(b => b.idBase === id);
    if (base) {
      let items = [];
      try { items = JSON.parse(base.itemsJson); } catch (e) {}
      resultado[id] = { items: items, nombre: base.nombre };
    }
  });

  return resultado;
}


// ─── GENERACIÓN DE DOCUMENTOS ───────────────────────────────────

/**
 * Genera un documento a partir de una plantilla y datos del formulario.
 * @param {string} idPlantilla - ID de la plantilla registrada
 * @param {Object} datosFormulario - { "{{TAG}}": "valor", ... }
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