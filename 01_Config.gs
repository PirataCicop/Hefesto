/**
 * ═══════════════════════════════════════════════════════════════
 * MOTOR DE PLANTILLAS — Proyecto Hefesto
 * Municipalidad de Coquimbo · Dirección Jurídica
 * ═══════════════════════════════════════════════════════════════
 * Archivo: 01_Config.gs
 * Propósito: Configuración central, acceso a BD, utilidades
 * ═══════════════════════════════════════════════════════════════
 *
 * INSTRUCCIONES DE INSTALACIÓN:
 * 1. Crear un NUEVO proyecto en Google Apps Script (script.google.com)
 *    — NO agregar esto al proyecto Perseo existente
 * 2. Crear una Google Spreadsheet nueva que servirá como BD del motor
 * 3. En esa Spreadsheet, crear una hoja llamada "PLANTILLAS" con estos
 *    encabezados en la fila 1:
 *      A: ID_PLANTILLA
 *      B: NOMBRE
 *      C: DESCRIPCION
 *      D: ID_GOOGLE_DOC
 *      E: CARPETA_DESTINO_DEFAULT
 *      F: CAMPOS_JSON
 *      G: FECHA_CREACION
 *      H: ULTIMA_MODIFICACION
 *      I: ACTIVA
 * 4. Copiar el ID de esa Spreadsheet y pegarlo abajo en MOTOR_DB_ID
 * 5. Crear los archivos restantes (02_, 03_, Index, View_, Estilos_)
 * 6. Desplegar como Web App (Ejecutar como: Usuario que despliega,
 *    Acceso: Solo yo)
 */

// ─── CONFIGURACIÓN MAESTRA ──────────────────────────────────────
const MOTOR_CONFIG = {
  DB_ID: "1DUsLdHG7RNi71YbkisiWSqqhI8697v63xjgZZdTctCI",  // ← CAMBIAR ESTO
  ADMIN_EMAIL: "jrojasf@municoquimbo.cl"
};

const MOTOR_HOJAS = {
  PLANTILLAS: "PLANTILLAS",
  BASES_CONTENIDO: "BASES_CONTENIDO"
};

// ─── ACCESO A BASE DE DATOS ─────────────────────────────────────
function getMotorDB() {
  return SpreadsheetApp.openById(MOTOR_CONFIG.DB_ID);
}

function leerTablaMotor(nombreHoja) {
  const db = getMotorDB();
  const hoja = db.getSheetByName(nombreHoja);
  if (!hoja) throw new Error("Hoja no encontrada: " + nombreHoja);
  const ultimaFila = hoja.getLastRow();
  const ultimaColumna = hoja.getLastColumn();
  if (ultimaFila < 2) return [];
  return hoja.getRange(2, 1, ultimaFila - 1, ultimaColumna).getValues();
}

function transaccionSeguraMotor(callback) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(8000)) {
      return { success: false, message: "Sistema ocupado. Intente nuevamente." };
    }
    const resultado = callback(getMotorDB());
    lock.releaseLock();
    return { success: true, data: resultado };
  } catch (e) {
    if (lock.hasLock()) lock.releaseLock();
    return { success: false, message: e.message };
  }
}

// ─── UTILIDADES ─────────────────────────────────────────────────
function obtenerUsuarioMotor() {
  return Session.getActiveUser().getEmail();
}