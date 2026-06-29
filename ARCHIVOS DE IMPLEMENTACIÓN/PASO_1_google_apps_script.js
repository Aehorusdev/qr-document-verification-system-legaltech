//  SISTEMA DE VERIFICACIÓN DE CONSTANCIAS – GENÉRICO CON QR
//
//  CAPAS DE SEGURIDAD ACTIVAS:
//  1. Hash SHA-256 + SALT — recalculado en servidor, no comparado del Sheet
//  2. Rate limiting       — máx 10 consultas/minuto por fingerprint
//  3. Auditoría completa  — fingerprint del dispositivo en cada acceso
//  4. Expiración 90 días  — constancias vencidas no exponen datos
//  5. Fingerprint         — UA, GPU, Canvas, CPU, RAM, Timezone
// ══════════════════════════════════════════════════════════════════

const SHEET_ID        = "TU_GOOGLE_SHEET_ID_AQUI";
const SHEET_NAME      = "Constancias";
const SHEET_AUDITORIA = "Auditoría";
const SEPARADOR       = "_";
const VIGENCIA_DIAS   = 90;
const RATE_LIMIT_MAX  = 10;
const RATE_LIMIT_MIN  = 1;

// ── SALT — debe ser IDÉNTICO al PASS_MAESTRA de la app de escritorio ────────
const SALT = "MI_SALT_SECRETO_PORTAFOLIO";
// ───────────────────────────────────────────────────────────────


// ══════ REGISTRO desde Python ══════════════════════════════════
function doPost(e) {
  try {
    const datos = JSON.parse(e.postData.contents);
    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const hoja  = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];

    if (hoja.getLastRow() === 0) {
      hoja.appendRow([
        "Código","Nombre","DUI/Doc","Trámite","Institución",
        "Ámbito","Resultado Sanción","Resultado Proceso",
        "Fecha Emisión","Hash"
      ]);
    }
    hoja.appendRow([
      datos.codigo, datos.nombre, datos.dui, datos.tramite,
      datos.institucion || "—", datos.proceso,
      datos.res_sancion, datos.res_proceso, datos.fecha, datos.hash
    ]);
    _asegurarHojaAuditoria(ss);
    return json({ ok: true, codigo: datos.codigo });
  } catch (err) {
    return json({ ok: false, error: err.message });
  }
}


// ══════ VERIFICACIÓN desde GitHub Pages ════════════════════════
function doGet(e) {

  if (e.parameter && e.parameter.debug === "1") {
    return json({ debug: true, queryString: e.queryString || "vacío",
                  param_v: e.parameter.v || "vacío" });
  }

  // Fingerprint del dispositivo
  const fp = {
    fingerprint: e.parameter.fp         || "?",
    ua:          e.parameter.ua         || "?",
    tz:          e.parameter.tz         || "?",
    idioma:      e.parameter.idioma     || "?",
    pantalla:    e.parameter.pantalla   || "?",
    gpu:         e.parameter.gpu        || "?",
    cpu:         e.parameter.cpu        || "?",
    ram:         e.parameter.ram        || "?",
    plataforma:  e.parameter.plataforma || "?",
    canvas:      e.parameter.canvas     || "?",
    conexion:    e.parameter.conexion   || "?",
    timestamp:   e.parameter.timestamp  || new Date().toISOString(),
  };

  // Rate limiting por fingerprint
  if (_excedeLimite(fp.fingerprint)) {
    return json({ encontrado: false });
  }

  // Leer ?v=CORRELATIVO_HASH
  let correlativoStr = "", hashRecibido = "";
  try {
    const v = String(e.parameter.v || "").trim().toUpperCase();
    if (v && v.includes(SEPARADOR)) {
      hashRecibido   = v.slice(-16);
      correlativoStr = v.slice(0, v.length - 17);
    }
    if ((!correlativoStr || !hashRecibido) && e.queryString) {
      const m = e.queryString.match(/(?:^|&)v=([^&]+)/);
      if (m) {
        const val = decodeURIComponent(m[1]).trim().toUpperCase();
        if (val.includes(SEPARADOR)) {
          hashRecibido   = val.slice(-16);
          correlativoStr = val.slice(0, val.length - 17);
        }
      }
    }
  } catch(ex) {}

  if (!correlativoStr || !hashRecibido) {
    return json({ encontrado: false });
  }

  // Construir código completo para buscar en Sheet
  // El QR envía solo el número correlativo, ej: "250"
  // El Sheet tiene "CONST-QR-250-2026"
  const codigoBuscado = "CONST-QR-" + correlativoStr + "-2026";

  try {
    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const hoja  = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const datos = hoja.getDataRange().getValues();

    for (let i = 1; i < datos.length; i++) {
      const codigoFila = String(datos[i][0]).trim().toUpperCase();

      if (codigoFila === codigoBuscado) {

        // ── CAPA 1: Recalcular hash con SALT y comparar ──────
        // Mismo algoritmo que Python:
        // SHA256(dui_sin_guion + correlativo + SALT)[:16].toUpperCase()
        const duiFila  = String(datos[i][2]).trim().replace(/-/g, "");
        const hashEsperado = _calcularHash(duiFila, correlativoStr, SALT);

        if (hashEsperado !== hashRecibido) {
          _registrarAuditoria(ss, codigoBuscado, fp, "HASH_INVALIDO");
          return json({ encontrado: false });
        }

        // ── CAPA 4: Vigencia 90 días ─────────────────────────
        const fechaEmision = _parsearFecha(datos[i][8]);
        if (fechaEmision) {
          const dias = (new Date() - fechaEmision) / (1000*60*60*24);
          if (dias > VIGENCIA_DIAS) {
            _registrarAuditoria(ss, codigoBuscado, fp, "VENCIDA");
            return json({ encontrado: false, vencida: true,
                          diasVencida: Math.floor(dias - VIGENCIA_DIAS) });
          }
        }

        // Acceso legítimo
        _registrarAuditoria(ss, codigoBuscado, fp, "OK");

        return json({
          encontrado: true,
          fila: {
            codigo:      String(datos[i][0]),
            nombre:      String(datos[i][1]),
            dui:         String(datos[i][2]),
            tramite:     String(datos[i][3]),
            institucion: String(datos[i][4]),
            proceso:     String(datos[i][5]),
            res_sancion: String(datos[i][6]),
            res_proceso: String(datos[i][7]),
            fecha:       _formatearFecha(datos[i][8]),
          }
        });
      }
    }

    _registrarAuditoria(ss, codigoBuscado, fp, "NO_ENCONTRADO");
    return json({ encontrado: false });

  } catch (err) {
    return json({ encontrado: false });
  }
}


// ══════ FUNCIONES DE SEGURIDAD ═════════════════════════════════

// Recalcula el hash igual que Python:
// hashlib.sha256((dui_sin_guion + correlativo + SALT).encode()).hexdigest().upper()[:16]
function _calcularHash(dui, correlativo, salt) {
  const payload = dui + correlativo + salt;
  const bytes   = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    payload,
    Utilities.Charset.UTF_8
  );
  // Convertir array de bytes con signo a hex uppercase
  const hex = bytes.map(b => {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("").toUpperCase();
  return hex.slice(0, 16);
}

function _excedeLimite(identificador) {
  try {
    const props   = PropertiesService.getScriptProperties();
    const ahora   = Date.now();
    const ventana = RATE_LIMIT_MIN * 60 * 1000;
    const clave   = "rl_" + identificador.replace(/[^A-Z0-9a-z]/g,"").slice(0,20);
    const raw     = props.getProperty(clave);
    let intentos  = raw ? JSON.parse(raw).filter(t => ahora - t < ventana) : [];
    if (intentos.length >= RATE_LIMIT_MAX) return true;
    intentos.push(ahora);
    props.setProperty(clave, JSON.stringify(intentos));
    return false;
  } catch(e) { return false; }
}

function _registrarAuditoria(ss, codigo, fp, resultado) {
  try {
    _asegurarHojaAuditoria(ss);
    const hoja  = ss.getSheetByName(SHEET_AUDITORIA);
    const ahora = new Date();
    hoja.appendRow([
      ahora,
      Utilities.formatDate(ahora, "America/El_Salvador", "dd/MM/yyyy HH:mm:ss"),
      codigo, resultado,
      fp.fingerprint, fp.ua, fp.gpu, fp.pantalla, fp.plataforma,
      fp.tz, fp.idioma, fp.cpu, fp.ram, fp.canvas, fp.conexion, fp.timestamp,
    ]);
  } catch(e) { /* silencioso */ }
}

function _asegurarHojaAuditoria(ss) {
  if (!ss.getSheetByName(SHEET_AUDITORIA)) {
    const h = ss.insertSheet(SHEET_AUDITORIA);
    h.appendRow([
      "Timestamp Servidor","Fecha/Hora SV","Código","Resultado",
      "Device Fingerprint","User Agent","GPU","Pantalla",
      "Plataforma","Timezone","Idioma","CPU Cores","RAM GB",
      "Canvas FP","Conexión","Timestamp Cliente"
    ]);
    h.setFrozenRows(1);
    h.getRange("A:B").setNumberFormat("dd/MM/yyyy HH:mm:ss");
    h.getRange("1:1").setBackground("#1a3a5c").setFontColor("white").setFontWeight("bold");
    h.setColumnWidth(6, 300);
  }
}

function _parsearFecha(raw) {
  try {
    if (raw instanceof Date) return raw;
    const p = String(raw).split("/");
    if (p.length === 3) return new Date(parseInt(p[2]), parseInt(p[1])-1, parseInt(p[0]));
    const d = new Date(raw);
    return isNaN(d.getTime()) ? null : d;
  } catch(e) { return null; }
}

function _formatearFecha(raw) {
  try {
    const d = _parsearFecha(raw);
    if (!d) return String(raw);
    const m = ["enero","febrero","marzo","abril","mayo","junio",
               "julio","agosto","septiembre","octubre","noviembre","diciembre"];
    return `${d.getDate()} de ${m[d.getMonth()]} de ${d.getFullYear()}`;
  } catch(e) { return String(raw); }
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
