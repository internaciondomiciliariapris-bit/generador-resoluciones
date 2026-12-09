/* ============================================================
   afectacion.js  —  Subpestaña "Nota de afectación" (AUDÍFONOS)
   Generador de Resoluciones — PRIS

   Arma la nota de afectación presupuestaria a la Sra. Directora del PRIS
   (Fuente de financiamiento Nº 10 — Partida principal 200, Subpartida 297)
   tomando los datos YA CARGADOS en el sistema:
     · formulario actual de Audífonos (Armar resolución)
     · resoluciones "En proceso" (genres_borradores)
     · expedientes pendientes del Cuadro Comparativo (genres_pendientes)
     · Listado de resoluciones generadas (localStorage)
   Descarga en Word (plantilla /plantillas/afectacion-audifonos.docx, la nota
   original con logos y formato) y en PDF (Apps Script "htmlAPdf", el mismo
   motor que las resoluciones). NO guarda nada.
   En index.html basta:  <script src="/afectacion.js"></script>
   ============================================================ */
(function () {
  "use strict";
  var $ = function (id) { return document.getElementById(id); };
  var MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
  var NUM = ["cero", "un", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez"];
  var PLANTILLA = "/plantillas/afectacion-audifonos.docx";
  var JSZIP_URL = "https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js";
  var FUENTE = "10", SUBPARTIDA = "297";
  var fuentes = [];   // registros encontrados en el sistema para el selector

  function escH(s) {
    return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function soloNum(s) { return String(s == null ? "" : s).replace(/[^0-9]/g, ""); }
  function norm(s) { return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toUpperCase().replace(/[^A-Z0-9]/g, ""); }
  function logo(n) {
    try { return n === 1 ? LOGO1_DATA : LOGO2_DATA; } catch (e) {
      try { return n === 1 ? LOGO1 : LOGO2; } catch (e2) { return ""; }
    }
  }
  function hoyISO() {
    var d = new Date();
    return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
  }

  /* ---------- Formatos del texto de la nota ---------- */
  function titulo(s) {
    return String(s || "").toLowerCase().replace(/(^|[\s,.\-'(])([a-záéíóúüñ])/g, function (m, a, b) { return a + b.toUpperCase(); });
  }
  function pacienteNota(p) {
    var t = String(p || "").trim().replace(/\s+/g, " ").replace(/\s*,\s*/, ", ");
    return titulo(t);
  }
  function cantidadTexto(n) {
    var k = parseInt(n, 10); if (!(k > 0)) k = 1;
    return k + " (" + (k <= 10 ? NUM[k] : String(k)) + ")";
  }
  function descripcion(cant, oido) {
    var k = parseInt(cant, 10) || 1, plural = k > 1;
    var base = plural ? "Audífonos" : "Audífono";
    if (oido === "D") return base + " Oído Derecho";
    if (oido === "I") return base + " Oído Izquierdo";
    if (oido === "A") return base + (plural ? " (Oído Derecho y Oído Izquierdo)" : " Bilateral");
    return base;
  }
  function importeTxt(n) {
    return (n || 0).toLocaleString("es-AR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }
  function letras(n) {
    if (!(n > 0) || typeof numLetras !== "function") return "";
    var t = numLetras(n).toLowerCase();
    return t.charAt(0).toUpperCase() + t.slice(1);
  }
  function fechaPartes(iso) {
    var m = String(iso || "").match(/^(\d{4})-(\d{2})-(\d{2})$/);
    var d = m ? new Date(+m[1], +m[2] - 1, +m[3]) : new Date();
    return { dia: String(d.getDate()), mes: MESES[d.getMonth()], anio: String(d.getFullYear()) };
  }

  /* ---------- Datos del formulario ---------- */
  function datos() {
    var v = function (id) { return ($(id) && $(id).value || "").trim(); };
    var cant = parseInt(soloNum(v("af-cantidad")), 10) || 0;
    var unit = parseInt(soloNum(v("af-precioUnit")), 10) || 0;
    return {
      exp: v("af-nroExp"), pac: v("af-paciente"), cant: cant, unit: unit, total: cant * unit,
      oido: v("af-oido"), fecha: v("af-fecha") || hoyISO(), presup: soloNum(v("af-presupuesto")) || String(new Date().getFullYear())
    };
  }
  function faltantes(d) {
    var f = [];
    if (!d.pac) f.push("paciente");
    if (!(d.cant > 0)) f.push("cantidad");
    if (!(d.unit > 0)) f.push("precio unitario");
    if (!d.oido) f.push("oído");
    return f;
  }
  function calcular() {
    var d = datos();
    $("af-total").value = d.total > 0 ? "$ " + importeTxt(d.total) : "";
    $("af-letras").value = d.total > 0 ? letras(d.total) + " Pesos con 00/100" : "";
    if (d.cant > 1 && !$("af-oido").value) $("af-oido").value = "A";
  }

  /* ---------- Origen de los datos: lo ya cargado en el sistema ---------- */
  function juntarFuentes() {
    var out = [], vistos = {};
    function add(r, origen) {
      var exp = String(r.nroExp || "").trim(), pac = String(r.paciente || "").trim();
      if (!exp && !pac) return;
      var cant = parseInt(soloNum(r.cantidad), 10) || 0;
      var unit = parseInt(soloNum(r.precioUnit), 10) || 0;
      if (!unit && r.monto && cant) unit = Math.round((parseInt(soloNum(r.monto), 10) || 0) / cant);
      var clave = norm(exp) || ("P" + norm(pac));
      if (vistos[clave]) {   // ya está: completa lo que le falte
        var o = vistos[clave];
        if (!o.cant && cant) o.cant = cant;
        if (!o.unit && unit) o.unit = unit;
        if (!o.dni && r.dni) o.dni = r.dni;
        if (!o.pac && pac) o.pac = pac;
        return;
      }
      var reg = { exp: exp, pac: pac, cant: cant, unit: unit, dni: r.dni || "", origen: origen };
      vistos[clave] = reg; out.push(reg);
    }
    var v = function (id) { return ($(id) && $(id).value || "").trim(); };
    if (v("b-paciente") || v("b-nroExp")) {
      add({ nroExp: v("b-nroExp"), paciente: v("b-paciente"), cantidad: v("b-cantidad"), precioUnit: v("b-precioUnit"), dni: v("b-dni") }, "Formulario actual");
    }
    try { (window.BorradoresStore && window.BorradoresStore.listar ? window.BorradoresStore.listar("audio") : []).forEach(function (r) { add(r, "En proceso"); }); } catch (e) {}
    try { (window.PendientesStore && window.PendientesStore.listar ? window.PendientesStore.listar() : []).forEach(function (r) { add(r, "Cuadro comparativo"); }); } catch (e) {}
    try {
      (typeof listadoLeer === "function" ? listadoLeer() : []).filter(function (r) { return r.tipo === "audio"; })
        .slice().reverse().forEach(function (r) { add(r, "Listado"); });
    } catch (e) {}
    return out;
  }
  function etiqueta(r) {
    var partes = [r.exp || "s/expte", (r.pac || "").toUpperCase()];
    if (r.cant) partes.push(r.cant + " × $ " + (r.unit ? r.unit.toLocaleString("es-AR") : "?"));
    return partes.join(" — ") + "  [" + r.origen + "]";
  }
  function pintarSelector() {
    fuentes = juntarFuentes();
    var q = norm($("af-buscar").value);
    var sel = $("af-origen"), html = '<option value="">— Elegí el expediente (' + fuentes.length + ' en el sistema) —</option>', n = 0;
    fuentes.forEach(function (r, i) {
      if (q && norm(r.exp + r.pac).indexOf(q) < 0) return;
      html += '<option value="' + i + '">' + escH(etiqueta(r)) + '</option>'; n++;
    });
    if (q && !n) html = '<option value="">Sin resultados para la búsqueda</option>';
    sel.innerHTML = html;
  }
  function usarFuente() {
    var r = fuentes[parseInt($("af-origen").value, 10)];
    if (!r) return;
    $("af-nroExp").value = r.exp; $("af-paciente").value = r.pac;
    $("af-cantidad").value = r.cant || ""; $("af-precioUnit").value = r.unit || "";
    $("af-oido").value = r.cant > 1 ? "A" : "";
    calcular();
    var falta = faltantes(datos()).filter(function (x) { return x !== "oído"; });
    var msg = $("af-msg");
    msg.className = falta.length ? "msg er" : "msg ok";
    msg.textContent = falta.length
      ? "Traído de «" + r.origen + "». Falta completar: " + falta.join(", ") + "."
      : "✅ Datos traídos de «" + r.origen + "»." + (r.cant > 1 ? "" : " Elegí el oído y generá la nota.");
    $("af-prev").innerHTML = ""; $("af-prev").style.display = "none";
  }

  /* ---------- Vista / PDF ---------- */
  function cuerpo(d) {
    var f = fechaPartes(d.fecha);
    return '' +
      '<p style="text-align:right;margin:0 0 34pt 0;">San Miguel de Tucumán, ' + f.dia + ' de ' + f.mes + ' de ' + f.anio + '.</p>' +
      '<p style="margin:0;">A la Sra. Directora</p>' +
      '<p style="margin:0;">Programa Integrado de Salud</p>' +
      '<p style="margin:0;">Dra. Noellia Bottone</p>' +
      '<p style="margin:0 0 14pt 0;font-weight:bold;text-decoration:underline;">Presente</p>' +
      '<p style="text-align:justify;text-indent:40mm;margin:0 0 8pt 0;line-height:1.6;">Me dirijo a usted a fin de informar la afectación presupuestaria, en virtud de la compra de ' +
        escH(cantidadTexto(d.cant)) + ' ' + escH(descripcion(d.cant, d.oido)) + ', para el paciente; <b>' + escH(pacienteNota(d.pac)) + '</b>; por el importe de <b>$ ' + importeTxt(d.total) + '</b> (' +
        escH(letras(d.total)) + ' Pesos con 00/100) a la Jurisdicción 67, Unidad de Organización 965- Recursos disponibles con los que cuenta el servicio-Finalidad/Función 314, Programa 19, Act. /Ob. 01 - Partida 200 – <b>Subpartida ' + SUBPARTIDA +
        '</b> – Fuente de financiamiento Nº ' + FUENTE + ' – Recursos Tesoro General de la Provincia, con cargo al <b>Presupuesto ' + escH(d.presup) + '</b>.-</p>' +
      '<p style="text-align:center;margin:0;">Sin otro motivo saludo atentamente.</p>';
  }
  var FIRMA = '' +
    '<div style="margin-top:90pt;font-weight:bold;line-height:1.6;">' +
      '<p style="margin:0;">Firmado digitalmente:</p>' +
      '<p style="margin:0;">C.P.N Mariela Agustina Castillo</p>' +
      '<p style="margin:0;">Gerente Administrativo</p>' +
      '<p style="margin:0;">Dirección Gral. Prog. Integrado de Salud</p>' +
      '<p style="margin:0;">SI.PRO.SA</p>' +
    '</div>';
  var PIE = '<div style="border-top:2pt solid #5b9bd5;margin-top:6pt;padding-top:8pt;font-size:11pt;line-height:1.2;">“2026 Año de la Memoria por: Golpe de Estado Cívico Militar de 1976, Cierre Masivo de los Ingenios en 1966 y Cierre de los Talleres Ferroviarios de Tafí Viejo en 1980”</div>';
  function encabezado() {
    return '<table style="border:none;border-collapse:collapse;width:100%;margin-bottom:10pt;"><tr>' +
      '<td style="border:none;padding:0;width:50%;vertical-align:middle;"><img src="' + logo(1) + '" style="height:34pt;"></td>' +
      '<td style="border:none;padding:0;text-align:right;vertical-align:middle;"><img src="' + logo(2) + '" style="height:44pt;"></td>' +
      '</tr></table>';
  }
  function validar() {
    var d = datos(), f = faltantes(d), msg = $("af-msg");
    if (f.length) { msg.className = "msg er"; msg.textContent = "Completá: " + f.join(", ") + "."; return null; }
    return d;
  }
  function verNota() {
    var d = validar(); if (!d) return;
    $("af-msg").className = "msg"; $("af-msg").textContent = "";
    $("af-prev").style.display = "block";
    $("af-prev").innerHTML = encabezado() + cuerpo(d) + FIRMA + PIE;
    $("af-prev").scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function nombreArchivo(d) {
    var exp = String(d.exp || "").split("/").slice(0, 2).filter(Boolean).join("-") || "SIN-EXPTE";
    var pac = String(d.pac || "PACIENTE").toUpperCase().replace(/,/g, " ").trim().replace(/\s+/g, "_").replace(/[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ0-9_\-]/g, "");
    return "AFECTACION_" + exp + "_" + pac + "_AUDIFONOS_X" + d.cant + d.unit;
  }
  function bajar(blob, nombre) {
    var url = URL.createObjectURL(blob), a = document.createElement("a");
    a.href = url; a.download = nombre; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function boton(id, texto) { var b = $(id); b.disabled = !!texto; if (texto) b.textContent = texto; return b; }

  async function descargarPDF() {
    var d = validar(); if (!d) return;
    var btn = $("af-pdf"), msg = $("af-msg"), nombre = nombreArchivo(d);
    boton("af-pdf", "Generando PDF...");
    try {
      var css = "@page{size:A4;margin:15mm 22mm 18mm 25mm;} body{font-family:'Times New Roman',Times,serif;font-size:12pt;color:#000;line-height:1.5;margin:0;} p{margin:0;}";
      var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' + css + '</style></head><body>' + encabezado() + cuerpo(d) + FIRMA + PIE + '</body></html>';
      var pedir = async function () {
        var resp = await fetch(APPS_SCRIPT_URL, { method: "POST", body: JSON.stringify({ clave: APPS_CLAVE, accion: "htmlAPdf", titulo: nombre, html: html }) });
        var j = typeof leerJson === "function" ? await leerJson(resp, "Apps Script (PDF)") : await resp.json();
        if (!j || !j.ok || !j.pdfBase64) throw new Error((j && j.error) || "respuesta vacía de Apps Script");
        return j;
      };
      var data = typeof conReintento === "function"
        ? await conReintento(pedir, 4, function (n, t) { btn.textContent = "Reintentando PDF (" + n + "/" + t + ")..."; })
        : await pedir();
      var bytes = atob(data.pdfBase64), arr = new Uint8Array(bytes.length);
      for (var i = 0; i < bytes.length; i++) arr[i] = bytes.charCodeAt(i);
      bajar(new Blob([arr], { type: "application/pdf" }), nombre + ".pdf");
      msg.className = "msg ok"; msg.textContent = "✅ PDF descargado: " + nombre + ".pdf";
    } catch (ex) {
      msg.className = "msg er"; msg.textContent = "Error PDF: " + (typeof mensajeFalla === "function" ? mensajeFalla(ex) : (ex && ex.message || ex));
    }
    btn.disabled = false; btn.textContent = "🖨️ Descargar PDF";
  }

  function cargarJSZip() {
    return new Promise(function (res, rej) {
      if (window.JSZip) return res();
      var s = document.createElement("script");
      s.src = JSZIP_URL; s.onload = function () { res(); }; s.onerror = function () { rej(new Error("no se pudo cargar JSZip")); };
      document.head.appendChild(s);
    });
  }
  function xmlEsc(s) { return String(s == null ? "" : s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"); }

  async function descargarWord() {
    var d = validar(); if (!d) return;
    var btn = $("af-word"), msg = $("af-msg"), nombre = nombreArchivo(d);
    boton("af-word", "Generando Word...");
    try {
      await cargarJSZip();
      var resp = await fetch(PLANTILLA, { cache: "no-cache" });
      if (!resp.ok) throw new Error("no se encontró la plantilla (" + resp.status + ")");
      var zip = await window.JSZip.loadAsync(await resp.arrayBuffer());
      var xml = await zip.file("word/document.xml").async("string");
      var f = fechaPartes(d.fecha);
      var valores = {
        DIA: f.dia, MES: f.mes, ANIO: f.anio,
        CANTIDAD: cantidadTexto(d.cant), DESCRIPCION: descripcion(d.cant, d.oido),
        PACIENTE: pacienteNota(d.pac), IMPORTE: importeTxt(d.total), LETRAS: letras(d.total),
        PRESUPUESTO: d.presup
      };
      Object.keys(valores).forEach(function (k) { xml = xml.split("{" + k + "}").join(xmlEsc(valores[k])); });
      if (/\{[A-Z]+\}/.test(xml)) throw new Error("la plantilla quedó con datos sin completar");
      zip.file("word/document.xml", xml);
      var blob = await zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
      bajar(blob, nombre + ".docx");
      msg.className = "msg ok"; msg.textContent = "✅ Word descargado: " + nombre + ".docx";
    } catch (ex) {
      msg.className = "msg er"; msg.textContent = "Error Word: " + (ex && ex.message || ex);
    }
    btn.disabled = false; btn.textContent = "📄 Descargar Word";
  }

  function limpiar() {
    ["af-nroExp", "af-paciente", "af-cantidad", "af-precioUnit", "af-oido", "af-buscar"].forEach(function (id) { $(id).value = ""; });
    $("af-fecha").value = hoyISO(); $("af-presupuesto").value = String(new Date().getFullYear());
    calcular(); pintarSelector();
    $("af-prev").innerHTML = ""; $("af-prev").style.display = "none";
    $("af-msg").className = "msg"; $("af-msg").textContent = "";
  }

  /* ---------- Armado de la subpestaña ---------- */
  var CSS = [
    ".af-prev{border:1.5px solid #cbd5e1;border-radius:10px;background:#fff;padding:26px 30px;margin-top:16px;font-family:'Times New Roman',Times,serif;font-size:12pt;color:#000;line-height:1.5}",
    ".af-btns{display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;margin-top:12px}",
    ".af-fijo{background:#eff6ff;border:1px solid #bfdbfe;border-radius:8px;padding:8px 12px;font-size:13px;color:#1e3a8a;margin:6px 0 10px}",
    ".af-origen{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:10px 12px;margin-bottom:12px}",
    "@media(max-width:640px){.af-btns{grid-template-columns:1fr}}"
  ].join("\n");

  var PANEL_HTML =
    '<div class="stitle">Nota de afectación presupuestaria — Audífonos</div>' +
    '<div class="af-origen">' +
      '<div class="field" style="margin-bottom:6px"><label>Traer datos ya cargados en el sistema</label>' +
        '<input type="text" id="af-buscar" placeholder="Buscar por apellido o Nº de expediente"></div>' +
      '<select id="af-origen" style="width:100%;padding:9px;border-radius:8px;border:1.5px solid #cbd5e1;font-size:14px"></select>' +
      '<div class="hint">Busca en: formulario actual de Audífonos, «En proceso», Cuadro Comparativo pendiente y Listado.</div>' +
    '</div>' +
    '<div class="row">' +
      '<div class="field"><label>Fecha de la nota <span>*</span></label><input type="date" id="af-fecha"></div>' +
      '<div class="field"><label>Nº Expediente</label><input type="text" id="af-nroExp" placeholder="1798/412/S/2026" maxlength="22">' +
        '<div class="hint">Solo para el nombre del archivo</div></div>' +
    '</div>' +
    '<div class="field"><label>Paciente — Apellido, Nombre <span>*</span></label><input type="text" id="af-paciente" placeholder="GARCIA, SILVANA LORENA">' +
      '<div class="hint">En la nota sale como «Garcia, Silvana Lorena»</div></div>' +
    '<div class="row">' +
      '<div class="field"><label>Cantidad <span>*</span></label><input type="text" id="af-cantidad" placeholder="1" inputmode="numeric"></div>' +
      '<div class="field"><label>Oído <span>*</span></label><select id="af-oido" style="width:100%;padding:9px;border-radius:8px;border:1.5px solid #cbd5e1;font-size:14px">' +
        '<option value="">— Elegir —</option><option value="D">Oído derecho</option><option value="I">Oído izquierdo</option>' +
        '<option value="A">Ambos oídos</option><option value="N">Sin especificar</option></select></div>' +
    '</div>' +
    '<div class="row">' +
      '<div class="field"><label>Precio unitario <span>*</span></label><input type="text" id="af-precioUnit" placeholder="690000" inputmode="numeric">' +
        '<div class="hint">Sin puntos ni comas</div></div>' +
      '<div class="field"><label>Presupuesto (año)</label><input type="text" id="af-presupuesto" inputmode="numeric" maxlength="4"></div>' +
    '</div>' +
    '<div class="row">' +
      '<div class="field"><label>Importe total (automático)</label><input type="text" id="af-total" class="ro" readonly></div>' +
      '<div class="field"><label>Importe en letras (automático)</label><input type="text" id="af-letras" class="ro" readonly></div>' +
    '</div>' +
    '<div class="af-fijo">Imputación fija: Jurisdicción 67 · U.O. 965 · Fin/Fun 314 · Programa 19 · Act./Ob. 01 · Partida 200 · <b>Subpartida ' + SUBPARTIDA + '</b> · <b>Fuente de financiamiento Nº ' + FUENTE + '</b> (Recursos Tesoro General de la Provincia)</div>' +
    '<button class="btn-preview" id="af-ver">👁️ Ver nota de afectación</button>' +
    '<div class="af-btns">' +
      '<button class="btn-pdf" id="af-word">📄 Descargar Word</button>' +
      '<button class="btn-pdf" id="af-pdf">🖨️ Descargar PDF</button>' +
      '<button class="btn-back" style="margin-top:0" id="af-limpiar">🧹 Nueva nota</button>' +
    '</div>' +
    '<div class="msg" id="af-msg"></div>' +
    '<div class="af-prev" id="af-prev" style="display:none"></div>';

  function init() {
    var tabs = document.querySelector(".tabs"), cuerpo = document.querySelector(".body");
    if (!tabs || !cuerpo || $("panel-afect")) return;
    var st = document.createElement("style"); st.textContent = CSS; document.head.appendChild(st);

    // Pestaña principal, ubicada justo ANTES de "Pase HTC"
    var tab = document.createElement("div");
    tab.className = "tab"; tab.dataset.tab = "afect"; tab.textContent = "💰 Nota de afectación";
    tab.addEventListener("click", function () { window.cambiarTab("afect"); });
    var tabHtc = document.querySelector('.tabs .tab[data-tab="htc"]');
    var tabCuadro = document.querySelector('.tabs .tab[data-tab="comparativo"]');
    if (tabHtc) tabs.insertBefore(tab, tabHtc);
    else if (tabCuadro && tabCuadro.nextSibling) tabs.insertBefore(tab, tabCuadro.nextSibling);
    else tabs.appendChild(tab);

    var panel = document.createElement("div");
    panel.id = "panel-afect"; panel.className = "panel"; panel.innerHTML = PANEL_HTML;
    cuerpo.appendChild(panel);

    $("af-fecha").value = hoyISO();
    $("af-presupuesto").value = String(new Date().getFullYear());
    if (typeof window.expKeydown === "function") $("af-nroExp").addEventListener("keydown", function (ev) { window.expKeydown(this, ev); });
    $("af-paciente").addEventListener("change", function () { this.value = this.value.toUpperCase(); });
    ["af-cantidad", "af-precioUnit"].forEach(function (id) { $(id).addEventListener("input", calcular); });
    $("af-buscar").addEventListener("input", pintarSelector);
    $("af-origen").addEventListener("change", usarFuente);
    $("af-ver").addEventListener("click", verNota);
    $("af-word").addEventListener("click", descargarWord);
    $("af-pdf").addEventListener("click", descargarPDF);
    $("af-limpiar").addEventListener("click", limpiar);
    // Cualquier cambio de datos invalida la vista previa
    ["af-fecha", "af-paciente", "af-cantidad", "af-precioUnit", "af-oido", "af-presupuesto"].forEach(function (id) {
      $(id).addEventListener("change", function () { if ($("af-prev").style.display !== "none") verNota(); });
    });

    // Extiende cambiarTab (comparativo.js / pase-htc.js) para mostrar/ocultar este panel.
    var previo = window.cambiarTab;
    window.cambiarTab = function (destino) {
      if (typeof previo === "function") previo(destino);
      var solapas = document.querySelectorAll(".tabs .tab");
      for (var i = 0; i < solapas.length; i++) solapas[i].classList.toggle("active", solapas[i].dataset.tab === destino);
      ["anteojos", "audio", "listado", "comparativo", "htc"].forEach(function (n) {
        var p = $("panel-" + n); if (p) p.classList.toggle("active", n === destino);
      });
      panel.classList.toggle("active", destino === "afect");
      if (destino === "afect") pintarSelector();
    };
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init);
  else init();
})();
