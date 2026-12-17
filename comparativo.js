/* ============================================================
   comparativo.js  —  Pestaña "Cuadro Comparativo" (audífonos)
   Generador de Resoluciones — PRIS

   Archivo autocontenido. Se inyecta solo.
   En index.html basta con UNA línea:

       <script src="/comparativo.js"></script>

   No modifica nada de Anteojos ni de Audífonos.
   ============================================================ */
(function () {
  "use strict";

  var $ = function (id) { return document.getElementById(id); };

  var PROVEEDORES_SUGERIDOS = [
    "IAR Argentina",
    "GAES. S.A",
    "OPTICA GIORLENT (GRUPO VISTALLI S.R.L)"
  ];

  var MAX_PROV = 8;
  var MIN_PROV = 1;
  var contador = 0;   // ids únicos por fila

  /* ---------- 1. Estilos ---------- */
  var CSS = [
    ".cot-row{display:grid;grid-template-columns:1fr 130px 96px 34px;gap:8px;align-items:center;padding:10px 12px;border-bottom:1px solid #f0f4f8}",
    ".cot-row:last-child{border-bottom:none}",
    ".cot-row input[type=text]{padding:7px 10px;font-size:13px;width:100%;border:1.5px solid #d1d5db;border-radius:7px;color:#1a2b4a;outline:none}",
    ".cot-row input[type=text]:focus{border-color:#1a56a0;box-shadow:0 0 0 3px rgba(26,86,160,.1)}",
    ".cot-gan{display:flex;align-items:center;gap:5px;justify-content:center;cursor:pointer;font-size:11px;color:#16a34a;font-weight:600}",
    ".cot-gan input{width:15px;height:15px;accent-color:#16a34a;cursor:pointer}",
    ".cot-del{background:none;border:none;color:#cbd5e1;font-size:17px;cursor:pointer;padding:2px 4px;border-radius:5px;line-height:1}",
    ".cot-del:hover{color:#dc2626;background:#fef2f2}",
    ".cot-extra{grid-column:1 / -1;display:flex;flex-direction:column;gap:6px;margin-top:2px}",
    ".cot-pdf{display:flex;align-items:center;gap:8px;font-size:11px;color:#64748b;flex-wrap:wrap}",
    ".cot-pdf input[type=file]{font-size:11px}",
    ".cot-sug{display:flex;flex-wrap:wrap;gap:6px}",
    ".cot-sug button{font-size:11px;padding:3px 8px;border:1px solid #bae6fd;background:#f0f9ff;color:#0369a1;border-radius:5px;cursor:pointer}",
    ".cot-sug button:hover{background:#e0f2fe}",
    ".btn-add{width:100%;padding:9px;background:#f1f5f9;color:#1a56a0;border:1.5px dashed #94a3b8;border-radius:8px;font-size:13px;font-weight:600;cursor:pointer;margin-top:10px}",
    ".btn-add:hover{background:#e2e8f0}",
    ".btn-add:disabled{color:#94a3b8;cursor:default;border-style:solid}",
    ".btn-xlsx{width:100%;padding:13px;background:#166534;color:white;border:none;border-radius:8px;font-size:15px;font-weight:700;cursor:pointer;margin-top:12px}",
    ".btn-xlsx:hover{background:#14532d}",
    ".btn-xlsx:disabled{background:#94a3b8;cursor:default}",
    ".cot-total{font-size:11px;color:#0f5132;min-height:14px}",
    ".cot-total b{color:#166534}",
    ".cot-total .neg{color:#b45309;font-weight:600}",
    ".cot-sug .neg-btn{border-color:#fecaca;background:#fef2f2;color:#b91c1c}",
    ".cot-sug .neg-btn:hover{background:#fee2e2}",
    ".bdj-bar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:18px;padding:12px 14px;background:#eff6ff;border:1.5px solid #bfdbfe;border-radius:10px}",
    ".bdj-btn{background:#1a56a0;color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;font-weight:700;cursor:pointer}",
    ".bdj-btn:hover{background:#15467f}",
    ".bdj-hint{font-size:12px;color:#475569}",
    ".bdj-fondo{position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:9999;display:flex;align-items:flex-start;justify-content:center;padding:40px 16px;overflow:auto}",
    ".bdj-caja{background:#fff;border-radius:14px;width:100%;max-width:980px;box-shadow:0 20px 50px rgba(0,0,0,.3);overflow:hidden}",
    ".bdj-cab{display:flex;align-items:center;justify-content:space-between;gap:10px;padding:16px 20px;background:#1a56a0;color:#fff}",
    ".bdj-cab h3{margin:0;font-size:18px}",
    ".bdj-cab button{background:rgba(255,255,255,.18);color:#fff;border:none;border-radius:8px;padding:6px 12px;font-size:14px;cursor:pointer}",
    ".bdj-filtro{padding:12px 20px;border-bottom:1px solid #e2e8f0}",
    ".bdj-filtro input{width:100%;padding:9px 12px;border:1.5px solid #cbd5e1;border-radius:8px;font-size:14px;box-sizing:border-box}",
    ".bdj-lista{max-height:62vh;overflow:auto}",
    ".bdj-tabla{width:100%;border-collapse:collapse;font-size:13px}",
    ".bdj-tabla th{position:sticky;top:0;background:#f1f5f9;color:#334155;text-align:left;padding:8px 10px;font-size:12px;border-bottom:1px solid #e2e8f0}",
    ".bdj-tabla td{padding:8px 10px;border-bottom:1px solid #f1f5f9;vertical-align:middle}",
    ".bdj-tabla tr:hover td{background:#f8fafc}",
    ".bdj-tabla tr.bdj-vacio td{color:#94a3b8}",
    ".bdj-pac{font-weight:700;color:#1a2b4a}",
    ".bdj-prov{display:inline-block;background:#dcfce7;color:#166534;border-radius:5px;padding:2px 7px;margin:2px 4px 2px 0;font-size:11.5px;font-weight:600}",
    ".bdj-cargar{background:#166534;color:#fff;border:none;border-radius:7px;padding:7px 12px;font-size:12.5px;font-weight:700;cursor:pointer;white-space:nowrap}",
    ".bdj-cargar:hover{background:#14532d}",
    ".bdj-cargar:disabled{background:#cbd5e1;cursor:default}",
    ".bdj-hecho{background:#f1f5f9;color:#475569;border:1px solid #cbd5e1;border-radius:7px;padding:6px 10px;font-size:12px;font-weight:600;cursor:pointer;white-space:nowrap;margin-left:6px}",
    ".bdj-hecho:hover{background:#e2e8f0;color:#1e293b}",
    ".bdj-todos{background:rgba(255,255,255,.18);color:#fff;border:none;border-radius:8px;padding:6px 12px;font-size:14px;cursor:pointer}",
    ".bdj-estado{padding:30px 20px;text-align:center;color:#475569;font-size:14px}"
  ].join("\n");

  /* ---------- 2. Panel base ---------- */
  var PANEL_HTML = '' +
    '<div class="bdj-bar">' +
      '<button type="button" class="bdj-btn" id="c-bandeja-btn">📥 Presupuestos recibidos por mail</button>' +
      '<span class="bdj-hint">Trae los presupuestos del Gmail de audífonos y arma el cuadro solo</span>' +
    '</div>' +
    '<div class="stitle">Datos del expediente</div>' +
    '<div class="field"><label>Nº Expediente <span>*</span></label>' +
      '<input type="text" id="c-nroExp" placeholder="5658/410/J/2026" maxlength="20">' +
      '<div class="hint">Escribí el número — Tab agrega la barra /</div></div>' +
    '<div class="row">' +
      '<div class="field"><label>Paciente <span>*</span></label>' +
        '<input type="text" id="c-paciente" placeholder="JUAREZ CLARA ROSA">' +
        '<div class="hint">Apellido y nombre, en MAYÚSCULAS</div></div>' +
      '<div class="field"><label>Fecha de adjudicación <span>*</span></label>' +
        '<input type="text" id="c-fecha" placeholder="21/07/2026">' +
        '<div class="hint">dd/mm/aaaa</div></div>' +
    '</div>' +
    '<div class="field"><label>Cantidad de audífonos <span>*</span></label>' +
      '<input type="text" id="c-cantidad" placeholder="1"></div>' +
    '<hr>' +
    '<div class="stitle" id="c-titulo-cot">Cotizaciones</div>' +
    '<div class="empresas-grid">' +
      '<div class="col-headers">' +
        '<div class="col-check-h">Firma / Precio (sin puntos)</div>' +
        '<div class="col-radio-h">★ Ganadora</div>' +
      '</div>' +
      '<div id="c-filas"></div>' +
    '</div>' +
    '<button class="btn-add" id="c-add">＋ Agregar proveedor</button>' +
    '<hr>' +
    '<div class="stitle">Constancia de convocatoria</div>' +
    '<div class="row">' +
      '<div class="field"><label>Proveedores convocados <span>*</span></label>' +
        '<input type="text" id="c-convocados" value="4"></div>' +
      '<div class="field"><label>Firmas que presentaron</label>' +
        '<input type="text" id="c-firmas" placeholder="IAR ARGENTINA/GAES S.A/OPTICA VISTALLI">' +
        '<div class="hint">Se completa solo — podés editarlo</div></div>' +
    '</div>' +
    '<button class="btn-xlsx" id="c-btn">📊 Generar Cuadro (Excel + PDF)</button>' +
    '<div class="msg" id="c-msg"></div>';

  /* ---------- 3. Filas de cotización ---------- */
  function agregarFila(nombre, ganadora) {
    var cont = $("c-filas");
    if (cont.children.length >= MAX_PROV) return;

    contador++;
    var k = contador;

    var fila = document.createElement("div");
    fila.className = "cot-row";
    fila.innerHTML = '' +
      '<input type="text" class="c-prov" id="c-prov' + k + '" value="' + (nombre || "") + '" placeholder="Nombre de la firma">' +
      '<input type="text" class="c-precio" id="c-precio' + k + '" placeholder="Precio unitario $">' +
      '<label class="cot-gan"><input type="radio" name="c-gan" class="c-gan"' + (ganadora ? " checked" : "") + '> Ganadora</label>' +
      '<button type="button" class="cot-del" title="Quitar proveedor">✕</button>' +
      '<div class="cot-extra">' +
        '<div class="cot-total" id="c-total' + k + '"></div>' +
        '<div class="cot-pdf">📎 PDF opcional: ' +
          '<input type="file" accept="application/pdf" id="c-file' + k + '">' +
          '<span id="c-pdfinfo' + k + '"></span>' +
        '</div>' +
        '<div class="cot-sug" id="c-sug' + k + '"></div>' +
      '</div>';

    cont.appendChild(fila);

    fila.querySelector(".cot-del").addEventListener("click", function () {
      if (cont.children.length <= MIN_PROV) {
        avisar("Tienen que quedar al menos " + MIN_PROV + " proveedores.", true);
        return;
      }
      var eraGanadora = fila.querySelector(".c-gan").checked;
      cont.removeChild(fila);
      if (eraGanadora) {
        var primera = cont.querySelector(".c-gan");
        if (primera) primera.checked = true;
      }
      refrescar();
    });

    fila.querySelector(".c-prov").addEventListener("input", autoFirmas);
    fila.querySelector(".c-precio").addEventListener("input", function () { calcTotal(k); });
    conectarPdf(k);
    refrescar();
  }

  /* ---------- Total en vivo (unitario × cantidad) ---------- */
  function calcTotal(k) {
    var campo = $("c-precio" + k);
    var out = $("c-total" + k);
    if (!campo || !out) return;
    var raw = String(campo.value || "").trim();
    if (raw.toUpperCase() === "NEGATIVA") {
      out.innerHTML = '<span class="neg">NEGATIVA — no cotiza</span>';
      return;
    }
    var unit = soloNumeros(raw);
    if (!unit) { out.textContent = ""; return; }
    var cant = soloNumeros($("c-cantidad").value) || 1;
    var total = unit * cant;
    out.innerHTML = "Unitario $" + unit.toLocaleString("es-AR") +
      " × " + cant + " = <b>$" + total.toLocaleString("es-AR") + "</b>";
  }

  function recomputarTotales() {
    [].slice.call(document.querySelectorAll(".c-precio")).forEach(function (inp) {
      calcTotal(inp.id.replace("c-precio", ""));
    });
  }

  function refrescar() {
    var cont = $("c-filas");
    var n = cont.children.length;
    $("c-titulo-cot").textContent = "Cotizaciones — " + n + (n === 1 ? " firma" : " firmas");
    var add = $("c-add");
    add.disabled = (n >= MAX_PROV);
    add.textContent = (n >= MAX_PROV) ? "Máximo " + MAX_PROV + " proveedores" : "＋ Agregar proveedor";
    // los convocados nunca pueden ser menos que los que cotizaron
    var conv = parseInt($("c-convocados").value, 10) || 0;
    if (conv < n) $("c-convocados").value = n;
    autoFirmas();
  }

  function autoFirmas() {
    var campo = $("c-firmas");
    if (campo.getAttribute("data-tocado") === "1") return;
    var nombres = [].slice.call(document.querySelectorAll(".c-prov"))
      .map(function (i) { return i.value.trim(); })
      .filter(Boolean);
    campo.value = nombres.join("/").toUpperCase();
  }

  /* ---------- 4. Lectura opcional de PDF ---------- */
  var _pdfjsPromise = null;

  function cargarPdfJs() {
    if (window.pdfjsLib) return Promise.resolve(window.pdfjsLib);
    if (_pdfjsPromise) return _pdfjsPromise;
    _pdfjsPromise = new Promise(function (res, rej) {
      var s = document.createElement("script");
      s.src = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js";
      s.onload = function () {
        try {
          window.pdfjsLib.GlobalWorkerOptions.workerSrc =
            "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
        } catch (_) {}
        res(window.pdfjsLib);
      };
      s.onerror = function () { rej(new Error("no disponible")); };
      document.head.appendChild(s);
    });
    return _pdfjsPromise;
  }

  // Algunos PDF (ej. IAR) traen el importe partido: "$ 85 0 .000 ,00" → "$850.000,00"
  function unirImportes(texto) {
    return texto.replace(/\$\s*([0-9][0-9\s.,]*[0-9])/g, function (m, g) {
      var junto = g.replace(/\s+/g, "");
      var mm = junto.match(/^([0-9]{1,3}(?:\.[0-9]{3})+|[0-9]+)(,[0-9]{2})?/);
      if (!mm) return m;
      var resto = junto.slice(mm[0].length);
      return "$" + mm[0] + (resto ? " " + resto : "");
    });
  }

  function montosDelTexto(texto) {
    // Normalizamos y dejamos un espacio de guarda a los costados
    var t = " " + String(texto).replace(/\u00a0/g, " ") + " ";
    // Fuera CUIT/CUIL (30-71185942-6) para que nunca se lean como precio
    t = t.replace(/\b[0-9]{2}\s*-\s*[0-9]{8}\s*-\s*[0-9]\b/g, " ");
    t = unirImportes(t);
    // Números que vienen después de DNI / teléfono / Nº de comprobante tampoco son precios
    var noPrecio = /(c\.?\s*u\.?\s*i\.?\s*[tl]|d\.?\s*n\.?\s*i|tel|cel|whats|n\s*[°º]|nro|n[uú]mero|comprobante)[^$]{0,6}$/i;
    var re = /([0-9]{1,3}(?:[.\s][0-9]{3})+(?:,[0-9]{2})?|[0-9]{5,9}(?:,[0-9]{2})?)/g;
    // Palabras que indican que el número de al lado es un precio
    var kw = /(total|importe|precio|subtotal|valor|monto|unitario|unit\b|c\/u|p\/u|p\.?\s*unit)/i;

    var fuertes = {};   // números con contexto de plata ($, centavos o palabra clave)
    var debiles = {};   // el resto (solo se usan si no hay ninguno fuerte)
    var m;
    while ((m = re.exec(t)) !== null) {
      var crudo = m[1];
      var limpio = crudo.replace(/[.\s]/g, "").replace(/,[0-9]{2}$/, "");
      var n = parseInt(limpio, 10);
      if (isNaN(n) || n < 10000 || n > 99999999) continue;

      var ini = m.index;
      var antes = t.slice(Math.max(0, ini - 24), ini);   // 24 caracteres previos
      if (noPrecio.test(antes)) continue;
      var tieneSigno = /\$\s*$/.test(antes);              // ...$ justo antes
      var tieneCentavos = /,[0-9]{2}$/.test(crudo);       // termina en ,00 / ,50
      var cercaPalabra = kw.test(antes);                  // "total", "precio", etc. cerca

      if (tieneSigno || tieneCentavos || cercaPalabra) fuertes[n] = true;
      else debiles[n] = true;
    }

    var listaFuertes = Object.keys(fuertes).map(Number);
    var listaDebiles = Object.keys(debiles).map(Number);
    // Si hay montos con contexto de precio, mostramos SOLO esos; si no, caemos al resto
    var base = listaFuertes.length ? listaFuertes : listaDebiles;
    return base.sort(function (a, b) { return b - a; });
  }

  // Detecta presupuestos que en realidad son una negativa a cotizar
  function esNegativa(texto) {
    return /no\s+cotiz|lamentamos\s+no|negativ|declina|desestima|no\s+presupuest|no\s+particip/i.test(String(texto));
  }

  // De los montos detectados, decide cuál es el unitario y cuál el total.
  // Regla robusta: si existe un monto u tal que u × cantidad también aparece,
  // ese u es el unitario; si no, el menor es unitario y el mayor es total.
  function elegirMontos(montos, cant) {
    if (!montos.length) return { unit: null, total: null };
    if (montos.length === 1) return { unit: montos[0], total: montos[0] * (cant || 1) };
    if (cant > 1) {
      for (var i = 0; i < montos.length; i++) {
        if (montos.indexOf(montos[i] * cant) >= 0) {
          return { unit: montos[i], total: montos[i] * cant };
        }
      }
    }
    var mn = Math.min.apply(null, montos);
    var mx = Math.max.apply(null, montos);
    return { unit: mn, total: mx };
  }

  /* ---------- OCR de respaldo (solo si el PDF no tiene texto) ---------- */
  var _tessPromise = null;
  function cargarTesseract() {
    if (window.Tesseract) return Promise.resolve(window.Tesseract);
    if (_tessPromise) return _tessPromise;
    _tessPromise = new Promise(function (res, rej) {
      var s = document.createElement("script");
      s.src = "https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js";
      s.onload = function () { window.Tesseract ? res(window.Tesseract) : rej(new Error("tesseract")); };
      s.onerror = function () { rej(new Error("OCR no disponible")); };
      document.head.appendChild(s);
    });
    return _tessPromise;
  }

  // Texto nativo del PDF (rápido; vacío si el PDF es una imagen escaneada)
  function textoNativo(pdf) {
    var paginas = Math.min(pdf.numPages, 5);
    var cadena = Promise.resolve("");
    for (var p = 1; p <= paginas; p++) {
      (function (num) {
        cadena = cadena.then(function (acum) {
          return pdf.getPage(num).then(function (pg) {
            return pg.getTextContent();
          }).then(function (c) {
            return acum + " " + c.items.map(function (it) { return it.str; }).join(" ");
          });
        });
      })(p);
    }
    return cadena;
  }

  // OCR de las páginas (se rasteriza cada página y se la pasa por Tesseract)
  function ocrPdf(pdf) {
    return cargarTesseract().then(function (Tess) {
      var paginas = Math.min(pdf.numPages, 3);
      var cadena = Promise.resolve("");
      for (var p = 1; p <= paginas; p++) {
        (function (num) {
          cadena = cadena.then(function (acum) {
            return pdf.getPage(num).then(function (pg) {
              var vp = pg.getViewport({ scale: 2 });
              var canvas = document.createElement("canvas");
              canvas.width = vp.width;
              canvas.height = vp.height;
              var ctx = canvas.getContext("2d");
              return pg.render({ canvasContext: ctx, viewport: vp }).promise.then(function () {
                return Tess.recognize(canvas, "eng").then(function (r) {
                  return acum + " " + (r && r.data ? r.data.text : "");
                });
              });
            });
          });
        })(p);
      }
      return cadena;
    });
  }

  // Botón "Marcar NEGATIVA" (reutilizado por el lector Gemini y por el local)
  function crearBtnNegativa(k) {
    var btnNeg = document.createElement("button");
    btnNeg.type = "button";
    btnNeg.className = "neg-btn";
    btnNeg.textContent = "Marcar NEGATIVA";
    btnNeg.addEventListener("click", function () {
      var d = $("c-precio" + k);
      if (d) { d.value = "NEGATIVA"; calcTotal(k); }
    });
    return btnNeg;
  }

  // Procesa el texto (venga del PDF nativo o del OCR): carga unitario, detecta negativa
  function procesarTexto(k, file, info, sug, texto, viaOcr, motivo) {
    var negativa = esNegativa(texto);
    var montos = montosDelTexto(texto);
    var marca = (viaOcr ? " (OCR)" : " (lector local)") + (motivo ? " [Gemini: " + motivo + "]" : "");
    info.textContent = " 📎 " + file.name + marca;

    var btnNeg = crearBtnNegativa(k);

    if (!montos.length) {
      if (negativa) {
        var dn = $("c-precio" + k);
        if (dn) { dn.value = "NEGATIVA"; calcTotal(k); }
        info.textContent += " — negativa detectada ✔ (se cargó como NEGATIVA)";
      } else {
        info.textContent += " — no encontré montos, cargá el precio a mano";
      }
      sug.appendChild(btnNeg);
      return;
    }

    // Hay montos → elegimos unitario y total según la cantidad actual
    var cant = soloNumeros($("c-cantidad").value) || 1;
    var elec = elegirMontos(montos, cant);
    var destino0 = $("c-precio" + k);
    if (destino0 && !destino0.value) { destino0.value = elec.unit; calcTotal(k); }

    var etiqueta = document.createElement("span");
    etiqueta.style.cssText = "font-size:11px;color:#64748b";
    etiqueta.textContent = "Detecté unitario $" + elec.unit.toLocaleString("es-AR") +
      (montos.length > 1 ? (" · total $" + elec.total.toLocaleString("es-AR")) : "") +
      " — si el unitario es otro, clic:";
    sug.appendChild(etiqueta);

    montos.slice(0, 6).forEach(function (n) {
      var b = document.createElement("button");
      b.type = "button";
      b.textContent = "$ " + n.toLocaleString("es-AR");
      b.addEventListener("click", function () {
        var destino = $("c-precio" + k);
        if (destino) { destino.value = n; calcTotal(k); }
      });
      sug.appendChild(b);
    });
    sug.appendChild(btnNeg);
  }

  /* ---------- Lector principal: Gemini (backend /api/leer_presupuesto) ---------- */

  // Convierte un File a base64 sin el prefijo "data:...;base64,"
  function fileABase64(file) {
    return new Promise(function (resolve, reject) {
      var r = new FileReader();
      r.onload = function () { resolve(String(r.result).split(",")[1]); };
      r.onerror = function () { reject(new Error("no se pudo leer el archivo")); };
      r.readAsDataURL(file);
    });
  }

  function cantidadActual() {
    return soloNumeros($("c-cantidad").value) || 1;
  }

  // Llama al endpoint serverless que lee el PDF con Gemini
  function leerPresupuestoGemini(file, cant) {
    return fileABase64(file).then(function (b64) {
      return fetch("/api/leer_presupuesto", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          pdf_base64: b64,
          mime_type: file.type || "application/pdf",
          cantidad: cant
        })
      });
    }).then(function (r) {
      return r.json().catch(function () { return null; }).then(function (out) {
        if (!r.ok) {
          var det = out && (out.error || "");
          throw new Error("HTTP " + r.status + (det ? " — " + det : ""));
        }
        return out;
      });
    }).then(function (out) {
      if (!out || !out.ok) throw new Error((out && out.error) || "sin datos");
      return out.datos || {};
    });
  }

  // Aplica en la fila lo que devolvió Gemini (unitario/total/negativa)
  function aplicarGemini(k, file, info, sug, d) {
    info.textContent = " 📎 " + file.name + " (Gemini)";
    var btnNeg = crearBtnNegativa(k);

    if (d.negativa) {
      var dn = $("c-precio" + k);
      if (dn) { dn.value = "NEGATIVA"; calcTotal(k); }
      info.textContent += " — negativa detectada ✔ (se cargó como NEGATIVA)";
      sug.appendChild(btnNeg);
      return;
    }

    var unit = Number(d.unitario) || 0;
    var total = Number(d.total) || 0;

    if (!unit) {
      info.textContent += " — no encontré el precio, cargalo a mano";
      sug.appendChild(btnNeg);
      return;
    }

    var destino = $("c-precio" + k);
    if (destino && !destino.value) { destino.value = unit; calcTotal(k); }

    var etiqueta = document.createElement("span");
    etiqueta.style.cssText = "font-size:11px;color:#64748b";
    etiqueta.textContent = "Detecté unitario $" + unit.toLocaleString("es-AR") +
      (total ? (" · total $" + total.toLocaleString("es-AR")) : "") +
      " — si el unitario es otro, clic:";
    sug.appendChild(etiqueta);

    [unit, total].filter(Boolean).forEach(function (n) {
      var b = document.createElement("button");
      b.type = "button";
      b.textContent = "$ " + n.toLocaleString("es-AR");
      b.addEventListener("click", function () {
        var dd = $("c-precio" + k);
        if (dd) { dd.value = n; calcTotal(k); }
      });
      sug.appendChild(b);
    });
    sug.appendChild(btnNeg);
  }

  /* ---------- Respaldo local: pdf.js nativo + Tesseract (si Gemini no está) ---------- */
  function leerLocal(k, file, info, sug, motivo) {
    var pdfDoc = null;
    info.textContent = " 📎 " + file.name + " — leyendo…";
    cargarPdfJs().then(function (pdfjs) {
      return file.arrayBuffer().then(function (buf) {
        return pdfjs.getDocument({ data: buf }).promise;
      });
    }).then(function (pdf) {
      pdfDoc = pdf;
      return textoNativo(pdf);
    }).then(function (texto) {
      // Si el texto nativo ya trae montos o es una negativa, lo usamos (rápido)
      if (montosDelTexto(texto).length || esNegativa(texto)) {
        procesarTexto(k, file, info, sug, texto, false, motivo);
        return;
      }
      // PDF sin texto útil (escaneado/imagen) → OCR de respaldo
      info.textContent = " 📎 " + file.name + " — sin texto, leyendo con OCR (puede tardar unos segundos)…";
      return ocrPdf(pdfDoc).then(function (textoOcr) {
        procesarTexto(k, file, info, sug, textoOcr, true, motivo);
      });
    }).catch(function () {
      info.textContent = " 📎 " + file.name + " — no pude leerlo, cargá el precio a mano";
      sug.appendChild(crearBtnNegativa(k));
    });
  }

  function conectarPdf(k) {
    var input = $("c-file" + k);
    if (!input) return;
    input.addEventListener("change", function () {
      var info = $("c-pdfinfo" + k);
      var sug = $("c-sug" + k);
      sug.innerHTML = "";
      var file = input.files && input.files[0];
      if (!file) { info.textContent = ""; return; }
      info.textContent = " 📎 " + file.name + " — leyendo con Gemini…";

      // 1) Gemini primero (lee el PDF entendiendo unitario vs total)
      leerPresupuestoGemini(file, cantidadActual()).then(function (d) {
        if (d && (Number(d.unitario) || d.negativa)) {
          aplicarGemini(k, file, info, sug, d);
        } else {
          // Gemini respondió pero sin datos útiles → respaldo local
          leerLocal(k, file, info, sug, "sin datos");
        }
      }).catch(function (ex) {
        // Gemini no disponible (sin key, modelo inválido, cuota) → respaldo local, mostrando el motivo
        if (window.console) console.warn("Gemini leer_presupuesto:", ex);
        leerLocal(k, file, info, sug, String((ex && ex.message) || "no disponible").slice(0, 80));
      });
    });
  }

  /* ---------- 5. Generación ---------- */
  function soloNumeros(txt) {
    return parseInt(String(txt || "").replace(/[^0-9]/g, ""), 10) || 0;
  }

  function avisar(texto, esError) {
    var m = $("c-msg");
    m.className = "msg " + (esError ? "er" : "ok");
    m.textContent = texto;
  }

  function armarPayload() {
    var expte = $("c-nroExp").value.trim();
    var paciente = $("c-paciente").value.trim().toUpperCase();
    var fecha = $("c-fecha").value.trim();
    var cantidad = soloNumeros($("c-cantidad").value);

    var filas = [].slice.call($("c-filas").children);
    var cotizaciones = filas.map(function (f) {
      var raw = String(f.querySelector(".c-precio").value || "").trim();
      var neg = raw.toUpperCase() === "NEGATIVA";
      var unit = neg ? 0 : soloNumeros(raw);
      return {
        nombre: f.querySelector(".c-prov").value.trim(),
        negativa: neg,
        precio_unit: unit,
        precio: unit            // compatibilidad: el backend calcula total = unit × cantidad
      };
    });

    var idxGanadora = -1;
    filas.forEach(function (f, i) {
      if (f.querySelector(".c-gan").checked) idxGanadora = i;
    });

    if (!expte || !paciente || !fecha || !cantidad) {
      avisar("Completá expediente, paciente, fecha y cantidad.", true);
      return null;
    }
    if (cotizaciones.some(function (c) { return !c.nombre; })) {
      avisar("Completá el nombre de todas las firmas.", true);
      return null;
    }
    if (cotizaciones.some(function (c) { return !c.negativa && !c.precio_unit; })) {
      avisar("Cargá el precio unitario (o marcá NEGATIVA) en todas las firmas.", true);
      return null;
    }
    if (idxGanadora < 0) {
      avisar("Elegí la firma ganadora.", true);
      return null;
    }
    if (cotizaciones[idxGanadora].negativa) {
      avisar("La firma ganadora no puede ser una NEGATIVA. Elegí otra.", true);
      return null;
    }

    return {
      expte: expte,
      paciente: paciente,
      fecha_adj: fecha,
      cantidad: cantidad,
      cotizaciones: cotizaciones,
      idx_ganadora: idxGanadora,
      nro_convocados: soloNumeros($("c-convocados").value) || cotizaciones.length,
      firmas_presentaron: $("c-firmas").value.trim()
    };
  }

  function bajarUno(payload, formato, respaldo) {
    var cuerpo = JSON.parse(JSON.stringify(payload));
    cuerpo.formato = formato;
    return fetch("/api/comparativo", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(cuerpo)
    }).then(function (resp) {
      if (!resp.ok) {
        return resp.json().catch(function () {
          return { error: "Error " + resp.status };
        }).then(function (er) {
          throw new Error(er.error || ("Error " + resp.status));
        });
      }
      var nombre = "";
      var cd = resp.headers.get("Content-Disposition");
      if (cd) {
        var mm = cd.match(/filename="?([^"]+)"?/);
        if (mm) nombre = mm[1];
      }
      if (!nombre) nombre = respaldo;
      return resp.blob().then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a = document.createElement("a");
        a.href = url;
        a.download = nombre;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        setTimeout(function () { URL.revokeObjectURL(url); }, 1500);
        return nombre;
      });
    });
  }

  // Guarda el expediente como "pendiente de resolución" y salta a la pestaña Audífonos ya precargado.
  function guardarPendiente(payload) {
    if (!payload) return;
    var gan = payload.cotizaciones[payload.idx_ganadora] || {};
    var cotizantes = payload.cotizaciones
      .filter(function (c) { return c.nombre; })
      .map(function (c) { return c.nombre; });
    var reg = {
      nroExp: payload.expte,
      paciente: payload.paciente,
      cantidad: String(payload.cantidad || ""),
      precioUnit: String(gan.precio_unit || ""),
      ganadora: gan.nombre || "",
      cotizantes: cotizantes
    };
    if (window.PendientesStore) window.PendientesStore.guardar(reg);
    if (typeof window.prefillAudio === "function") window.prefillAudio(reg);
  }

  function generar() {
    var payload = armarPayload();
    if (!payload) return;

    var base = "CUADRO_COMPARATIVO_" + payload.paciente.replace(/[^A-Za-z0-9]+/g, "_");
    var btn = $("c-btn");
    btn.disabled = true;
    btn.textContent = "Generando Excel…";
    $("c-msg").className = "msg";
    $("c-msg").textContent = "";

    bajarUno(payload, "xlsx", base + ".xlsx").then(function () {
      btn.textContent = "Generando PDF…";
      // pausa corta: algunos navegadores ignoran dos descargas simultáneas
      return new Promise(function (r) { setTimeout(r, 800); });
    }).then(function () {
      return bajarUno(payload, "pdf", base + ".pdf");
    }).then(function () {
      guardarPendiente(payload);
      if (_cargadoDesdeMail && normPac(_cargadoDesdeMail.paciente) === normPac(payload.paciente)) {
        marcarTrabajados([_cargadoDesdeMail]);
        _cargadoDesdeMail = null;
      }
      avisar("✅ Listo: se descargaron el Excel y el PDF. El expediente quedó pendiente de resolución.", false);
    }).catch(function (ex) {
      avisar("Error: " + ex.message, true);
    }).then(function () {
      btn.disabled = false;
      btn.textContent = "📊 Generar Cuadro (Excel + PDF)";
    });
  }

  /* ---------- 5b. Bandeja de presupuestos recibidos por mail (Gmail audífonos) ---------- */
  // Script de Apps Script en la cuenta audifonosgerenciapris@gmail.com (solo lectura de Gmail).
  var BANDEJA_URL = "https://script.google.com/macros/s/AKfycbyALaTWSvvA7Lh-TnjufWDJFmsXd_ITDWZlzG09HWGR88lP_kIprwqoMAUHTXEwsmj8/exec";
  var BANDEJA_CLAVE = "AUD-7Qm4-PRIS-26";

  // Remitente → nombre de firma como figura en los cuadros
  function nombreFirma(p) {
    var e = String(p.email || "").toLowerCase();
    if (e.indexOf("iarargentina") >= 0) return "IAR Argentina";
    if (e.indexOf("vistalli") >= 0) return "OPTICA GIORLENT (GRUPO VISTALLI S.R.L)";
    if (e.indexOf("amplifon") >= 0 || e.indexOf("gaes") >= 0) return "GAES. S.A";
    return String(p.proveedor || p.email || "").replace(/\s*\|.*$/, "").trim().toUpperCase();
  }

  function normPac(t) {
    return String(t || "").toUpperCase()
      .normalize("NFD").replace(/[̀-ͯ]/g, "")
      .replace(/[^A-Z0-9 ]/g, " ").replace(/\s+/g, " ").trim();
  }

  function fechaCorta(iso) {
    if (!iso) return "";
    var d = new Date(iso);
    if (isNaN(d)) return "";
    return String(d.getDate()).padStart(2, "0") + "/" + String(d.getMonth() + 1).padStart(2, "0");
  }

  function esc(t) {
    return String(t == null ? "" : t).replace(/[&<>"]/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c];
    });
  }

  function llamarBandeja(params) {
    var q = "clave=" + encodeURIComponent(BANDEJA_CLAVE);
    Object.keys(params).forEach(function (k) {
      q += "&" + k + "=" + encodeURIComponent(params[k]);
    });
    return fetch(BANDEJA_URL + "?" + q).then(function (r) {
      if (!r.ok) throw new Error("HTTP " + r.status);
      return r.json();
    }).then(function (out) {
      if (!out || !out.ok) throw new Error((out && out.error) || "sin respuesta");
      return out;
    });
  }

  // Une los hilos del mismo paciente, descarta respuestas automáticas y repite firmas
  function agruparSolicitudes(lista) {
    var porPac = {};
    var orden = [];
    var hilosPorPac = {};
    (lista || []).forEach(function (s) {
      var cl = normPac(s.paciente);
      if (cl && s.hilo) (hilosPorPac[cl] = hilosPorPac[cl] || []).push(s.hilo);
    });
    (lista || []).forEach(function (s) {
      if (/^(automatic reply|respuesta autom|auto[- ]?reply|fuera de la oficina)/i.test(String(s.asunto || ""))) return;
      var clave = normPac(s.paciente);
      if (!clave) return;
      var g = porPac[clave];
      if (!g) {
        g = porPac[clave] = { paciente: String(s.paciente || "").trim().toUpperCase(), cantidad: null,
          expediente: "", enviado: s.enviado || "", presupuestos: [] };
        orden.push(clave);
      }
      if (s.cantidad && !g.cantidad) g.cantidad = s.cantidad;
      if (s.expediente && String(s.expediente).length > String(g.expediente).length) g.expediente = s.expediente;
      if (s.enviado && (!g.enviado || s.enviado > g.enviado)) g.enviado = s.enviado;
      (s.presupuestos || []).forEach(function (p) { g.presupuestos.push(p); });
    });
    return orden.map(function (k) {
      var g = porPac[k];
      g.hilos = hilosPorPac[k] || [];
      // una sola fila por firma: primero el PDF (si mandó PDF y Excel, se toma el PDF); entre iguales, el más reciente
      var porFirma = {};
      g.presupuestos.forEach(function (p) {
        var f = nombreFirma(p), a = porFirma[f];
        if (!a || rangoAdjunto(p) > rangoAdjunto(a) || (rangoAdjunto(p) === rangoAdjunto(a) && String(p.fecha) > String(a.fecha))) porFirma[f] = p;
      });
      g.firmas = Object.keys(porFirma).map(function (f) {
        var p = porFirma[f];
        return { firma: f, msg: p.msg, i: p.i, archivo: p.archivo, fecha: p.fecha };
      });
      return g;
    }).sort(function (a, b) { return String(b.enviado).localeCompare(String(a.enviado)); });
  }

  var _bandejaDatos = [];

  function cerrarBandeja() {
    var f = $("bdj-fondo");
    if (f) f.parentNode.removeChild(f);
  }

  function pintarBandeja(filtro) {
    var cont = $("bdj-lista");
    if (!cont) return;
    var f = normPac(filtro);
    var datos = _bandejaDatos.filter(function (g) {
      return !f || normPac(g.paciente + " " + g.expediente).indexOf(f) >= 0;
    });
    if (!datos.length) {
      cont.innerHTML = '<div class="bdj-estado">' + (_bandejaDatos.length ? "No hay coincidencias." : "No hay pedidos de cotización en los últimos 90 días.") + "</div>";
      return;
    }
    var html = '<table class="bdj-tabla"><thead><tr>' +
      "<th>Pedido</th><th>Paciente</th><th>Expte.</th><th>Cant.</th><th>Presupuestos recibidos</th><th></th>" +
      "</tr></thead><tbody>";
    datos.forEach(function (g) {
      var idx = _bandejaDatos.indexOf(g);
      var vacio = !g.firmas.length;
      html += '<tr class="' + (vacio ? "bdj-vacio" : "") + '">' +
        "<td>" + esc(fechaCorta(g.enviado)) + "</td>" +
        '<td class="bdj-pac">' + esc(g.paciente) + "</td>" +
        "<td>" + esc(g.expediente || "—") + "</td>" +
        "<td>" + esc(g.cantidad || "—") + "</td>" +
        "<td>" + (vacio ? "Todavía nadie respondió"
          : g.firmas.map(function (x) { return '<span class="bdj-prov">' + esc(x.firma) + "</span>"; }).join("")) + "</td>" +
        '<td><button type="button" class="bdj-cargar" data-i="' + idx + '"' + (vacio ? " disabled" : "") +
        ">Cargar en el cuadro</button>" +
        '<button type="button" class="bdj-hecho" data-i="' + idx + '" title="Ya lo trabajé: sacarlo de la bandeja">✔ Trabajado</button></td></tr>';
    });
    html += "</tbody></table>";
    cont.innerHTML = html;
    [].slice.call(cont.querySelectorAll(".bdj-cargar")).forEach(function (b) {
      b.addEventListener("click", function () {
        var g = _bandejaDatos[Number(b.getAttribute("data-i"))];
        cerrarBandeja();
        cargarEnCuadro(g);
      });
    });
    [].slice.call(cont.querySelectorAll(".bdj-hecho")).forEach(function (b) {
      b.addEventListener("click", function () {
        var g = _bandejaDatos[Number(b.getAttribute("data-i"))];
        if (!confirm("¿Sacar de la bandeja el pedido de " + g.paciente + "?\n\nNo se borra nada del mail: queda en Gmail con la etiqueta \"Trabajado\".")) return;
        marcarTrabajados([g]);
      });
    });
  }

  // Pone la etiqueta "Trabajado" en Gmail y los saca de la bandeja (no borra nada)
  function marcarTrabajados(grupos) {
    var ids = [];
    grupos.forEach(function (g) { (g.hilos || []).forEach(function (h) { ids.push(h); }); });
    if (!ids.length) return Promise.resolve(0);
    var lotes = [];
    for (var j = 0; j < ids.length; j += 40) lotes.push(ids.slice(j, j + 40));
    var cadena = Promise.resolve();
    lotes.forEach(function (l) {
      cadena = cadena.then(function () { return llamarBandeja({ accion: "trabajado", hilos: l.join(",") }); });
    });
    return cadena.then(function () {
      _bandejaDatos = _bandejaDatos.filter(function (g) { return grupos.indexOf(g) < 0; });
      pintarBandeja($("bdj-buscar") ? $("bdj-buscar").value : "");
      return grupos.length;
    }).catch(function (ex) {
      alert("No pude marcarlo como trabajado: " + ex.message +
        (/desconocida/i.test(ex.message) ? "\n\nFalta actualizar el script del Gmail de audífonos a la versión nueva." : ""));
    });
  }

  function marcarTodosVisibles() {
    var f = normPac($("bdj-buscar") ? $("bdj-buscar").value : "");
    var visibles = _bandejaDatos.filter(function (g) {
      return !f || normPac(g.paciente + " " + g.expediente).indexOf(f) >= 0;
    });
    if (!visibles.length) return;
    if (!confirm("¿Sacar de la bandeja los " + visibles.length + " pedidos que se ven en la lista?\n\nNo se borra nada del mail: quedan en Gmail con la etiqueta \"Trabajado\".")) return;
    var b = $("bdj-todos");
    if (b) { b.disabled = true; b.textContent = "Marcando…"; }
    marcarTrabajados(visibles).then(function () {
      if (b) { b.disabled = false; b.textContent = "✔ Todos trabajados"; }
    });
  }

  function abrirBandeja() {
    cerrarBandeja();
    var fondo = document.createElement("div");
    fondo.id = "bdj-fondo";
    fondo.className = "bdj-fondo";
    fondo.innerHTML = '<div class="bdj-caja">' +
      '<div class="bdj-cab"><h3>📥 Presupuestos recibidos — Gmail audífonos</h3>' +
      '<div><button type="button" class="bdj-todos" id="bdj-todos" title="Marcar como trabajados todos los pedidos de la lista">✔ Todos trabajados</button> ' +
      '<button type="button" id="bdj-actualizar">↻ Actualizar</button> ' +
      '<button type="button" id="bdj-cerrar">✕ Cerrar</button></div></div>' +
      '<div class="bdj-filtro"><input type="text" id="bdj-buscar" placeholder="Buscar por paciente o Nº de expediente"></div>' +
      '<div class="bdj-lista" id="bdj-lista"><div class="bdj-estado">Leyendo el Gmail de audífonos…</div></div>' +
      "</div>";
    document.body.appendChild(fondo);
    fondo.addEventListener("click", function (ev) { if (ev.target === fondo) cerrarBandeja(); });
    $("bdj-cerrar").addEventListener("click", cerrarBandeja);
    $("bdj-actualizar").addEventListener("click", abrirBandeja);
    $("bdj-todos").addEventListener("click", marcarTodosVisibles);
    $("bdj-buscar").addEventListener("input", function () { pintarBandeja(this.value); });

    llamarBandeja({ accion: "listar" }).then(function (out) {
      _bandejaDatos = agruparSolicitudes(out.solicitudes);
      pintarBandeja($("bdj-buscar") ? $("bdj-buscar").value : "");
    }).catch(function (ex) {
      var c = $("bdj-lista");
      if (c) c.innerHTML = '<div class="bdj-estado">No pude leer el Gmail de audífonos (' + esc(ex.message) +
        "). Probá de nuevo con ↻ Actualizar.</div>";
    });
  }

  function esWord(nombre, mime) {
    var n = String(nombre || ""), m = String(mime || "");
    if (/\.(xlsx?|csv|pptx?)$/i.test(n) || /sheet|excel|presentation/i.test(m)) return false; // planillas: no son Word
    return /wordprocessingml|msword/i.test(m) || /\.docx?$/i.test(n);
  }
  // Prioridad del adjunto de un mismo proveedor: PDF > Word > lo demás (ej. una planilla Excel no se lee)
  function rangoAdjunto(p) {
    var n = String(p.archivo || "");
    if (/\.pdf$/i.test(n) || p.tipo === "pdf") return 3;
    if (/\.docx?$/i.test(n)) return 2;
    if (/\.xlsx$/i.test(n)) return 1;   // Excel: se lee, pero si el mismo proveedor mandó PDF o Word, gana ese
    return 0;
  }
  function esExcel(nombre, mime) {
    return /\.xlsx$/i.test(String(nombre || "")) || /spreadsheetml/i.test(String(mime || ""));
  }

  function base64AFile(b64, nombre, mime) {
    var bin = atob(b64);
    var bytes = new Uint8Array(bin.length);
    for (var j = 0; j < bin.length; j++) bytes[j] = bin.charCodeAt(j);
    var word = esWord(nombre, mime), excel = esExcel(nombre, mime);
    var tipo = excel ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      : word ? "application/vnd.openxmlformats-officedocument.wordprocessingml.document" : "application/pdf";
    var nom = nombre || "presupuesto";
    if (!/\.\w{2,4}$/.test(nom)) nom += excel ? ".xlsx" : word ? ".docx" : ".pdf";
    return new File([bytes], nom, { type: tipo });
  }

  // Presupuestos en Word (ej. IAR): se abre el .docx (es un zip) con JSZip, se saca el texto
  // de word/document.xml y se usa el lector local de montos.
  var _jszipPromise = null;
  function cargarJSZipBandeja() {
    if (window.JSZip) return Promise.resolve(window.JSZip);
    if (_jszipPromise) return _jszipPromise;
    _jszipPromise = new Promise(function (res, rej) {
      var sc = document.createElement("script");
      sc.src = "https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js";
      sc.onload = function () { window.JSZip ? res(window.JSZip) : rej(new Error("JSZip")); };
      sc.onerror = function () { _jszipPromise = null; rej(new Error("lector de Word no disponible")); };
      document.head.appendChild(sc);
    });
    return _jszipPromise;
  }

  function textoDeDocx(xml) {
    var parrafos = String(xml).split(/<\/w:p>/);
    return parrafos.map(function (p) {
      var partes = p.match(/<w:t(?:\s[^>]*)?>[^<]*<\/w:t>/g) || [];
      return partes.map(function (t) { return t.replace(/<[^>]+>/g, ""); }).join("");
    }).filter(Boolean).join("\n")
      .replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'");
  }

  function leerWord(k, file) {
    var info = $("c-pdfinfo" + k);
    var sug = $("c-sug" + k);
    sug.innerHTML = "";
    info.textContent = " 📎 " + file.name + " — leyendo Word…";
    cargarJSZipBandeja().then(function (JSZip) {
      return file.arrayBuffer().then(function (buf) { return JSZip.loadAsync(buf); });
    }).then(function (zip) {
      var doc = zip.file("word/document.xml");
      if (!doc) throw new Error("no es un .docx (puede ser un .doc viejo)");
      return doc.async("string");
    }).then(function (xml) {
      procesarTexto(k, file, info, sug, textoDeDocx(xml), false, "");
      info.textContent = info.textContent.replace("(lector local)", "(Word)");
    }).catch(function (ex) {
      info.textContent = " 📎 " + file.name + " — no pude leer el Word (" + ex.message + "), cargá el precio a mano";
      sug.appendChild(crearBtnNegativa(k));
    });
  }

  // Presupuestos en Excel (ej. Vistalli): el .xlsx también es un zip; se arma el texto fila por fila
  // (textos compartidos + valores de las celdas) y se usa el mismo lector local de montos.
  function textoDeXlsx(zip) {
    var ss = zip.file("xl/sharedStrings.xml"), st = zip.file("xl/styles.xml");
    var estilosFecha = {};   // índices de estilo de celda que son FECHAS (Excel guarda la fecha como número: 46331 = 05/11/2026)
    return (st ? st.async("string") : Promise.resolve("")).then(function (stXml) {
      var fmtFecha = {};
      [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57].forEach(function (n) { fmtFecha[n] = true; });
      (stXml.match(/<numFmt\b[^>]*>/g) || []).forEach(function (f) {
        var id = Number((f.match(/numFmtId="(\d+)"/) || [])[1]);
        var code = ((f.match(/formatCode="([^"]*)"/) || [])[1] || "").replace(/"[^"]*"|\[[^\]]*\]/g, "");
        if (/[dy]/i.test(code) || /m{1,4}[^a-z]*[dy]|[dy][^a-z]*m/i.test(code)) fmtFecha[id] = true;
      });
      var xfs = ((stXml.match(/<cellXfs[\s\S]*?<\/cellXfs>/) || [])[0] || "").match(/<xf\b[^>]*>/g) || [];
      xfs.forEach(function (xf, i) { if (fmtFecha[Number((xf.match(/numFmtId="(\d+)"/) || [])[1])]) estilosFecha[i] = true; });
      return ss ? ss.async("string") : "";
    }).then(function (ssXml) {
      var dec = function (t) { return String(t).replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); }).replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'"); };
      var compartidos = (ssXml.match(/<si>[\s\S]*?<\/si>/g) || []).map(function (si) {
        return dec((si.match(/<t(?:\s[^>]*)?>[^<]*<\/t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ""); }).join(""));
      });
      var hojas = Object.keys(zip.files).filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); }).sort();
      return Promise.all(hojas.map(function (n) { return zip.file(n).async("string"); })).then(function (xmls) {
        return xmls.map(function (xml) {
          return (xml.match(/<row[\s\S]*?<\/row>/g) || []).map(function (row) {
            return (row.match(/<c\b[\s\S]*?(?:\/>|<\/c>)/g) || []).map(function (c) {
              var tipo = (c.match(/\bt="([^"]+)"/) || [])[1] || "";
              var v = (c.match(/<v>([^<]*)<\/v>/) || [])[1];
              if (tipo === "inlineStr") return dec((c.match(/<t[^>]*>([^<]*)<\/t>/) || [])[1] || "");
              if (v == null) return "";
              if (tipo === "s") return compartidos[Number(v)] || "";
              if (tipo === "str" || tipo === "b") return dec(v);
              var num = Number(v);
              if (isNaN(num)) return dec(v);
              var est = (c.match(/\bs="(\d+)"/) || [])[1];
              if (est != null && estilosFecha[Number(est)] && num > 20000 && num < 80000) {
                var d = new Date(Math.round((num - 25569) * 86400000));   // fecha de Excel → dd/mm/aaaa (nunca se toma como precio)
                return String(d.getUTCDate()).padStart(2, "0") + "/" + String(d.getUTCMonth() + 1).padStart(2, "0") + "/" + d.getUTCFullYear();
              }
              // importes con formato argentino y $: así el lector los reconoce como precio
              return num >= 10000 ? "$ " + num.toLocaleString("es-AR", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : String(Math.round(num * 100) / 100);
            }).filter(Boolean).join("   ");
          }).filter(Boolean).join("\n");
        }).join("\n");
      });
    });
  }
  function leerExcel(k, file) {
    var info = $("c-pdfinfo" + k);
    var sug = $("c-sug" + k);
    sug.innerHTML = "";
    info.textContent = " 📎 " + file.name + " — leyendo Excel…";
    cargarJSZipBandeja().then(function (JSZip) {
      return file.arrayBuffer().then(function (buf) { return JSZip.loadAsync(buf); });
    }).then(function (zip) {
      if (!zip.file("xl/workbook.xml")) throw new Error("no es un .xlsx (puede ser un .xls viejo)");
      return textoDeXlsx(zip);
    }).then(function (texto) {
      procesarTexto(k, file, info, sug, texto, false, "");
      info.textContent = info.textContent.replace("(lector local)", "(Excel)");
    }).catch(function (ex) {
      info.textContent = " 📎 " + file.name + " — no pude leer el Excel (" + ex.message + "), cargá el precio a mano";
      sug.appendChild(crearBtnNegativa(k));
    });
  }

  // Pone el PDF en el input de la fila y dispara la lectura de siempre (Gemini → respaldo local)
  function inyectarPdf(k, file) {
    if (esExcel(file.name, file.type)) { leerExcel(k, file); return; }
    if (esWord(file.name, file.type)) { leerWord(k, file); return; }
    var input = $("c-file" + k);
    if (!input) return;
    var dt = new DataTransfer();
    dt.items.add(file);
    input.files = dt.files;
    input.dispatchEvent(new Event("change"));
  }

  // Cuando todas las filas tienen precio, sugiere ganadora a la de menor precio unitario
  function sugerirGanadoraCuandoTermine() {
    var intentos = 0;
    var timer = setInterval(function () {
      intentos++;
      var filas = [].slice.call($("c-filas").children);
      var listos = filas.every(function (f) { return String(f.querySelector(".c-precio").value || "").trim(); });
      if (!listos && intentos < 90) return;
      clearInterval(timer);
      var mejor = null, mejorPrecio = Infinity;
      filas.forEach(function (f) {
        var raw = String(f.querySelector(".c-precio").value || "").trim();
        if (!raw || raw.toUpperCase() === "NEGATIVA") return;
        var n = soloNumeros(raw);
        if (n && n < mejorPrecio) { mejorPrecio = n; mejor = f; }
      });
      if (mejor) {
        mejor.querySelector(".c-gan").checked = true;
        avisar("✅ Presupuestos cargados desde el mail. Ganadora sugerida: " +
          mejor.querySelector(".c-prov").value + " (menor precio). Revisá precios y expediente antes de generar.", false);
      } else if (!listos) {
        avisar("Cargué los presupuestos, pero en alguno no encontré el precio: completalo a mano y elegí la ganadora.", true);
      }
    }, 1000);
  }

  var _cargadoDesdeMail = null;

  /* Busca en Mesa de Entradas (genres_mesa) el ingreso de audífonos de este paciente y pone el
     Nº de expediente COMPLETO. Con número en el mail: busca por número y confirma por nombre.
     Sin número: busca por nombre entre los ingresos de audífonos. Si hay duda, no toca nada. */
  function completarExpDesdeMesa(g, exp) {
    try {
      if (!window.firebase || !firebase.firestore) return;
      var tokens = function (t) { return normPac(t).split(" ").filter(function (w) { return w.length > 1 && !/^(DE|DEL|LA|LAS|LOS|Y)$/.test(w); }); };
      var tp = tokens(g.paciente);
      if (tp.length < 2) return;
      var coincide = function (m) { var tm = tokens(m.paciente); return tp.every(function (w) { return tm.indexOf(w) >= 0; }) || tm.length > 1 && tm.every(function (w) { return tp.indexOf(w) >= 0; }); };
      var num = (String(g.expediente || "").match(/\d{1,6}/) || [])[0];
      var db = firebase.firestore(), col = db.collection("genres_mesa");
      var consultas = num
        ? [col.where("num", "==", String(Number(num))).get(), col.where("num", "==", Number(num)).get().catch(function () { return { docs: [] }; })]
        : [col.get()]; // sin número: se busca por nombre en todos los ingresos (son pocos)
      var tomado = String(exp.value || "");
      Promise.all(consultas).then(function (rs) {
        var vistos = {}, c = [];
        rs.forEach(function (q) { q.docs.forEach(function (d) { if (!vistos[d.id]) { vistos[d.id] = 1; c.push(d.data()); } }); });
        c = c.filter(function (m) { return !m.anulado && m.nroExp && (m.tipo || "audio") === "audio" && coincide(m); });
        if (!c.length) return;
        c.sort(function (a, b) { return (b.ingresoMs || 0) - (a.ingresoMs || 0); });
        var full = String(c[0].nroExp).trim();
        if (String(exp.value || "") !== tomado) return; // el usuario ya lo tocó: no pisar
        exp.value = full;
        try { exp.dispatchEvent(new Event("input", { bubbles: true })); exp.dispatchEvent(new Event("change", { bubbles: true })); } catch (e) {}
        avisar("📥 Nº de expediente completado con Mesa de Entradas: " + full + ". Revisalo antes de generar.", false);
      }).catch(function (e) { console.warn("Mesa de entradas (completar expediente):", e); });
    } catch (e) { console.warn("Mesa de entradas (completar expediente):", e); }
  }

  function cargarEnCuadro(g) {
    if (!g || !g.firmas.length) return;
    _cargadoDesdeMail = g;
    if (typeof window.cambiarTab === "function") window.cambiarTab("comparativo");

    $("c-paciente").value = g.paciente;
    if (g.cantidad) { $("c-cantidad").value = g.cantidad; }
    var exp = $("c-nroExp");
    // Si el mail no trae número (ej. adjunto "EXPEDIENTE - …" → "-"), el casillero queda vacío
    exp.value = /\d/.test(String(g.expediente || "")) ? g.expediente : "";

    // Reemplazar las filas por una por cada firma que respondió
    var cont = $("c-filas");
    cont.innerHTML = "";
    $("c-firmas").removeAttribute("data-tocado");
    g.firmas.forEach(function (x) { agregarFila(x.firma, false); });

    var filas = [].slice.call(cont.children);
    avisar("Descargando " + g.firmas.length + " presupuesto(s) del mail…", false);

    // De a uno, para no saturar la lectura
    var cadena = Promise.resolve();
    g.firmas.forEach(function (x, n) {
      var k = filas[n].querySelector(".c-precio").id.replace("c-precio", "");
      cadena = cadena.then(function () {
        $("c-pdfinfo" + k).textContent = " 📎 " + x.archivo + " — bajando del mail…";
        return llamarBandeja({ accion: "pdf", msg: x.msg, i: x.i }).then(function (out) {
          inyectarPdf(k, base64AFile(out.base64, out.nombre || x.archivo, out.mime));
        }).catch(function (ex) {
          $("c-pdfinfo" + k).textContent = " 📎 " + x.archivo + " — no se pudo bajar (" + ex.message + "), subilo a mano";
        });
      });
    });
    cadena.then(function () {
      avisar("Leyendo los presupuestos… cuando terminen te marco la ganadora.", false);
      sugerirGanadoraCuandoTermine();
    });

    // El Nº de expediente del mail viene incompleto (solo el número, o nada): se completa con el
    // ingreso de MESA DE ENTRADAS (genres_mesa) del mismo paciente, ej. 4058 → 4058/412/R/2026.
    completarExpDesdeMesa(g, exp);

    // Si no se pudo completar, queda listo para completar a mano con Tab
    exp.focus();
    try { exp.setSelectionRange(exp.value.length, exp.value.length); } catch (e) {}
    if (exp.scrollIntoView) exp.scrollIntoView({ behavior: "smooth", block: "center" });
  }

  /* ---------- 6. Inyección ---------- */
  function init() {
    var tabs = document.querySelector(".tabs");
    var cuerpo = document.querySelector(".body");
    if (!tabs || !cuerpo || $("panel-comparativo")) return;

    var estilo = document.createElement("style");
    estilo.textContent = CSS;
    document.head.appendChild(estilo);

    var tab = document.createElement("div");
    tab.className = "tab";
    tab.dataset.tab = "comparativo";
    tab.textContent = "📊 Cuadro Comparativo";
    tab.addEventListener("click", function () { window.cambiarTab("comparativo"); });
    tabs.appendChild(tab);

    // Pestaña "Listado" SIEMPRE al final (su panel viene en el index.html).
    if ($("panel-listado") && !document.querySelector('.tabs .tab[data-tab="listado"]')) {
      var tabLst = document.createElement("div");
      tabLst.className = "tab";
      tabLst.dataset.tab = "listado";
      tabLst.textContent = "📋 Listado";
      tabLst.addEventListener("click", function () { window.cambiarTab("listado"); });
      tabs.appendChild(tabLst);
    }

    var panel = document.createElement("div");
    panel.id = "panel-comparativo";
    panel.className = "panel";
    panel.innerHTML = PANEL_HTML;
    cuerpo.appendChild(panel);

    // Fecha de adjudicación predeterminada = hoy (hora LOCAL, formato dd/mm/aaaa), editable a mano
    (function () {
      var f = $("c-fecha");
      if (f && !f.value) {
        var d = new Date();
        var dd = String(d.getDate()).padStart(2, "0");
        var mm = String(d.getMonth() + 1).padStart(2, "0");
        f.value = dd + "/" + mm + "/" + d.getFullYear();
      }
    })();

    // Máscara del expediente, reusando la función original si existe
    if (typeof window.expKeydown === "function") {
      $("c-nroExp").addEventListener("keydown", function (ev) {
        window.expKeydown(this, ev);
      });
    }

    // Si se edita a mano el campo de firmas, dejamos de autocompletarlo
    $("c-firmas").addEventListener("input", function () {
      this.setAttribute("data-tocado", "1");
    });

    $("c-add").addEventListener("click", function () { agregarFila("", false); });
    $("c-bandeja-btn").addEventListener("click", abrirBandeja);
    $("c-btn").addEventListener("click", generar);

    // Al cambiar la cantidad de audífonos, recalcular el total de cada fila
    $("c-cantidad").addEventListener("input", recomputarTotales);

    // Tres filas iniciales, la tercera marcada como ganadora
    PROVEEDORES_SUGERIDOS.forEach(function (nombre, i) {
      agregarFila(nombre, i === 2);
    });

    // Etiquetar las solapas que ya venían en el HTML (Anteojos, Audífonos, Listado…)
    // con su propio nombre, leyéndolo del onclick. Así no dependemos del orden.
    var solapasHtml = document.querySelectorAll(".tabs .tab");
    for (var s = 0; s < solapasHtml.length; s++) {
      if (solapasHtml[s].dataset.tab) continue;
      var oc = solapasHtml[s].getAttribute("onclick") || "";
      var mm = oc.match(/cambiarTab\(['"]([^'"]+)['"]\)/);
      if (mm) solapasHtml[s].dataset.tab = mm[1];
    }

    // cambiarTab robusto: opera por data-tab (no por posición) y contempla todas
    // las pestañas presentes, incluida "listado" si existe.
    window.cambiarTab = function (destino) {
      var solapas = document.querySelectorAll(".tabs .tab");
      for (var i = 0; i < solapas.length; i++) {
        solapas[i].classList.toggle("active", solapas[i].dataset.tab === destino);
      }
      ["anteojos", "audio", "listado", "comparativo"].forEach(function (n) {
        var pnl = $("panel-" + n);
        if (pnl) pnl.classList.toggle("active", n === destino);
      });
      // Si abrimos el Listado, refrescarlo (la función vive en index.html)
      if (destino === "listado" && typeof window.renderListado === "function") {
        window.renderListado();
      }
    };
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
})();
