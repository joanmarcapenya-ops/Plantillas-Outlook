/*
 * Motor de plantillas de correo (Bass4).
 * Lee el HTML de una plantilla Word (convertida con mammoth) y:
 *  - separa los idiomas          [[Idioma: Castellano]]
 *  - saca el asunto              primer párrafo «Asunto: ...»
 *  - saca las notas internas     [[Nota: ...]]
 *  - detecta los campos          [Campo]  [Campo: a / b]  [Campo = valor]
 *  - fórmulas                    [=Importe × 1,10]
 *  - recordatorios en amarillo   [!Pegar aquí la captura]
 *  - bloques opcionales          [[Si: Algo]] ... [[Fin]]   [[Si: Campo = valor]] ... [[Fin]]
 */
(function (root) {
  "use strict";

  var RE_MARCADOR = /^\s*\[\[\s*(Idioma|Nota|Si|Fin)\s*(?::\s*([\s\S]*?))?\s*\]\]\s*$/i;
  var RE_ASUNTO = /^\s*(Asunto|Assumpte)\s*(e-mail)?\s*:\s*/i;
  // [ ... ] sin corchetes dentro; puede contener etiquetas HTML (formato partido en Word).
  var RE_CAMPO_HTML = /\[(?!\[)((?:[^\[\]<]|<[^>]*>)+?)\](?!\])/g;
  var RE_CAMPO_TXT = /\[(?!\[)([^\[\]]+?)\](?!\])/g;

  function clave(nombre) { return String(nombre).trim().toLowerCase().replace(/\s+/g, " "); }
  function sinEtiquetas(s) { return String(s).replace(/<[^>]*>/g, ""); }
  function decodificar(s) {
    return String(s).replace(/&nbsp;/g, " ").replace(/&amp;/g, "&").replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&#39;/g, "'");
  }
  function esc(s) {
    return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }

  // ---------- Números (formato español)
  function aNumero(t) {
    var s = String(t == null ? "" : t).replace(/€|\s/g, "");
    if (!s) return NaN;
    if (s.indexOf(",") >= 0) s = s.replace(/\./g, "").replace(",", ".");
    else if (/^\-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, "");
    return /^-?\d+(\.\d+)?$/.test(s) ? parseFloat(s) : NaN;
  }
  function formatoImporte(n) {
    var neg = n < 0, s = Math.abs(n).toFixed(2), partes = s.split(".");
    var ent = partes[0].replace(/\B(?=(\d{3})+(?!\d))/g, ".");
    return (neg ? "-" : "") + ent + "," + partes[1];
  }

  // ---------- Interpretar el texto de un campo
  function interpretarCampo(txt) {
    var t = decodificar(sinEtiquetas(txt)).trim();
    if (t.charAt(0) === "!") return { tipo: "recordatorio", texto: t.slice(1).trim() };
    if (t.charAt(0) === "=") return { tipo: "formula", expr: t.slice(1).trim() };
    var m = t.match(/^([^:=]+?)\s*:\s*(.+)$/);
    if (m && m[2].indexOf("/") >= 0) {
      return { tipo: "campo", nombre: m[1].trim(), opciones: m[2].split("/").map(function (o) { return o.trim(); }).filter(Boolean) };
    }
    m = t.match(/^([^=]+?)\s*=\s*(.+)$/);
    if (m) return { tipo: "campo", nombre: m[1].trim(), defecto: m[2].trim() };
    return { tipo: "campo", nombre: t };
  }

  function textoDe(el) { return (el.textContent || "").replace(/\u00a0/g, " "); }

  // Lista plana de bloques: hijos del contenedor; listas se recorren por elemento <li>.
  function bloques(cont) {
    var out = [];
    Array.prototype.forEach.call(cont.children, function (el) {
      var tag = el.tagName.toLowerCase();
      if (tag === "ul" || tag === "ol") {
        Array.prototype.forEach.call(el.children, function (li) { out.push(li); });
      } else out.push(el);
    });
    return out;
  }

  /**
   * analizar(html, doc) -> { idiomas: [ { idioma, asunto, html, notas, controles } ] }
   * controles: [{ clave, etiqueta, tipo: "texto"|"lista"|"casilla", opciones, defecto }]
   */
  function analizar(html, doc) {
    var cont = doc.createElement("div");
    cont.innerHTML = html;

    // 1) Separar por idiomas
    var secciones = [], actual = null;
    Array.prototype.slice.call(cont.children).forEach(function (el) {
      var m = textoDe(el).match(RE_MARCADOR);
      if (m && m[1].toLowerCase() === "idioma") {
        actual = { idioma: (m[2] || "").trim() || "General", nodos: [] };
        secciones.push(actual);
        return;
      }
      if (!actual) { actual = { idioma: "General", nodos: [] }; secciones.push(actual); }
      actual.nodos.push(el);
    });
    secciones = secciones.filter(function (s) { return s.nodos.length; });

    return {
      idiomas: secciones.map(function (s) {
        var div = doc.createElement("div");
        s.nodos.forEach(function (n) { div.appendChild(n); });
        return analizarSeccion(s.idioma, div);
      })
    };
  }

  function analizarSeccion(idioma, div) {
    var asunto = "", notas = [], controles = [], porClave = {};

    function anadir(c) {
      var k = clave(c.etiqueta);
      if (porClave[k]) {
        var e = porClave[k];
        (c.opciones || []).forEach(function (o) {
          e.opciones = e.opciones || [];
          if (e.opciones.indexOf(o) < 0) e.opciones.push(o);
        });
        if (e.opciones && e.tipo === "texto") e.tipo = "lista";
        if (c.defecto && !e.defecto) e.defecto = c.defecto;
        return e;
      }
      c.clave = k;
      porClave[k] = c;
      controles.push(c);
      return c;
    }
    // Asunto y notas (se quitan del cuerpo)
    Array.prototype.slice.call(div.children).forEach(function (el) {
      var t = textoDe(el);
      if (!asunto && RE_ASUNTO.test(t)) {
        asunto = t.replace(RE_ASUNTO, "").trim();
        el.parentNode.removeChild(el);
        return;
      }
      var m = t.match(RE_MARCADOR);
      if (m && m[1].toLowerCase() === "nota") {
        notas.push((m[2] || "").trim());
        el.parentNode.removeChild(el);
      }
    });

    // Campos en orden de aparición, incluidas las condiciones.
    // Cada control guarda en qué bloques aparece (c.donde), para mostrarlo solo si alguno está activo.
    var pila = [];
    function apuntar(c) {
      c.donde = c.donde || [];
      c.donde.push(pila.slice());
    }
    registrarCamposEn(asunto);
    bloques(div).forEach(function (el) {
      var t = textoDe(el);
      var m = t.match(RE_MARCADOR);
      if (m && m[1].toLowerCase() === "si") {
        var cond = (m[2] || "").trim();
        var p = cond.match(/^(.+?)\s*=\s*(.+)$/);
        var c = p ? anadir({ etiqueta: p[1].trim(), tipo: "lista", opciones: [p[2].trim()] })
                  : anadir({ etiqueta: cond, tipo: "casilla" });
        apuntar(c);
        pila.push(cond);
        return;
      }
      if (m && m[1].toLowerCase() === "fin") { pila.pop(); return; }
      registrarCamposEn(t);
    });
    function registrarCamposEn(texto) {
      var m2;
      RE_CAMPO_TXT.lastIndex = 0;
      var encontrados = [];
      while ((m2 = RE_CAMPO_TXT.exec(texto))) encontrados.push(m2[1]);
      encontrados.forEach(function (txt) {
        var c = interpretarCampo(txt);
        if (c.tipo !== "campo") return;
        apuntar(anadir({ etiqueta: c.nombre, tipo: c.opciones ? "lista" : "texto", opciones: c.opciones, defecto: c.defecto }));
      });
    }

    return { idioma: idioma, asunto: asunto, html: div.innerHTML, notas: notas, controles: controles };
  }

  // ---------- Fórmulas
  function calcular(expr, valores, controles) {
    var e = " " + expr + " ";
    var nombres = controles.filter(function (c) { return c.tipo !== "casilla"; })
      .map(function (c) { return c.etiqueta; })
      .sort(function (a, b) { return b.length - a.length; });
    var faltan = [], todosEnteros = true, fichas = [];
    // 1) Campos -> fichas «§n§» (antes de tocar operadores: los nombres pueden llevar «x»)
    nombres.forEach(function (n) {
      var re = new RegExp(n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi");
      e = e.replace(re, function () {
        var v = valores[clave(n)];
        var num = aNumero(v);
        if (isNaN(num)) { if (faltan.indexOf(n) < 0) faltan.push(n); num = 0; }
        else if (/[.,]/.test(String(v))) todosEnteros = false;
        fichas.push(num);
        return "§" + (fichas.length - 1) + "§";
      });
    });
    if (faltan.length) return { ok: false, faltan: faltan };
    // 2) Operadores y constantes
    e = e.replace(/×|÷|\s[xX]\s/g, function (m) { return m === "÷" ? "/" : "*"; });
    if (/\d,\d/.test(e)) todosEnteros = false;
    e = e.replace(/(\d+),(\d+)/g, "$1.$2");
    e = e.replace(/(\d+(?:\.\d+)?)\s*%/g, "($1/100)");
    // Solo sumas y restas de enteros (p. ej. «Ejercicio + 1») se muestran sin decimales.
    if (/[*\/]/.test(e)) todosEnteros = false;
    // 3) Fichas -> números
    e = e.replace(/§(\d+)§/g, function (m, i) { return "(" + fichas[Number(i)] + ")"; });
    if (!/^[\d\s.+\-*/()]+$/.test(e)) return { ok: false, error: "fórmula no válida: " + expr };
    var r;
    try { r = Function('"use strict";return (' + e + ");")(); } catch (x) { return { ok: false, error: "fórmula no válida: " + expr }; }
    if (typeof r !== "number" || !isFinite(r)) return { ok: false, error: "fórmula no válida: " + expr };
    var texto = todosEnteros && Math.round(r) === r ? String(r) : formatoImporte(r);
    return { ok: true, texto: texto };
  }

  // ---------- Evaluar condición
  function condicionCumple(cond, valores) {
    var p = cond.match(/^(.+?)\s*=\s*(.+)$/);
    if (p) return clave(valores[clave(p[1])] || "") === clave(p[2]);
    return valores[clave(cond)] === true;
  }

  // ¿Debe verse este control con los valores actuales?
  function visible(c, valores) {
    if (!c.donde || !c.donde.length) return true;
    return c.donde.some(function (ruta) {
      return ruta.every(function (cond) { return condicionCumple(cond, valores); });
    });
  }

  var AMARILLO = "background:#ffeb3b";

  /**
   * renderizar(seccion, valores, doc) -> { asunto, html, faltan: [etiquetas] }
   * valores: { clave: "texto" | true/false }
   */
  function renderizar(sec, valores, doc) {
    var faltan = [];
    function falta(n) { if (faltan.indexOf(n) < 0) faltan.push(n); }

    var div = doc.createElement("div");
    div.innerHTML = sec.html;

    // 1) Bloques condicionales
    var pila = [];
    var activo = function () { return pila.every(Boolean); };
    bloques(div).forEach(function (el) {
      var m = textoDe(el).match(RE_MARCADOR);
      if (m) {
        var tipo = m[1].toLowerCase();
        if (tipo === "si") pila.push(activo() && condicionCumple((m[2] || "").trim(), valores));
        else if (tipo === "fin") pila.pop();
        el.parentNode.removeChild(el);
        return;
      }
      if (!activo()) el.parentNode.removeChild(el);
    });

    // 2) Limpiar listas vacías y juntar listas seguidas
    Array.prototype.slice.call(div.querySelectorAll("ul,ol")).forEach(function (l) {
      if (!l.children.length) l.parentNode.removeChild(l);
    });
    Array.prototype.slice.call(div.children).forEach(function (el) {
      var prev = el.previousElementSibling;
      var tag = el.tagName.toLowerCase();
      if (prev && (tag === "ul" || tag === "ol") && prev.tagName.toLowerCase() === tag) {
        while (el.firstChild) prev.appendChild(el.firstChild);
        el.parentNode.removeChild(el);
      }
    });

    // 3) Bordes en tablas (Outlook no los pone por defecto)
    Array.prototype.forEach.call(div.querySelectorAll("table"), function (t) {
      t.setAttribute("style", "border-collapse:collapse;margin:6px 0");
      Array.prototype.forEach.call(t.querySelectorAll("td,th"), function (c) {
        c.setAttribute("style", "border:1px solid #999;padding:4px 6px;vertical-align:top;text-align:left");
      });
      Array.prototype.forEach.call(t.querySelectorAll("td p,th p"), function (p) { p.setAttribute("style", "margin:0"); });
    });

    // 4) Campos
    function valorCampo(txt, comoHTML) {
      var c = interpretarCampo(txt);
      if (c.tipo === "recordatorio") {
        falta("recordatorio: " + c.texto);
        return comoHTML ? '<span style="' + AMARILLO + '">[' + esc(c.texto) + "]</span>" : "[" + c.texto + "]";
      }
      if (c.tipo === "formula") {
        var r = calcular(c.expr, valores, sec.controles);
        if (r.ok) return comoHTML ? esc(r.texto) : r.texto;
        var msg = r.faltan ? "falta " + r.faltan.join(", ") : r.error;
        falta("cálculo (" + msg + ")");
        return comoHTML ? '<span style="' + AMARILLO + '">[' + esc("CÁLCULO: " + msg) + "]</span>" : "[CÁLCULO]";
      }
      var v = valores[clave(c.nombre)];
      v = typeof v === "string" ? v.trim() : "";
      if (!v) {
        falta(c.nombre);
        return comoHTML ? '<span style="' + AMARILLO + '">[' + esc(c.nombre.toUpperCase()) + "]</span>" : "[" + c.nombre.toUpperCase() + "]";
      }
      return comoHTML ? esc(v) : v;
    }
    var html = div.innerHTML.replace(RE_CAMPO_HTML, function (m, txt) { return valorCampo(txt, true); });
    var asunto = sec.asunto.replace(RE_CAMPO_TXT, function (m, txt) { return valorCampo(txt, false); });

    return { asunto: asunto, html: html, faltan: faltan };
  }

  // Texto plano a partir del HTML (para copiar)
  function aTextoPlano(html, doc) {
    var d = doc.createElement("div");
    d.innerHTML = html.replace(/<li>/g, "<li>- ").replace(/<\/(p|li|tr|h\d)>/g, "\n$&").replace(/<\/t[dh]>/g, " | $&");
    return textoDe(d).replace(/\n{3,}/g, "\n\n").trim();
  }

  var api = { analizar: analizar, renderizar: renderizar, visible: visible, aTextoPlano: aTextoPlano, aNumero: aNumero, formatoImporte: formatoImporte, clave: clave };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.MotorPlantillas = api;
})(this);
