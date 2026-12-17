(function () {
  "use strict";
  var M = window.MotorPlantillas;
  var CFG = window.CONFIG_PLANTILLAS || {};
  var $ = function (id) { return document.getElementById(id); };
  var enOutlook = false;

  var plantillas = [];        // { titulo, categoria, leer: () => Promise<ArrayBuffer>, analisis }
  var origen = "";
  var actual = null;          // plantilla abierta
  var seccion = null;         // idioma elegido
  var valores = {};
  var resultado = null;

  // ---------------------------------------------------------------- Fuentes
  function base64ABuffer(b64) {
    var bin = atob(b64), n = bin.length, buf = new Uint8Array(n);
    for (var i = 0; i < n; i++) buf[i] = bin.charCodeAt(i);
    return buf.buffer;
  }
  function desdeDemo() {
    return (window.PLANTILLAS_DEMO || []).map(function (p) {
      return { titulo: p.titulo, categoria: p.categoria, leer: function () { return Promise.resolve(base64ABuffer(p.base64)); } };
    });
  }
  function desdeArchivos(files) {
    return Array.prototype.filter.call(files, function (f) {
      return /\.docx$/i.test(f.name) && f.name.charAt(0) !== "~";
    }).map(function (f) {
      var ruta = (f.webkitRelativePath || "").split("/");
      var categoria = ruta.length > 2 ? ruta[ruta.length - 2] : "Sin categoría";
      return {
        titulo: f.name.replace(/\.docx$/i, ""),
        categoria: categoria,
        leer: function () { return f.arrayBuffer ? f.arrayBuffer() : new Response(f).arrayBuffer(); }
      };
    });
  }
  // Versión 2: lectura desde SharePoint con Microsoft Graph (pendiente de la aprobación del proveedor).
  function desdeSharePoint() {
    return Promise.reject(new Error("La conexión con SharePoint aún no está activada."));
  }

  // ---------------------------------------------------------------- Lista
  function pintarLista() {
    var q = M.clave($("buscar").value || "");
    var cont = $("lista");
    cont.innerHTML = "";
    var grupos = {};
    plantillas.forEach(function (p, i) {
      if (q && M.clave(p.titulo + " " + p.categoria).indexOf(q) < 0) return;
      (grupos[p.categoria] = grupos[p.categoria] || []).push(i);
    });
    var cats = Object.keys(grupos).sort(function (a, b) { return a.localeCompare(b, "es"); });
    if (!cats.length) {
      cont.innerHTML = '<p class="fuente">' + (plantillas.length ? "No hay plantillas con ese nombre." : "No hay plantillas cargadas.") + "</p>";
    }
    cats.forEach(function (c) {
      var h = document.createElement("div");
      h.className = "categoria";
      h.textContent = c;
      cont.appendChild(h);
      grupos[c].sort(function (a, b) { return plantillas[a].titulo.localeCompare(plantillas[b].titulo, "es"); })
        .forEach(function (i) {
          var b = document.createElement("button");
          b.className = "plantilla";
          b.textContent = plantillas[i].titulo;
          b.addEventListener("click", function () { abrir(i); });
          cont.appendChild(b);
        });
    });
    $("fuente").textContent = plantillas.length ? plantillas.length + " plantillas · " + origen : "";
  }

  function mostrarLista() {
    actual = null;
    $("vistaLista").classList.remove("oculto");
    $("vistaForm").classList.add("oculto");
    $("pie").classList.add("oculto");
    $("btnVolver").classList.add("oculto");
    $("titulo").textContent = "Plantillas de correo";
  }

  // ---------------------------------------------------------------- Abrir plantilla
  function abrir(i) {
    var p = plantillas[i];
    var listo = p.analisis ? Promise.resolve(p.analisis) :
      p.leer().then(function (buf) {
        return mammoth.convertToHtml({ arrayBuffer: buf });
      }).then(function (r) {
        p.analisis = M.analizar(r.value, document);
        return p.analisis;
      });
    listo.then(function (a) {
      actual = p;
      $("titulo").textContent = p.titulo;
      $("vistaLista").classList.add("oculto");
      $("vistaForm").classList.remove("oculto");
      $("pie").classList.remove("oculto");
      $("btnVolver").classList.remove("oculto");
      var sel = $("idioma");
      sel.innerHTML = "";
      a.idiomas.forEach(function (s, k) {
        var o = document.createElement("option");
        o.value = String(k);
        o.textContent = s.idioma;
        sel.appendChild(o);
      });
      $("bloqueIdioma").classList.toggle("oculto", a.idiomas.length < 2);
      elegirIdioma(0);
      window.scrollTo(0, 0);
    }).catch(function (e) {
      $("fuente").innerHTML = '<span class="error">No se ha podido leer «' + p.titulo + "»: " + (e && e.message) + "</span>";
    });
  }

  function elegirIdioma(k) {
    // Se conservan los valores con el mismo nombre al cambiar de idioma.
    seccion = actual.analisis.idiomas[k];
    $("idioma").value = String(k);
    var notas = $("notas");
    notas.innerHTML = "";
    seccion.notas.forEach(function (n) {
      var d = document.createElement("div");
      d.className = "nota";
      d.textContent = n;
      notas.appendChild(d);
    });
    construirControles();
    actualizar();
  }

  function construirControles() {
    var cont = $("controles");
    cont.innerHTML = "";
    var nuevos = {};
    seccion.controles.forEach(function (c) {
      var div = document.createElement("div");
      div.className = "control" + (c.tipo === "casilla" ? " casilla" : "");
      div.setAttribute("data-clave", c.clave);
      var id = "c_" + Math.random().toString(36).slice(2);
      var previo = valores[c.clave];
      if (c.tipo === "casilla") {
        div.innerHTML = '<label><input type="checkbox" id="' + id + '"> <span></span></label>';
        div.querySelector("span").textContent = c.etiqueta;
        var cb = div.querySelector("input");
        cb.checked = previo === true;
        nuevos[c.clave] = cb.checked;
        cb.addEventListener("change", function () { valores[c.clave] = cb.checked; actualizar(); });
      } else if (c.tipo === "lista") {
        var lbl = document.createElement("label");
        lbl.setAttribute("for", id);
        lbl.textContent = c.etiqueta;
        var sel = document.createElement("select");
        sel.id = id;
        c.opciones.forEach(function (o) {
          var op = document.createElement("option");
          op.value = o;
          op.textContent = o;
          sel.appendChild(op);
        });
        if (typeof previo === "string" && c.opciones.indexOf(previo) >= 0) sel.value = previo;
        nuevos[c.clave] = sel.value;
        sel.addEventListener("change", function () { valores[c.clave] = sel.value; actualizar(); });
        div.appendChild(lbl);
        div.appendChild(sel);
      } else {
        var l2 = document.createElement("label");
        l2.setAttribute("for", id);
        l2.textContent = c.etiqueta;
        var inp = document.createElement("input");
        inp.type = "text";
        inp.id = id;
        inp.value = typeof previo === "string" ? previo : (c.defecto || "");
        if (/fecha|data /i.test(c.etiqueta + " ")) inp.placeholder = "dd/mm/aa";
        else if (/importe|import |cuota|quota|pagos a cuenta|pagaments a compte|resultado contable|resultat comptable/i.test(c.etiqueta + " ")) inp.placeholder = "0,00";
        nuevos[c.clave] = inp.value;
        inp.addEventListener("input", function () { valores[c.clave] = inp.value; actualizar(); });
        div.appendChild(l2);
        div.appendChild(inp);
      }
      cont.appendChild(div);
    });
    Object.keys(nuevos).forEach(function (k) { valores[k] = nuevos[k]; });
  }

  // ---------------------------------------------------------------- Vista previa
  function actualizar() {
    seccion.controles.forEach(function (c) {
      var d = document.querySelector('#controles [data-clave="' + c.clave.replace(/"/g, '\\"') + '"]');
      if (d) d.classList.toggle("oculto", !M.visible(c, valores));
    });
    resultado = M.renderizar(seccion, valores, document);
    $("prevAsunto").textContent = resultado.asunto || "(sin asunto)";
    $("prevCuerpo").innerHTML = resultado.html;
    var est = $("estado");
    if (resultado.faltan.length) {
      est.className = "aviso";
      est.textContent = "Pendiente: " + resultado.faltan.join(" · ") + ". Saldrá marcado en amarillo.";
    } else {
      est.className = "ok";
      est.textContent = "Todo listo.";
    }
  }

  function mensaje(clase, texto) { var e = $("estado"); e.className = clase; e.textContent = texto; }

  // ---------------------------------------------------------------- Acciones
  function insertar() {
    if (!enOutlook) { mensaje("aviso", "No estás dentro de Outlook. Usa «Copiar» y pega el texto en el correo."); return; }
    var item = Office.context.mailbox.item;
    if (!item || !item.body || !item.body.setSelectedDataAsync) {
      mensaje("aviso", "Abre primero un correo nuevo (o una respuesta) y vuelve a pulsar.");
      return;
    }
    var r = resultado;
    var pegarCuerpo = function () {
      item.body.setSelectedDataAsync(r.html, { coercionType: Office.CoercionType.Html }, function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          mensaje(r.faltan.length ? "aviso" : "ok", r.faltan.length
            ? "Insertado. Revisa lo marcado en amarillo: " + r.faltan.join(" · ") + "."
            : "Insertado. Revisa el correo y añade los adjuntos.");
        } else {
          mensaje("error", "No se ha podido insertar: " + (res.error && res.error.message));
        }
      });
    };
    if (r.asunto && item.subject && item.subject.setAsync) item.subject.setAsync(r.asunto, pegarCuerpo);
    else pegarCuerpo();
  }

  function copiar() {
    var html = resultado.html, texto = M.aTextoPlano(html, document);
    var ok = function () { mensaje("ok", "Cuerpo copiado. Pégalo en el correo (clic en el asunto para copiarlo)."); };
    if (navigator.clipboard && window.ClipboardItem) {
      navigator.clipboard.write([new ClipboardItem({
        "text/html": new Blob([html], { type: "text/html" }),
        "text/plain": new Blob([texto], { type: "text/plain" })
      })]).then(ok, function () { copiarSeleccion(ok); });
    } else copiarSeleccion(ok);
  }
  function copiarSeleccion(ok) {
    var r = document.createRange(), s = window.getSelection();
    r.selectNodeContents($("prevCuerpo"));
    s.removeAllRanges();
    s.addRange(r);
    try { document.execCommand("copy"); ok(); } catch (e) { mensaje("aviso", "Selecciona la vista previa y copia con Ctrl+C."); }
    s.removeAllRanges();
  }

  // ---------------------------------------------------------------- Inicio
  function cargar(lista, nombreOrigen) {
    plantillas = lista;
    origen = nombreOrigen;
    pintarLista();
    mostrarLista();
  }

  function iniciar() {
    $("buscar").addEventListener("input", pintarLista);
    $("btnVolver").addEventListener("click", mostrarLista);
    $("idioma").addEventListener("change", function () { elegirIdioma(Number($("idioma").value)); });
    $("btnInsertar").addEventListener("click", insertar);
    $("btnCopiar").addEventListener("click", copiar);
    $("prevAsunto").addEventListener("click", function () {
      if (navigator.clipboard && resultado) navigator.clipboard.writeText(resultado.asunto).then(function () { mensaje("ok", "Asunto copiado."); });
    });
    $("zonaCargar").classList.toggle("oculto", CFG.mostrarCargaLocal === false);
    $("cargarArchivos").addEventListener("change", function (e) {
      var l = desdeArchivos(e.target.files);
      if (l.length) cargar(l, "cargadas desde tu ordenador");
    });
    $("cargarCarpeta").addEventListener("change", function (e) {
      var l = desdeArchivos(e.target.files);
      if (l.length) cargar(l, "cargadas desde una carpeta de tu ordenador");
    });

    if (CFG.sharepoint && CFG.sharepoint.activo) {
      desdeSharePoint().then(function (l) { cargar(l, "SharePoint"); }, function (e) {
        cargar(desdeDemo(), "demo (SharePoint no disponible: " + e.message + ")");
      });
    } else {
      cargar(desdeDemo(), window.PLANTILLAS_DEMO ? "demo incluida en el panel" : "");
    }
  }

  var arrancado = false;
  function arrancar() { if (!arrancado) { arrancado = true; iniciar(); } }
  if (window.Office && Office.onReady) {
    Office.onReady(function (info) {
      enOutlook = !!(info && info.host === Office.HostType.Outlook);
      arrancar();
    });
    setTimeout(arrancar, 1500);
  } else if (document.readyState !== "loading") arrancar();
  else document.addEventListener("DOMContentLoaded", arrancar);
})();
