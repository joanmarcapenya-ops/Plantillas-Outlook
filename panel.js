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
  // ---------------------------------------------------------------- SharePoint (versión 2)
  // Inicio de sesión con la cuenta de Microsoft 365 de quien usa Outlook (MSAL, autenticación
  // anidada) y lectura de los Word con Microsoft Graph. Permiso delegado: cada persona solo ve
  // lo que ya puede ver en SharePoint.
  var SP = CFG.sharepoint || {};
  var ALCANCES = ["User.Read", "Sites.Read.All"];
  var GRAPH = "https://graph.microsoft.com/v1.0";
  var pca = null, token = null, token_caduca = 0;

  function naaDisponible() {
    try {
      return !!(enOutlook && window.msal && msal.createNestablePublicClientApplication &&
        Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"));
    } catch (e) { return false; }
  }

  function guardarToken(r) {
    token = r.accessToken;
    token_caduca = r.expiresOn ? new Date(r.expiresOn).getTime() : Date.now() + 30 * 60000;
    return token;
  }

  // interactivo=false: intenta sin preguntar; si hace falta, lanza «interaccion».
  function obtenerToken(interactivo) {
    if (token && Date.now() < token_caduca - 120000) return Promise.resolve(token);
    var inicio = pca ? Promise.resolve(pca) : msal.createNestablePublicClientApplication({
      auth: { clientId: SP.clientId, authority: "https://login.microsoftonline.com/" + SP.tenantId }
    }).then(function (p) { pca = p; return p; });
    var req = { scopes: ALCANCES };
    return inicio.then(function (p) {
      return p.ssoSilent(req).then(guardarToken, function (err) {
        if (!interactivo) { var e = new Error("interaccion"); e.causa = err; throw e; }
        return p.acquireTokenPopup(req).then(guardarToken);
      });
    });
  }

  function graph(ruta) {
    return obtenerToken(false).then(function (t) {
      return fetch(ruta.indexOf("http") === 0 ? ruta : GRAPH + ruta, { headers: { Authorization: "Bearer " + t } });
    }).then(function (r) {
      if (r.ok) return r.json();
      var e = new Error("http " + r.status);
      e.status = r.status;
      throw e;
    });
  }

  function rutaCodificada(ruta) {
    return ruta.split("/").map(encodeURIComponent).join("/");
  }

  function desdeSharePoint() {
    var driveId;
    return graph("/sites/" + SP.host + ":" + SP.sitio + "?$select=id").then(function (site) {
      return graph("/sites/" + site.id + "/drive?$select=id");
    }).then(function (drive) {
      driveId = drive.id;
      return graph("/drives/" + driveId + "/root:/" + rutaCodificada(SP.carpeta) + ":/children?$top=999");
    }).then(function (raiz) {
      var lista = [];
      var esWord = function (it) { return it.file && /\.docx$/i.test(it.name) && it.name.indexOf("~$") !== 0; };
      var deArchivo = function (it, categoria) {
        return {
          titulo: it.name.replace(/\.docx$/i, ""),
          categoria: categoria,
          leer: function () {
            // Se pide un enlace de descarga nuevo cada vez (caduca al cabo de un rato).
            return graph("/drives/" + driveId + "/items/" + it.id).then(function (meta) {
              return fetch(meta["@microsoft.graph.downloadUrl"]);
            }).then(function (r) {
              if (!r.ok) throw new Error("descarga " + r.status);
              return r.arrayBuffer();
            });
          }
        };
      };
      raiz.value.filter(esWord).forEach(function (it) { lista.push(deArchivo(it, "General")); });
      var carpetas = raiz.value.filter(function (it) { return it.folder; });
      return Promise.all(carpetas.map(function (c) {
        return graph("/drives/" + driveId + "/items/" + c.id + "/children?$top=999").then(function (hijos) {
          hijos.value.filter(esWord).forEach(function (it) { lista.push(deArchivo(it, c.name)); });
        });
      })).then(function () { return lista; });
    });
  }

  function explicarError(e) {
    if (e && e.message === "interaccion") return null;
    if (e && (e.status === 401 || e.status === 403)) return "No tienes acceso a la carpeta de plantillas de SharePoint. Pide acceso a quien gestiona las plantillas.";
    if (e && e.status === 404) return "No se encuentra la carpeta «" + SP.carpeta + "» en SharePoint.";
    return "No se ha podido conectar con SharePoint (" + ((e && (e.errorCode || e.message)) || "error") + ").";
  }

  function cargarDeSharePoint(interactivo) {
    $("fuente").textContent = "Cargando plantillas de SharePoint…";
    $("zonaConectar").classList.add("oculto");
    var paso = interactivo ? obtenerToken(true) : Promise.resolve();
    return paso.then(desdeSharePoint).then(function (l) {
      cargar(l, "SharePoint · " + SP.carpeta);
    }, function (e) {
      var msg = explicarError(e);
      if (msg === null) {
        // Hace falta que la persona inicie sesión o dé su consentimiento: se pide con un clic.
        $("fuente").textContent = "";
        $("zonaConectar").classList.remove("oculto");
        return;
      }
      cargar([], "");
      $("fuente").innerHTML = "";
      var span = document.createElement("span");
      span.className = "error";
      span.textContent = msg;
      $("fuente").appendChild(span);
    });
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

    $("btnConectar").addEventListener("click", function () { cargarDeSharePoint(true); });
    $("btnActualizar").addEventListener("click", function () {
      if (SP.activo && naaDisponible()) cargarDeSharePoint(false);
    });

    if (SP.activo && naaDisponible()) {
      $("btnActualizar").classList.remove("oculto");
      cargarDeSharePoint(false);
    } else {
      cargar(desdeDemo(), window.PLANTILLAS_DEMO ? "demo incluida en el panel" : "");
      if (SP.activo && !window.PLANTILLAS_DEMO) {
        $("fuente").textContent = enOutlook
          ? "Esta versión de Outlook no permite conectar con SharePoint. Usa «Cargar carpeta…»."
          : "Fuera de Outlook no se conecta a SharePoint. Usa «Cargar carpeta…».";
      }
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
