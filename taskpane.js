var CAMPOS = [["to", "Para"], ["cc", "CC"], ["bcc", "CCO"]];
var actual = null, respaldo = null;
var $ = function (id) { return document.getElementById(id); };

Office.onReady(function () {
  $("aplicar").onclick = aplicar;
  $("deshacer").onclick = deshacer;
  $("leer").onclick = cargar;
  cargar();
});

function leerCampo(c) {
  return new Promise(function (ok, mal) {
    Office.context.mailbox.item[c].getAsync(function (r) {
      r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : mal(r.error);
    });
  });
}
function escribirCampo(c, lista) {
  var datos = lista.map(function (r) {
    return { displayName: r.displayName, emailAddress: r.emailAddress };
  });
  return new Promise(function (ok, mal) {
    Office.context.mailbox.item[c].setAsync(datos, function (r) {
      r.status === Office.AsyncResultStatus.Succeeded ? ok() : mal(r.error);
    });
  });
}
function leerTodo() {
  return Promise.all(CAMPOS.map(function (c) { return leerCampo(c[0]); }));
}
function avisar(t) { $("estado").textContent = t; }
function error(e) { avisar("Error: " + (e && e.message ? e.message : e) + ". Revisa los destinatarios antes de enviar."); }

function cargar() {
  leerTodo().then(function (listas) {
    actual = listas;
    var cuenta = {};
    listas.forEach(function (l) {
      l.forEach(function (r) { var d = dominioDe(r); cuenta[d] = (cuenta[d] || 0) + 1; });
    });
    var caja = $("dominios");
    caja.textContent = "";
    Object.keys(cuenta).sort().forEach(function (d) {
      var et = document.createElement("label");
      var ch = document.createElement("input");
      ch.type = "checkbox"; ch.value = d; ch.onchange = vistaPrevia;
      et.appendChild(ch);
      et.appendChild(document.createTextNode(" " + d + " (" + cuenta[d] + ")"));
      caja.appendChild(et);
    });
    vistaPrevia();
    avisar(Object.keys(cuenta).length ? "" : "No hay destinatarios. Usa Responder a todos y pulsa Volver a leer.");
  }).catch(error);
}
function elegidos() {
  return Array.prototype.map.call(document.querySelectorAll("#dominios input:checked"), function (x) { return x.value; });
}
function vistaPrevia() {
  var sel = elegidos(), ul = $("salen");
  ul.textContent = "";
  $("aplicar").disabled = !sel.length;
  if (!sel.length) return;
  actual.forEach(function (l, i) {
    filtrar(l, sel).salen.forEach(function (r) {
      var li = document.createElement("li");
      li.textContent = CAMPOS[i][1] + ": " + r.emailAddress;
      ul.appendChild(li);
    });
  });
}
function aplicar() {
  var sel = elegidos();
  $("aplicar").disabled = true;
  // Se vuelve a leer por si el borrador cambió después de abrir el panel
  leerTodo().then(function (listas) {
    var res = listas.map(function (l) { return filtrar(l, sel); });
    if (res.some(function (x) { return x.salen.length && x.quedan.length > 100; })) {
      throw new Error("un campo quedaría con más de 100 direcciones y Outlook no lo permite; no se cambió nada");
    }
    respaldo = listas;
    $("deshacer").disabled = false;
    var quitados = 0, cadena = Promise.resolve();
    res.forEach(function (x, i) {
      if (!x.salen.length) return;
      quitados += x.salen.length;
      cadena = cadena.then(function () { return escribirCampo(CAMPOS[i][0], x.quedan); });
    });
    return cadena.then(function () {
      cargar();
      setTimeout(function () { avisar("Se quitaron " + quitados + " destinatarios. Revisa antes de enviar."); }, 500);
    });
  }).catch(error);
}
function deshacer() {
  var cadena = Promise.resolve();
  respaldo.forEach(function (l, i) {
    if (l.length <= 100) cadena = cadena.then(function () { return escribirCampo(CAMPOS[i][0], l); });
  });
  cadena.then(function () {
    var incompleto = respaldo.some(function (l) { return l.length > 100; });
    $("deshacer").disabled = true;
    cargar();
    if (incompleto) setTimeout(function () { avisar("No se pudo restaurar un campo con más de 100 direcciones. Descarta el borrador."); }, 500);
  }).catch(error);
}
