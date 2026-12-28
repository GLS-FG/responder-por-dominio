/* Lógica pura: separa destinatarios por dominio */
function dominioDe(r) {
  var e = (r.emailAddress || "").toLowerCase();
  var i = e.lastIndexOf("@");
  return i < 0 ? "(sin dominio)" : e.slice(i + 1);
}
function filtrar(lista, elegidos) {
  var quedan = [], salen = [];
  lista.forEach(function (r) {
    (elegidos.indexOf(dominioDe(r)) >= 0 ? quedan : salen).push(r);
  });
  return { quedan: quedan, salen: salen };
}
if (typeof module !== "undefined") module.exports = { dominioDe: dominioDe, filtrar: filtrar };
