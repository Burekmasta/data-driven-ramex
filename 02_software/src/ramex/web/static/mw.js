/* Messwerte: Spaltenwahl je Messtabelle und Diagramm groß im Dialog (Probe und Auftrag) */
(function () {
  // Klick (oder Enter) auf ein Diagramm: groß im Dialog anzeigen
  var dlg = document.getElementById("mw-dialog");
  function oeffnen(fig) {
    var tpl = fig.querySelector("template.mw-gross");
    if (!tpl || !dlg) return;
    var ziel = dlg.querySelector(".mw-dialog-inhalt");
    ziel.innerHTML = ""; ziel.appendChild(tpl.content.cloneNode(true));
    dlg.showModal();
  }
  document.querySelectorAll(".mw-figur").forEach(function (fig) {
    fig.addEventListener("click", function () { oeffnen(fig); });
    fig.addEventListener("keydown", function (ev) { if (ev.key === "Enter" || ev.key === " ") { ev.preventDefault(); oeffnen(fig); } });
  });
  if (dlg) {
    dlg.querySelector(".mw-zu").addEventListener("click", function () { dlg.close(); });
    dlg.addEventListener("click", function (ev) { if (ev.target === dlg) dlg.close(); });   // Klick daneben
  }
})();
(function () {
  // Spaltenwahl je Messtabelle: blendet Diagramm und Tabellenspalte aus; bleibt im Browser gespeichert
  function schluessel(blk) { return "ramex.messwerte.aus." + blk.dataset.tabelle; }
  function lesen(blk) { try { return JSON.parse(localStorage.getItem(schluessel(blk)) || "[]"); } catch (e) { return []; } }
  function anwenden(blk) {
    var aus = lesen(blk);
    blk.querySelectorAll("[data-wahl]").forEach(function (b) { b.setAttribute("aria-pressed", aus.indexOf(b.dataset.wahl) < 0 ? "true" : "false"); });
    blk.querySelectorAll("[data-sp]").forEach(function (el) { el.classList.toggle("mw-weg", aus.indexOf(el.dataset.sp) >= 0); });
  }
  document.querySelectorAll(".mw-block").forEach(function (blk) {
    anwenden(blk);
    blk.addEventListener("click", function (ev) {
      var b = ev.target.closest("[data-wahl], [data-alle]");
      if (!b) return;
      var aus = lesen(blk);
      if (b.hasAttribute("data-alle")) aus = [];
      else { var i = aus.indexOf(b.dataset.wahl); if (i >= 0) aus.splice(i, 1); else aus.push(b.dataset.wahl); }
      try { localStorage.setItem(schluessel(blk), JSON.stringify(aus)); } catch (e) {}
      anwenden(blk);
    });
  });
})();
