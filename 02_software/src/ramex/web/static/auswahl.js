/* Auswahlliste für Eingabefelder mit Vorschlägen (Teilenummer, Maße …).
   Ersetzt das <datalist> des Browsers, das auf iPhone/iPad und in Safari kaum bedienbar ist:
   Antippen zeigt alle Vorschläge, Tippen filtert (Teilenummer und Beschreibung), Antippen übernimmt.
   Tastatur: ↑/↓ wählen, Enter übernehmen, Esc schließen. Freie Eingabe bleibt möglich. */
(function () {
  "use strict";
  var MAX = 60;

  function optionen(liste) {
    return Array.prototype.map.call(liste.querySelectorAll("option"), function (o) {
      var text = (o.textContent || "").trim();
      return { wert: o.value, text: text && text !== o.value ? text : "" };
    });
  }

  function einrichten(feld) {
    var liste = document.getElementById(feld.getAttribute("list"));
    if (!liste) return;
    feld.removeAttribute("list");                 // Browser-Liste aus, eigene an
    feld.setAttribute("autocomplete", "off");
    feld.setAttribute("role", "combobox");
    feld.setAttribute("aria-autocomplete", "list");
    feld.setAttribute("aria-expanded", "false");
    var alle = optionen(liste);
    var box = document.createElement("ul");
    box.className = "auswahl-liste";
    box.setAttribute("role", "listbox");
    box.hidden = true;
    feld.parentNode.classList.add("auswahl-rahmen");
    feld.parentNode.appendChild(box);
    var aktiv = -1, treffer = [];

    function zeigen() {
      var q = feld.value.trim().toLowerCase().replace(/\s+/g, "");
      treffer = alle.filter(function (o) {
        if (!q) return true;
        return (o.wert + " " + o.text).toLowerCase().replace(/\s+/g, "").indexOf(q) >= 0;
      });
      var genau = treffer.length === 1 && treffer[0].wert.toLowerCase() === feld.value.trim().toLowerCase();
      box.innerHTML = "";
      aktiv = -1;
      if (!treffer.length || genau) { schliessen(); return; }
      treffer.slice(0, MAX).forEach(function (o, i) {
        var li = document.createElement("li");
        li.setAttribute("role", "option");
        li.dataset.i = i;
        var b = document.createElement("b"); b.textContent = o.wert; li.appendChild(b);
        if (o.text) { var s = document.createElement("span"); s.textContent = o.text; li.appendChild(s); }
        box.appendChild(li);
      });
      if (treffer.length > MAX) {
        var mehr = document.createElement("li");
        mehr.className = "auswahl-mehr";
        mehr.textContent = (treffer.length - MAX) + " weitere – weiter tippen zum Eingrenzen";
        box.appendChild(mehr);
      }
      box.hidden = false;
      feld.setAttribute("aria-expanded", "true");
    }
    function schliessen() { box.hidden = true; feld.setAttribute("aria-expanded", "false"); aktiv = -1; }
    function markieren(i) {
      var el = box.querySelectorAll("li[role=option]");
      if (!el.length) return;
      aktiv = (i + el.length) % el.length;
      el.forEach(function (x, j) { x.classList.toggle("aktiv", j === aktiv); });
      el[aktiv].scrollIntoView({ block: "nearest" });
    }
    function uebernehmen(i) {
      var o = treffer[i];
      if (!o) return;
      feld.value = o.wert;
      schliessen();
      feld.dispatchEvent(new Event("input", { bubbles: true }));
      feld.dispatchEvent(new Event("change", { bubbles: true }));
    }

    feld.addEventListener("focus", zeigen);
    feld.addEventListener("input", zeigen);
    feld.addEventListener("blur", function () { setTimeout(schliessen, 150); });
    feld.addEventListener("keydown", function (e) {
      if (box.hidden && (e.key === "ArrowDown" || e.key === "ArrowUp")) { zeigen(); }
      if (e.key === "ArrowDown") { e.preventDefault(); markieren(aktiv + 1); }
      else if (e.key === "ArrowUp") { e.preventDefault(); markieren(aktiv - 1); }
      else if (e.key === "Enter" && !box.hidden && aktiv >= 0) { e.preventDefault(); uebernehmen(aktiv); }
      else if (e.key === "Escape") { schliessen(); }
    });
    // pointerdown statt click: sonst verliert das Feld vorher den Fokus und die Liste schließt
    box.addEventListener("pointerdown", function (e) {
      var li = e.target.closest("li[role=option]");
      if (!li) return;
      e.preventDefault();
      uebernehmen(+li.dataset.i);
    });
  }

  function alleEinrichten() {
    document.querySelectorAll("input[list]").forEach(einrichten);
  }
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", alleEinrichten);
  else alleEinrichten();
})();
