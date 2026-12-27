/* LUROI Conference verbatim source — search and lazy PDF previews. Relative paths only. */
(function () {
  "use strict";
  var input = document.getElementById("q");
  var out = document.getElementById("results");
  var status = document.getElementById("search-status");
  var docs = null, loading = null;

  function load() {
    if (docs) return Promise.resolve(docs);
    if (!loading) {
      status.textContent = "Loading search index…";
      loading = fetch("./search-index.json").then(function (r) { return r.json(); }).then(function (d) { docs = d; status.textContent = ""; return d; })
        .catch(function () { status.textContent = "Search index could not be loaded."; return []; });
    }
    return loading;
  }
  function esc(s) { return s.replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  function rx(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }

  function run() {
    var q = input.value.trim();
    out.innerHTML = "";
    if (q.length < 2) { status.textContent = q ? "Type at least 2 characters." : ""; return; }
    load().then(function (list) {
      var terms = q.toLowerCase().split(/\s+/).filter(Boolean);
      var phrase = q.toLowerCase();
      var hits = [];
      list.forEach(function (d) {
        var low = d.text.toLowerCase();
        var counts = terms.map(function (t) { var n = 0, i = 0; while ((i = low.indexOf(t, i)) !== -1) { n++; i += t.length; } return n; });
        if (counts.some(function (n) { return n === 0; })) return;
        var total = counts.reduce(function (a, b) { return a + b; }, 0);
        var pcount = 0, i = 0; while ((i = low.indexOf(phrase, i)) !== -1) { pcount++; i += phrase.length; }
        hits.push({ d: d, score: total + pcount * 5, total: total, low: low });
      });
      hits.sort(function (a, b) { return b.score - a.score; });
      status.textContent = hits.length ? hits.length + " document(s) match “" + q + "”" : "No matches for “" + q + "”.";
      hits.slice(0, 40).forEach(function (h) {
        var li = document.createElement("li");
        var pos = h.low.indexOf(phrase); if (pos < 0) pos = h.low.indexOf(terms[0]);
        var start = Math.max(0, pos - 140), end = Math.min(h.d.text.length, pos + 260);
        var snip = (start > 0 ? "…" : "") + h.d.text.slice(start, end).replace(/\s+/g, " ") + (end < h.d.text.length ? "…" : "");
        var safe = esc(snip);
        terms.forEach(function (t) { safe = safe.replace(new RegExp(esc(t).replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi"), function (mm) { return "<mark>" + mm + "</mark>"; }); });
        li.innerHTML = '<a href="' + h.d.href + '"><strong>' + esc(h.d.title) + '</strong></a> <span class="muted">(' + h.total + ' hit(s)) · <a href="' + h.d.raw + '">raw file</a></span><div class="snip">' + safe + '</div>';
        out.appendChild(li);
      });
    });
  }
  if (input) {
    var timer = null;
    input.addEventListener("input", function () { clearTimeout(timer); timer = setTimeout(run, 180); });
    input.addEventListener("focus", load);
    var params = new URLSearchParams(location.search);
    if (params.get("q")) { input.value = params.get("q"); run(); }
  }
  // Load PDF previews only when their panel is opened.
  document.querySelectorAll("details.pdfv").forEach(function (d) {
    d.addEventListener("toggle", function () {
      var f = d.querySelector("iframe[data-src]");
      if (d.open && f) { f.src = f.getAttribute("data-src"); f.removeAttribute("data-src"); }
    });
  });
  // When a search result points at an exhibit or transcript, make sure enclosing details are open.
  function openTarget() {
    var el = location.hash && document.getElementById(decodeURIComponent(location.hash.slice(1)));
    while (el) { if (el.tagName === "DETAILS") el.open = true; el = el.parentElement; }
  }
  window.addEventListener("hashchange", openTarget);
})();
