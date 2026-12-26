/* Shared helpers for the Records, Head to head and Year in review pages */
window.EG = {
  SEA: ["Winter", "Spring", "Summer", "Autumn"],
  esc: s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c])),
  num: n => Number(n).toLocaleString("en-GB"),
  fd: d => String(d).slice(8, 10) + "/" + String(d).slice(5, 7) + "/" + String(d).slice(2, 4),
  qkey: q => { const p = q.split(" "); return +p[1] * 4 + EG.SEA.indexOf(p[0]); },
  async state() {
    const api = (window.OOM_API_URL || "").trim(); if (!api) throw new Error("This page is not connected to the scores yet.");
    const r = await fetch(api.split("?")[0] + "?action=state&_=" + Date.now()), j = await r.json(); if (!j.ok) throw new Error(j.error || "No data"); return j;
  },
  async scores() {
    const u = (window.SCORES_API_URL || "").trim(); if (!u) return null;
    try { const j = await (await fetch(u.split("?")[0] + "?action=scores&_=" + Date.now())).json(); return j.ok ? j.rounds.map(r => ({ p: r[0], c: r[1], d: r[2], f: r[3], b: r[4], t: r[5] })) : null; } catch (e) { return null; }
  },
  header(title, sub, on) {
    const links = [["records.html", "Records"], ["h2h.html", "Head to head"], ["year.html", "Year in review"], ["score-centre.html", "Score Centre"], ["oom.html", "Order of Merit"], ["quarter.html", "This quarter"]];
    document.getElementById("hd").innerHTML = '<div class="hdr"><a href="index.html" aria-label="Sunday Golf Hub home"><img class="crest" src="assets/crest.webp" alt="Enville Golf Club crest"></a><div><p class="kick">Enville Golf Club</p><h1>' + title + '</h1><p class="sub">' + sub + '</p></div></div>' +
      '<nav class="pn">' + links.map(l => '<a href="' + l[0] + '"' + (l[0] == on ? ' class="on"' : "") + ">" + l[1] + "</a>").join("") + "</nav>";
    document.title = title + " · Enville Golf Club";
  },
  spark(vals, w, h) {
    w = w || 120; h = h || 30; if (!vals.length) return "";
    const mn = Math.min(...vals) - 1, mx = Math.max(...vals) + 1, x = i => vals.length == 1 ? w / 2 : 4 + i * (w - 8) / (vals.length - 1), y = v => h - 4 - (v - mn) / (mx - mn) * (h - 8);
    const pts = vals.map((v, i) => x(i).toFixed(1) + "," + y(v).toFixed(1)).join(" ");
    return '<svg width="' + w + '" height="' + h + '" viewBox="0 0 ' + w + " " + h + '" aria-hidden="true"><polyline points="' + pts + '" fill="none" stroke="#d9b44a" stroke-width="2.2" stroke-linejoin="round" stroke-linecap="round"/><circle cx="' + x(vals.length - 1).toFixed(1) + '" cy="' + y(vals[vals.length - 1]).toFixed(1) + '" r="3.6" fill="#f2d98a"/></svg>';
  },
  ranked(obj, n) { return Object.keys(obj).map(k => ({ k, v: obj[k] })).sort((a, b) => b.v - a.v || a.k.localeCompare(b.k)).slice(0, n || 5); },
  list(rows) { return '<ul class="rec">' + rows.map((r, i) => '<li><span class="pos">' + (i + 1) + '</span><span class="nm">' + EG.esc(r.k) + (r.note ? "<small>" + EG.esc(r.note) + "</small>" : "") + '</span><span class="v">' + r.v + "</span></li>").join("") + "</ul>"; },
  card(t, sub, body) { return '<div class="card"><h2>' + t + "</h2>" + (sub ? '<p class="sub">' + sub + "</p>" : "") + body + "</div>"; },
  fail(msg) { document.getElementById("app").innerHTML = '<div class="card"><p class="mute">' + EG.esc(msg) + "</p></div>"; },
  head: '<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><link href="https://fonts.googleapis.com/css2?family=Cinzel:wght@500;700&family=Karla:wght@400;600;700&display=swap" rel="stylesheet"><link rel="stylesheet" href="assets/site.css">'
};
