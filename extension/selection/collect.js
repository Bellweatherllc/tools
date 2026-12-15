/* +Selection: reads the shop page the designer has open and returns the product (what Gather's Auto Fill reads).
   A copy of gxCollectSrc in selections/design.html: change both together (the Selections tests check they match).
   Runs in the shop page only when the designer clicks +Selection or presses its shortcut; it sends nothing anywhere itself. */
function gxCollectSrc() {
  var d = document, L = location.href;
  var abs = function (u) { try { return new URL(u, L).href; } catch (e) { return ""; } }, q = function (x) { return String(x).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;"); };
  var h = ["<title>" + q(d.title) + "</title>"], seen = {}, n = 0;
  d.querySelectorAll("meta[content]").forEach(function (m) { var k = m.getAttribute("property") || m.getAttribute("name") || m.getAttribute("itemprop"); if (k && h.length < 300) h.push('<meta property="' + q(k) + '" content="' + q(String(m.content).slice(0, 2000)) + '">'); });
  d.querySelectorAll('script[type="application/ld+json"]').forEach(function (x) { var t = x.textContent; if (t.length < 300000) h.push('<script type="application/ld+json">' + t.replace(/<\/script/gi, "<\\/script") + "</scr" + "ipt>"); });
  var im = [].slice.call(d.images).map(function (i) { var r = i.getBoundingClientRect(), W = Math.max(r.width, i.naturalWidth || 0, +i.getAttribute("width") || 0), H = Math.max(r.height, i.naturalHeight || 0, +i.getAttribute("height") || 0);   // not loaded yet (lazy) still counts
      return { u: abs(i.getAttribute("data-src") && !/^data:/.test(i.getAttribute("data-src")) && /^data:|^$/.test(i.currentSrc || i.src || "") ? i.getAttribute("data-src") : (i.currentSrc || i.src)), a: W * H, w: W, h: H, alt: i.alt || "" }; })
    .filter(function (x) { return /^https?:/.test(x.u) && x.w >= 120 && x.h >= 120; }).sort(function (a, b) { return b.a - a.a; }).slice(0, 16);
  im.forEach(function (x) { h.push('<img src="' + q(x.u) + '" alt="' + q(x.alt.slice(0, 100)) + '">'); });
  d.querySelectorAll("a[href]").forEach(function (a) { var u = abs(a.getAttribute("href")), t = (a.textContent || "").replace(/\s+/g, " ").trim().slice(0, 120); if (!/^https?:/.test(u) || seen[u] || n > 400) return; seen[u] = 1; n++; h.push('<a href="' + q(u) + '">' + q(t) + "</a>"); });
  var sc = ""; d.querySelectorAll("script:not([src])").forEach(function (x) { if (sc.length < 4e6) sc += x.textContent + "\n"; });
  (sc.replace(/\\u002[fF]/g, "/").replace(/\\\//g, "/").match(/https?:\/\/[^"'\s<>\\]+?\.pdf(?:\?[^"'\s<>\\]*)?/gi) || []).slice(0, 30).forEach(function (u) { if (!seen[u]) { seen[u] = 1; h.push(u); } });
  var tx = [], len = 0, tw = d.createTreeWalker(d.body, NodeFilter.SHOW_TEXT, { acceptNode: function (t) { var p = t.parentNode && t.parentNode.nodeName; return /^(SCRIPT|STYLE|NOSCRIPT|SVG|TEMPLATE)$/.test(p) ? 2 : 1; } }), t;   // hidden tabs too (specifications)
  while ((t = tw.nextNode()) && len < 150000) { var v = t.nodeValue.replace(/\s+/g, " ").trim(); if (v) { tx.push(v); len += v.length + 1; } }
  var p = { v: 1, url: L, title: d.title, image: im[0] ? im[0].u : "", html: h.join("\n").slice(0, 500000), text: tx.join("\n") };
  var s = JSON.stringify(p); if (s.length > 900000) { p.text = p.text.slice(0, Math.max(20000, p.text.length - (s.length - 900000))); }
  return p;
}
