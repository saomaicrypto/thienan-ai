// Small, safe Markdown renderer: everything is HTML-escaped first,
// links are limited to http(s). No raw HTML from the model is rendered.
(function () {
  function esc(s) {
    return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  }
  function inline(s) {
    // protect code spans
    const codes = [];
    s = s.replace(/`([^`]+)`/g, (m, c) => { codes.push(c); return "\u0000" + (codes.length - 1) + "\u0000"; });
    s = esc(s);
    s = s.replace(/\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g, (m, t, u) =>
      `<a href="${u}" target="_blank" rel="noopener noreferrer">${t}</a>`);
    s = s.replace(/(^|[\s(])(https?:\/\/[^\s<)]+[^\s<).,;:!?])/g, (m, p, u) =>
      `${p}<a href="${u}" target="_blank" rel="noopener noreferrer">${u}</a>`);
    s = s.replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>");
    s = s.replace(/(^|[^*\w])\*([^*\s][^*]*?)\*(?!\w)/g, "$1<i>$2</i>");
    s = s.replace(/~~([^~]+)~~/g, "<s>$1</s>");
    s = s.replace(/\u0000(\d+)\u0000/g, (m, i) => `<code>${esc(codes[+i])}</code>`);
    return s;
  }
  function render(md) {
    const lines = (md || "").replace(/\r\n/g, "\n").split("\n");
    let out = [], i = 0;
    while (i < lines.length) {
      const ln = lines[i], t = ln.trim();
      if (!t) { i++; continue; }
      if (t.startsWith("```")) {
        const lang = t.slice(3).trim(); const buf = []; i++;
        while (i < lines.length && !lines[i].trim().startsWith("```")) { buf.push(lines[i]); i++; }
        i++;
        out.push(`<div class="code"><div class="codehead"><span>${esc(lang)}</span><button class="copy">Chép</button></div><pre><code>${esc(buf.join("\n"))}</code></pre></div>`);
        continue;
      }
      let m = t.match(/^(#{1,6})\s+(.*)$/);
      if (m) { const l = Math.min(m[1].length + 1, 6); out.push(`<h${l}>${inline(m[2])}</h${l}>`); i++; continue; }
      if (/^(-{3,}|\*{3,}|_{3,})$/.test(t)) { out.push("<hr>"); i++; continue; }
      if (t.startsWith("|")) {
        const rows = [];
        while (i < lines.length && lines[i].trim().startsWith("|")) {
          const cells = lines[i].trim().replace(/^\||\|$/g, "").split("|").map(c => c.trim());
          if (!cells.every(c => /^:?-{2,}:?$/.test(c) || c === "")) rows.push(cells);
          i++;
        }
        if (rows.length) {
          let h = "<div class='tablewrap'><table><thead><tr>" + rows[0].map(c => `<th>${inline(c)}</th>`).join("") + "</tr></thead><tbody>";
          for (const r of rows.slice(1)) h += "<tr>" + r.map(c => `<td>${inline(c)}</td>`).join("") + "</tr>";
          out.push(h + "</tbody></table></div>");
        }
        continue;
      }
      if (/^([-*+]|\d+[.)])\s+/.test(t)) {
        const ordered = /^\d+[.)]/.test(t);
        const items = [];
        while (i < lines.length && /^\s*([-*+]|\d+[.)])\s+/.test(lines[i])) {
          const ind = lines[i].length - lines[i].trimStart().length;
          let text = lines[i].replace(/^\s*([-*+]|\d+[.)])\s+/, "");
          i++;
          while (i < lines.length && lines[i].trim() && /^\s{2,}/.test(lines[i]) && !/^\s*([-*+]|\d+[.)])\s+/.test(lines[i])) {
            text += " " + lines[i].trim(); i++;
          }
          items.push(`<li style="margin-left:${Math.floor(ind / 2) * 1.2}em">${inline(text)}</li>`);
        }
        out.push(`<${ordered ? "ol" : "ul"}>${items.join("")}</${ordered ? "ol" : "ul"}>`);
        continue;
      }
      if (t.startsWith(">")) {
        const buf = [];
        while (i < lines.length && lines[i].trim().startsWith(">")) { buf.push(lines[i].trim().slice(1).trim()); i++; }
        out.push(`<blockquote>${inline(buf.join(" "))}</blockquote>`);
        continue;
      }
      const buf = [t]; i++;
      while (i < lines.length && lines[i].trim() && !/^(#{1,6}\s|```|\||[-*+]\s|\d+[.)]\s|>)/.test(lines[i].trim())) {
        buf.push(lines[i].trim()); i++;
      }
      out.push(`<p>${buf.map(inline).join("<br>")}</p>`);
    }
    return out.join("\n");
  }
  window.MD = { render, esc };
})();
