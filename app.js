"use strict";
// THIEN AN AI (bản điện thoại) — UI, storage (IndexedDB), wiring of TACore + TATools.
const VERSION = "1.3.0";
const $ = (s, el = document) => el.querySelector(s);
const $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = MD.esc;
const { PROVIDERS } = TACore;

// ------------------------------------------------------------ storage
const DB = (() => {
  let dbp = null;
  const open = () => dbp || (dbp = new Promise((res, rej) => {
    const r = indexedDB.open("thienan-ai", 1);
    r.onupgradeneeded = () => {
      const db = r.result;
      db.createObjectStore("kv"); db.createObjectStore("convs", { keyPath: "id" }); db.createObjectStore("files", { keyPath: "id" });
    };
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  }));
  const tx = async (store, mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode); const s = t.objectStore(store);
      let out; const r = fn(s); if (r) r.onsuccess = () => { out = r.result; };
      t.oncomplete = () => res(out); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error || new Error("Lưu thất bại (bộ nhớ đầy?)"));
    });
  };
  return {
    get: (store, key) => tx(store, "readonly", s => s.get(key)),
    put: (store, val, key) => tx(store, "readwrite", s => key === undefined ? s.put(val) : s.put(val, key)),
    del: (store, key) => tx(store, "readwrite", s => s.delete(key)),
    all: (store) => tx(store, "readonly", s => s.getAll()),
    clear: (store) => tx(store, "readwrite", s => s.clear()),
  };
})();

const DEFAULTS = { provider_order: ["gemini", "groq", "openrouter"], models: {}, web_search: true, temperature: 0.6,
  max_steps: 25, user_name: "", disabled_skills: [] };
let settings = structuredClone(DEFAULTS), keys = {}, memory = [], convs = [];
let conv = null, running = null, pending = [];      // pending attachments [{id,name,size}]

const uid = () => (crypto.randomUUID ? crypto.randomUUID().replace(/-/g, "") : Date.now().toString(16) + Math.random().toString(16).slice(2));
async function saveSettings() { await DB.put("kv", settings, "settings"); }
async function saveKeys() { await DB.put("kv", keys, "keys"); }

const store = {
  async saveFile({ name, blob, conv: cid }) {
    const rec = { id: uid(), name, blob, size: blob.size, type: blob.type, conv: cid || "", created: Date.now() };
    await DB.put("files", rec); return rec;
  },
  getFile: (id) => DB.get("files", id),
  getMemory: async () => (await DB.get("kv", "memory")) || [],
  setMemory: async (m) => { memory = m; await DB.put("kv", m, "memory"); },
};

// ------------------------------------------------------------ libraries (loaded only when needed)
const LIBS = { jszip: ["vendor/jszip.min.js", "JSZip"], docx: ["vendor/docx.js", "docx"], exceljs: ["vendor/exceljs.min.js", "ExcelJS"],
  pptxgenjs: ["vendor/pptxgen.bundle.js", "PptxGenJS"] };
const libP = {};
function loadScript(src) {
  return new Promise((res, rej) => {
    const s = document.createElement("script"); s.src = src; s.onload = res;
    s.onerror = () => rej(new Error("Không tải được thư viện " + src + " (cần Internet lần đầu dùng)."));
    document.head.appendChild(s);
  });
}
function loadLib(name) {
  return libP[name] || (libP[name] = (async () => {
    if (name === "pptxgenjs") await loadLib("jszip");
    const [src, glob] = LIBS[name];
    if (!window[glob]) await loadScript(src);
    if (!window[glob]) throw new Error("Thư viện " + name + " không chạy được.");
    return window[glob];
  })().catch(e => { delete libP[name]; throw e; }));
}

// ------------------------------------------------------------ skills
const skills = {
  list: () => TASkills.index.filter(s => !settings.disabled_skills.includes(s.id)),
  files: (id) => TASkills.files[id] || {},
  prompt() { return skills.list().map(s => `- ${s.id}: ${s.description.replace(/\s+/g, " ").slice(0, 230)}`).join("\n"); },
};

// ------------------------------------------------------------ helpers
function toast(msg, ms = 3500) { const t = $("#toast"); t.textContent = msg; t.hidden = false; clearTimeout(toast._t); toast._t = setTimeout(() => t.hidden = true, ms); }
function show(id) { $(id).hidden = false; $("#app").classList.remove("menu"); }
const fmtSize = (n) => n > 1048576 ? (n / 1048576).toFixed(1) + " MB" : Math.max(1, Math.round(n / 1024)) + " KB";
const TOOL_LABEL = { update_plan: "📝 Lập kế hoạch", web_search: "🔎 Tìm Google", read_file: "📄 Đọc tệp", write_text_file: "💾 Lưu tệp",
  create_word: "📘 Tạo Word", create_excel: "📗 Tạo Excel", create_powerpoint: "📙 Tạo PowerPoint", load_skill: "🧩 Dùng skill",
  remember: "🧠 Ghi nhớ", forget: "🧹 Quên" };
function stepText(name, args) {
  const d = args.query || args.name || args.filename || args.fact || "";
  return (TOOL_LABEL[name] || "🔧 " + name) + (d && name !== "update_plan" ? ": " + String(d).slice(0, 80) : "");
}
function hasKey() { return Object.values(keys).some(Boolean); }
function renderBadge() {
  const b = $("#modelBadge");
  const p = settings.provider_order.find(x => keys[x]);
  if (!p) { b.textContent = "Chưa có khoá API"; b.className = "none"; return; }
  b.className = ""; b.textContent = PROVIDERS[p].name.split(" ")[0] + " · " + (settings.models[p] || "tự chọn");
}

// ------------------------------------------------------------ conversations
async function loadConvs() {
  convs = (await DB.all("convs")).map(c => ({ id: c.id, title: c.title, updated: c.updated })).sort((a, b) => b.updated - a.updated);
  renderConvList();
}
function renderConvList() {
  const f = $("#convFilter").value.trim().toLowerCase();
  $("#convList").innerHTML = convs.filter(c => !f || c.title.toLowerCase().includes(f)).map(c =>
    `<li class="${conv && conv.id === c.id ? "on" : ""}" data-id="${c.id}"><span>${esc(c.title)}</span><button class="ghost" data-del="${c.id}" aria-label="Xoá">✕</button></li>`).join("")
    || "<li class='empty' style='padding:8px'>Chưa có cuộc trò chuyện.</li>";
  $$("#convList li span").forEach(s => s.onclick = () => openConv(s.parentElement.dataset.id));
  $$("#convList [data-del]").forEach(b => b.onclick = async () => {
    if (!confirm("Xoá cuộc trò chuyện này?")) return;
    const c = await DB.get("convs", b.dataset.del);
    for (const f of [...(c?.files || []), ...(c?.made || [])]) await DB.del("files", f.id);
    await DB.del("convs", b.dataset.del);
    if (conv && conv.id === b.dataset.del) newChat();
    loadConvs();
  });
}
async function saveConv() { if (!conv) return; conv.updated = Date.now(); await DB.put("convs", conv); }
function newChat() {
  if (running) return toast("Đang chạy. Bấm ■ để dừng trước.");
  conv = null; pending = []; renderChips();
  $("#title").textContent = "Cuộc trò chuyện mới";
  $("#chat").innerHTML = `<div class="welcome"><h1>THIÊN AN AI</h1><p>Hỏi gì cũng được, hoặc giao việc: tìm thông tin, viết, tạo Word/Excel/PowerPoint, đọc tệp bạn gửi.</p>
    <div class="sugg">
      <button>Soạn thông báo họp phụ huynh cuối học kỳ I, xuất file Word</button>
      <button>Lập bảng Excel theo dõi chi tiêu tháng này, có cột tổng tự tính</button>
      <button>Tìm tin mới nhất về lịch nghỉ Tết Nguyên đán năm nay</button>
      <button>Làm 6 trang PowerPoint giới thiệu kỹ năng học tập hiệu quả</button>
    </div></div>`;
  $$(".sugg button").forEach(b => b.onclick = () => { $("#input").value = b.textContent; autoGrow(); $("#input").focus(); });
  renderConvList(); $("#app").classList.remove("menu");
}
async function openConv(id) {
  if (running) return toast("Đang chạy. Bấm ■ để dừng trước.");
  conv = await DB.get("convs", id);
  if (!conv) return newChat();
  pending = []; renderChips();
  $("#title").textContent = conv.title;
  renderConv(); renderConvList(); $("#app").classList.remove("menu");
}

// ------------------------------------------------------------ rendering
function fileCard(f) {
  return `<div class="file" data-fid="${f.id}"><div class="fn">📄 ${esc(f.name)}<small>${fmtSize(f.size || 0)}</small></div>
    <button data-fa="open">Mở</button><button data-fa="save">Tải về</button>${navigator.canShare ? `<button data-fa="share">Chia sẻ</button>` : ""}</div>`;
}
function planBox(steps, note) {
  return `<div class="plan"><b>Kế hoạch</b><ol>${steps.map(s => `<li class="${esc(s.status || "")}">${esc(s.title)}</li>`).join("")}</ol>${note ? `<small>${esc(note)}</small>` : ""}</div>`;
}
function renderConv() {
  const chat = $("#chat"); chat.innerHTML = "";
  if (!conv) return;
  const results = {};
  for (const m of conv.messages) if (m.role === "tool") results[m.tool_call_id] = m.content || "";
  let ai = null;
  const aiBlock = () => ai || (ai = Object.assign(document.createElement("div"), { className: "msg ai" }), chat.appendChild(ai), ai);
  for (const m of conv.messages) {
    if (m.role === "user") {
      ai = null;
      const d = document.createElement("div"); d.className = "msg user";
      const [txt, att] = splitAtt(m.content || "");
      d.innerHTML = `<div class="bubble">${esc(txt)}${att.length ? `<div class="kmsg">📎 ${att.map(esc).join(", ")}</div>` : ""}</div>`;
      chat.appendChild(d);
    } else if (m.role === "assistant") {
      const b = aiBlock();
      for (const tc of m.tool_calls || []) {
        if (tc.function.name === "update_plan") continue;
        let args = {}; try { args = JSON.parse(tc.function.arguments || "{}"); } catch (_) { }
        const r = results[tc.id];
        b.insertAdjacentHTML("beforeend", `<div class="step ${r == null ? "" : r.startsWith("LỖI") ? "bad" : "ok"}">${esc(stepText(tc.function.name, args))}</div>`);
      }
      if (m.content) b.insertAdjacentHTML("beforeend", `<div class="content">${MD.render(m.content)}</div>`);
    } else if (m.role === "ui") {
      const b = aiBlock();
      if (m.kind === "file") b.insertAdjacentHTML("beforeend", fileCard(m));
      else if (m.kind === "plan") b.insertAdjacentHTML("beforeend", planBox(m.steps, m.note));
      else if (m.kind === "error") b.insertAdjacentHTML("beforeend", `<div class="err">${esc(m.v)}</div>`);
    }
  }
  wireCards(chat);
  chat.scrollTop = chat.scrollHeight;
}
function splitAtt(content) {
  const m = content.match(/\n*\[Tệp đính kèm \(đọc bằng read_file\): ([^\]]*)\]\s*$/);
  return m ? [content.slice(0, m.index), m[1].split("; ")] : [content, []];
}
function wireCards(root) {
  $$("[data-fa]", root).forEach(b => b.onclick = () => fileAction(b.closest("[data-fid]").dataset.fid, b.dataset.fa));
  $$(".content .copy", root).forEach(b => b.onclick = () => { navigator.clipboard?.writeText(b.closest(".code").querySelector("code").textContent); toast("Đã chép"); });
}
async function fileAction(id, act) {
  const f = await DB.get("files", id);
  if (!f) return toast("Tệp không còn trên máy này.");
  const blob = f.blob;
  if (act === "share") {
    const file = new File([blob], f.name, { type: blob.type || "application/octet-stream" });
    if (navigator.canShare && navigator.canShare({ files: [file] })) {
      try { await navigator.share({ files: [file], title: f.name }); } catch (e) { if (e.name !== "AbortError") toast("Không chia sẻ được: " + e.message); }
      return;
    }
    act = "save";
  }
  const url = URL.createObjectURL(blob);
  if (act === "open") window.open(url, "_blank");
  else { const a = document.createElement("a"); a.href = url; a.download = f.name; document.body.appendChild(a); a.click(); a.remove(); }
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

// ------------------------------------------------------------ attachments
async function addFiles(list) {
  for (const f of list) {
    if (f.size > 25 * 1048576) { toast(`${f.name}: lớn hơn 25 MB`); continue; }
    const rec = await store.saveFile({ name: TATools.safeName(f.name), blob: f, conv: conv ? conv.id : "" });
    pending.push({ id: rec.id, name: rec.name, size: rec.size });
    if (/\.(pdf|doc|xls|ppt|jpe?g|png|heic)$/i.test(f.name)) toast(`${f.name}: bản điện thoại chưa đọc được loại tệp này (đọc được .docx .xlsx .pptx .txt .csv .md).`, 6000);
  }
  renderChips();
}
function renderChips() {
  $("#chips").innerHTML = pending.map((p, i) => `<span class="chip">📎 ${esc(p.name)}<button data-i="${i}">✕</button></span>`).join("");
  $$("#chips button").forEach(b => b.onclick = async () => { const [p] = pending.splice(+b.dataset.i, 1); await DB.del("files", p.id); renderChips(); });
}

// ------------------------------------------------------------ send / run
let wakeLock = null;
async function send(textArg) {
  const text = (textArg ?? $("#input").value).trim();
  if (running || (!text && !pending.length)) return;
  if (!hasKey()) { openSettings("keys"); return toast("Hãy dán ít nhất một khoá API (miễn phí)."); }
  if (!conv) {
    const t = (text || pending[0].name).replace(/\s+/g, " ");
    conv = { id: uid(), title: t.length > 60 ? t.slice(0, 60) + "…" : t, created: Date.now(), updated: Date.now(), messages: [], files: [], made: [] };
  }
  let content = text || "Hãy xem tệp đính kèm.";
  if (pending.length) {
    conv.files.push(...pending);
    content += "\n\n[Tệp đính kèm (đọc bằng read_file): " + pending.map(p => p.name).join("; ") + "]";
  }
  conv.messages.push({ role: "user", content, _t: Date.now() });
  pending = []; renderChips();
  $("#input").value = ""; autoGrow();
  $("#title").textContent = conv.title;
  await saveConv(); await loadConvs();
  renderConv();
  await runAgent();
}

async function runAgent() {
  const ctl = new AbortController(); running = ctl; const turnId = Date.now();
  $("#sendBtn").hidden = true; $("#stopBtn").hidden = false;
  try { wakeLock = await navigator.wakeLock?.request("screen"); } catch (_) { wakeLock = null; }
  const chat = $("#chat");
  const block = Object.assign(document.createElement("div"), { className: "msg ai" });
  chat.appendChild(block);
  let textDiv = null, raw = "", statusDiv = null, planDiv = null, planMsg = null, dots = document.createElement("div");
  dots.className = "dots"; dots.textContent = "Đang nghĩ…"; block.appendChild(dots);
  const steps = {};
  let frame = 0;
  const scroll = () => { if (chat.scrollHeight - chat.scrollTop - chat.clientHeight < 200) chat.scrollTop = chat.scrollHeight; };
  const add = (html) => { block.insertBefore(Object.assign(document.createElement("div"), { innerHTML: html }).firstElementChild || document.createElement("div"), dots); };
  const emit = (ev) => {
    if (ev.type === "text") {
      if (!textDiv) { textDiv = document.createElement("div"); textDiv.className = "content"; block.insertBefore(textDiv, dots); raw = ""; }
      raw += ev.v; dots.textContent = "Đang viết…";
      if (!frame) frame = requestAnimationFrame(() => { frame = 0; if (textDiv) textDiv.innerHTML = MD.render(raw); scroll(); });
    } else if (ev.type === "text_end") { textDiv = null; }
    else if (ev.type === "tool") {
      dots.textContent = "Đang làm…";
      if (ev.name !== "update_plan") { add(`<div class="step">${esc(stepText(ev.name, ev.args))}</div>`); steps[ev.id] = dots.previousElementSibling; }
    } else if (ev.type === "tool_result") { const s = steps[ev.id]; if (s) s.classList.add(ev.ok && !ev.v.startsWith("LỖI") ? "ok" : "bad"); }
    else if (ev.type === "plan") {
      if (!planMsg) { planMsg = { role: "ui", kind: "plan", _ui: true, _turn: turnId }; conv.messages.push(planMsg); planDiv = null; }
      planMsg.steps = ev.steps; planMsg.note = ev.note;
      const html = planBox(ev.steps, ev.note);
      if (planDiv) planDiv.outerHTML = html; else add(html);
      planDiv = [...block.querySelectorAll(".plan")].pop();
    } else if (ev.type === "file") {
      conv.messages.push({ role: "ui", kind: "file", _ui: true, id: ev.id, name: ev.name, size: ev.size });
      add(fileCard(ev)); wireCards(block);
    } else if (ev.type === "status") {
      if (!statusDiv) { statusDiv = document.createElement("div"); statusDiv.className = "status"; block.insertBefore(statusDiv, dots); }
      statusDiv.textContent = ev.v;
    } else if (ev.type === "error") {
      conv.messages.push({ role: "ui", kind: "error", _ui: true, v: ev.v });
      add(`<div class="err">${esc(ev.v)}</div>`);
    } else if (ev.type === "model") { $("#modelBadge").textContent = PROVIDERS[ev.provider].name.split(" ")[0] + " · " + ev.model; $("#modelBadge").className = ""; }
    else if (ev.type === "memory") { /* settings view reads memory on open */ }
    scroll();
  };
  const tools = TATools.create({ settings, keys, store, loadLib, skills, core: TACore });
  let saver = setInterval(() => saveConv().catch(() => { }), 8000);
  try {
    await TACore.runTurn(conv, {
      settings, keys, emit, signal: ctl.signal, memory, skillIndex: skills.prompt(), tools: tools.definitions(),
      runTool: (n, a, ctx) => tools.run(n, a, ctx),
      saveModel: (p, m) => { settings.models[p] = m; saveSettings(); },
    });
    if (ctl.signal.aborted) emit({ type: "status", v: "Đã dừng." });
  } catch (e) {
    if (!ctl.signal.aborted) emit({ type: "error", v: "Lỗi: " + (e && e.message || e) });
  } finally {
    clearInterval(saver);
    running = null; $("#sendBtn").hidden = false; $("#stopBtn").hidden = true;
    try { await wakeLock?.release(); } catch (_) { }
    dots.remove();
    await saveConv(); await loadConvs();
    renderConv(); renderBadge();
  }
}

// ------------------------------------------------------------ settings
function openSettings(tab) { show("#settings"); switchTab(tab || "keys"); renderSettings(); }
function switchTab(t) {
  $$("#settings .tabs button").forEach(b => b.classList.toggle("on", b.dataset.tab === t));
  $$("#settings .tabbody").forEach(b => b.hidden = b.id !== "tab-" + t);
}
function renderSettings() {
  const cards = $("#keyCards"); cards.innerHTML = "";
  for (const p of settings.provider_order) {
    const info = PROVIDERS[p], has = !!keys[p];
    const d = document.createElement("div"); d.className = "keycard";
    d.innerHTML = `<div class="kh"><b>${esc(info.name)}</b><span class="kstat ${has ? "ok" : ""}">${has ? "✔ Đã có khoá" : "Chưa có khoá"}</span></div>
      <div class="inline"><input type="password" autocomplete="off" placeholder="${has ? "Dán khoá mới để thay" : "Dán khoá API vào đây"}"><button class="primary" data-a="save">Lưu và kiểm tra</button>${has ? `<button data-a="del">Xoá</button>` : ""}</div>
      <div class="inline">${has ? `<select><option>${esc(settings.models[p] || "tự chọn")}</option></select><button data-a="load">Tải danh sách mô hình</button>` : `<a href="${info.keyUrl}" target="_blank" rel="noopener">Lấy khoá miễn phí ↗</a>`}</div>
      <div class="kmsg"></div>`;
    const inp = $("input", d), msg = $(".kmsg", d), sel = $("select", d);
    const fill = (models) => { sel.innerHTML = models.map(m => `<option ${m === settings.models[p] ? "selected" : ""}>${esc(m)}</option>`).join(""); };
    d.onclick = async (e) => {
      const a = e.target.dataset.a; if (!a) return;
      if (a === "save") {
        const k = inp.value.trim();
        if (!/^[\x21-\x7e]{16,300}$/.test(k)) { msg.className = "kmsg err"; msg.textContent = "Khoá có ký tự lạ hoặc quá ngắn. Hãy chép lại đúng khoá (không có dấu cách)."; return; }
        msg.className = "kmsg"; msg.textContent = "Đang kiểm tra khoá…";
        try {
          const models = await TACore.listModels(p, k);
          if (!models.length) throw new Error("Khoá đúng nhưng không có mô hình nào dùng được.");
          keys[p] = k; await saveKeys();
          if (!models.includes(settings.models[p])) settings.models[p] = TACore.pickDefault(p, models);
          await saveSettings(); renderSettings(); renderBadge();
          const m2 = $$(".keycard .kmsg")[settings.provider_order.indexOf(p)];
          m2.className = "kmsg ok"; m2.textContent = `✔ Đã kết nối. ${models.length} mô hình. Đang dùng: ${settings.models[p]}`;
        } catch (err) { msg.className = "kmsg err"; msg.textContent = "✘ " + err.message; }
      } else if (a === "del") {
        if (!confirm("Xoá khoá API của " + info.name + "?")) return;
        delete keys[p]; delete settings.models[p]; await saveKeys(); await saveSettings(); renderSettings(); renderBadge();
      } else if (a === "load") {
        msg.className = "kmsg"; msg.textContent = "Đang tải…";
        try { const models = await TACore.listModels(p, keys[p]); fill(models); msg.textContent = models.length + " mô hình."; }
        catch (err) { msg.className = "kmsg err"; msg.textContent = "✘ " + err.message; }
      }
    };
    if (sel) sel.onchange = async () => { settings.models[p] = sel.value; await saveSettings(); renderBadge(); msg.className = "kmsg ok"; msg.textContent = "Đã đổi sang " + sel.value; };
    cards.appendChild(d);
  }
  $("#userName").value = settings.user_name || "";
  $("#webSearch").checked = settings.web_search !== false;
  $("#maxSteps").value = settings.max_steps; $("#maxStepsVal").textContent = settings.max_steps;
  $("#temperature").value = settings.temperature; $("#tempVal").textContent = settings.temperature;
  $("#skillList").innerHTML = TASkills.index.map(k => `<label class="skill"><input type="checkbox" data-id="${esc(k.id)}" ${settings.disabled_skills.includes(k.id) ? "" : "checked"}>
    <div><b>${esc(k.id)}</b> <small>${esc(k.license)}</small><p>${esc(k.vi || k.description.slice(0, 220))}</p></div></label>`).join("");
  $$("#skillList input").forEach(c => c.onchange = async () => {
    const off = new Set(settings.disabled_skills); c.checked ? off.delete(c.dataset.id) : off.add(c.dataset.id);
    settings.disabled_skills = [...off]; await saveSettings();
  });
  renderMemory();
  $("#aboutBox").innerHTML = `<h3>THIÊN AN AI ${esc(VERSION)} · bản điện thoại</h3>
    <p>Trợ lý AI chạy trực tuyến qua Google Gemini, Groq, OpenRouter (có gói miễn phí). Chạy trong trình duyệt; cài lên màn hình chính để dùng như ứng dụng.</p>
    <p><b>Dữ liệu:</b> câu hỏi, nội dung tệp bạn nhờ AI đọc và những điều AI ghi nhớ được gửi tới dịch vụ AI bạn chọn. Lịch sử, tệp và khoá API chỉ lưu trên điện thoại này.</p>
    <p><b>Thành phần mã nguồn mở:</b> skills của Anthropic (anthropics/skills, Apache-2.0) và Jesse Vincent (obra/superpowers, MIT); docx (MIT), ExcelJS (MIT), PptxGenJS (MIT), JSZip (MIT). Toàn văn giấy phép: <a href="licenses.txt" target="_blank">licenses.txt</a>.</p>`;
}
function renderMemory() {
  $("#memList").innerHTML = memory.map((m, i) => `<li><span>${esc(m)}</span><button data-i="${i}">Xoá</button></li>`).join("") || "<li class='empty'>Chưa ghi nhớ điều gì.</li>";
  $$("#memList button").forEach(b => b.onclick = async () => { memory.splice(+b.dataset.i, 1); await store.setMemory(memory); renderMemory(); });
}
async function renderFiles() {
  const files = (await DB.all("files")).sort((a, b) => b.created - a.created);
  $("#fileList").innerHTML = files.map(f => `<li data-fid="${f.id}"><span>📄 ${esc(f.name)}<br><small class="kmsg">${fmtSize(f.size)} · ${new Date(f.created).toLocaleString("vi-VN")}</small></span>
    <button data-fa="open">Mở</button><button data-fa="save">Tải về</button>${navigator.canShare ? `<button data-fa="share">Chia sẻ</button>` : ""}<button data-fdel>Xoá</button></li>`).join("")
    || "<li class='empty'>Chưa có tệp nào.</li>";
  wireCards($("#fileList"));
  $$("#fileList [data-fdel]").forEach(b => b.onclick = async () => { await DB.del("files", b.closest("li").dataset.fid); renderFiles(); });
}

// ------------------------------------------------------------ backup
async function exportData() {
  const data = { app: "THIEN AN AI mobile", version: VERSION, exported: new Date().toISOString(), settings, memory, convs: await DB.all("convs") };
  const blob = new Blob([JSON.stringify(data)], { type: "application/json" });
  const a = document.createElement("a"); a.href = URL.createObjectURL(blob);
  a.download = `thienan-ai-sao-luu-${new Date().toISOString().slice(0, 10)}.json`; document.body.appendChild(a); a.click(); a.remove();
}
async function importData(file) {
  try {
    const d = JSON.parse(await file.text());
    if (d.app !== "THIEN AN AI mobile") throw new Error("Không phải tệp sao lưu của THIÊN AN AI điện thoại.");
    if (!confirm(`Khôi phục ${d.convs.length} cuộc trò chuyện và ${d.memory.length} điều ghi nhớ? (Các cuộc trò chuyện trùng sẽ bị ghi đè.)`)) return;
    for (const c of d.convs) await DB.put("convs", c);
    settings = Object.assign(structuredClone(DEFAULTS), d.settings || {}); await saveSettings();
    await store.setMemory(d.memory || []);
    await loadConvs(); renderSettings(); toast("Đã khôi phục.");
  } catch (e) { toast("Không khôi phục được: " + e.message, 6000); }
}

// ------------------------------------------------------------ wiring
function autoGrow() { const t = $("#input"); t.style.height = "auto"; t.style.height = Math.min(t.scrollHeight, window.innerHeight * 0.4) + "px"; }
function wire() {
  $("#newChat").onclick = newChat;
  $("#convFilter").oninput = renderConvList;
  $("#menuBtn").onclick = () => $("#app").classList.toggle("menu");
  $("#scrim").onclick = () => $("#app").classList.remove("menu");
  $("#openSettings").onclick = () => openSettings("keys");
  $("#modelBadge").onclick = () => openSettings("keys");
  $("#openHelp").onclick = () => show("#help");
  $("#openFiles").onclick = () => { show("#files"); renderFiles(); };
  $("#sendBtn").onclick = () => send();
  $("#stopBtn").onclick = () => running && running.abort();
  $("#attachBtn").onclick = () => $("#fileInput").click();
  $("#fileInput").onchange = (e) => { addFiles([...e.target.files]); e.target.value = ""; };
  const inp = $("#input");
  inp.oninput = autoGrow;
  inp.onkeydown = (e) => { if (e.key === "Enter" && !e.shiftKey && !e.isComposing && window.matchMedia("(pointer: fine)").matches) { e.preventDefault(); send(); } };
  $$("[data-close]").forEach(b => b.onclick = () => b.closest(".sheet").hidden = true);
  $$(".sheet").forEach(m => m.onclick = (e) => { if (e.target === m) m.hidden = true; });
  $$("#settings .tabs button").forEach(b => b.onclick = () => switchTab(b.dataset.tab));
  $$("[data-help]").forEach(a => a.onclick = (e) => { e.preventDefault(); $("#settings").hidden = true; show("#help"); });
  $("#userName").onchange = async (e) => { settings.user_name = e.target.value.slice(0, 60); await saveSettings(); };
  $("#webSearch").onchange = async (e) => { settings.web_search = e.target.checked; await saveSettings(); };
  $("#maxSteps").oninput = (e) => $("#maxStepsVal").textContent = e.target.value;
  $("#maxSteps").onchange = async (e) => { settings.max_steps = +e.target.value; await saveSettings(); };
  $("#temperature").oninput = (e) => $("#tempVal").textContent = e.target.value;
  $("#temperature").onchange = async (e) => { settings.temperature = +e.target.value; await saveSettings(); };
  $("#memAdd").onclick = async () => { const v = $("#memNew").value.trim().slice(0, 500); if (!v) return; memory.push(v); await store.setMemory(memory); $("#memNew").value = ""; renderMemory(); };
  $("#exportData").onclick = exportData;
  $("#importData").onclick = () => $("#importFile").click();
  $("#importFile").onchange = (e) => { if (e.target.files[0]) importData(e.target.files[0]); e.target.value = ""; };
  $("#wipeData").onclick = async () => {
    if (!confirm("Xoá TOÀN BỘ lịch sử, tệp, trí nhớ, cài đặt và khoá API trên máy này? Không lấy lại được.")) return;
    for (const s of ["kv", "convs", "files"]) await DB.clear(s);
    location.reload();
  };
}

async function init() {
  wire();
  settings = Object.assign(structuredClone(DEFAULTS), (await DB.get("kv", "settings")) || {});
  keys = (await DB.get("kv", "keys")) || {};
  memory = await store.getMemory();
  await loadConvs();
  renderBadge();
  newChat();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => { });
  if ("serviceWorker" in navigator && location.protocol === "https:" || location.hostname === "localhost" || location.hostname === "127.0.0.1") {
    navigator.serviceWorker?.register("sw.js").then(reg => {
      reg.addEventListener("updatefound", () => {
        const w = reg.installing;
        w && w.addEventListener("statechange", () => { if (w.state === "installed" && navigator.serviceWorker.controller) toast("Có bản THIÊN AN AI mới. Đóng và mở lại ứng dụng để dùng.", 8000); });
      });
    }).catch(() => { });
  }
  if (!hasKey()) setTimeout(() => openSettings("keys"), 300);
}
init().catch(e => { document.body.insertAdjacentHTML("beforeend", `<div class="err" style="position:fixed;top:10px;left:10px;right:10px">Không khởi động được: ${esc(String(e && e.message || e))}. Trình duyệt có thể đang ở chế độ ẩn danh (không lưu được dữ liệu).</div>`); });
