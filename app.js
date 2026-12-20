(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const F = window.ExamFormatter;
  const KIND = { section: "大題", question: "題目", sub: "小題", option: "選項", text: "文字", empty: "空行" };
  const STORE = "examFormat.settings.v1";

  let fileBuf = null;
  let fileName = "";
  let lastUrl = null;
  let layout = "B4-land-2";

  // ---- 版面選項 ----
  const layoutsEl = $("layouts");
  Object.entries(F.LAYOUTS).forEach(([key, L]) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "layout";
    b.dataset.key = key;
    const w = L.landscape ? 54 : 40, h = L.landscape ? 40 : 54;
    b.innerHTML = `<div class="sheet" style="width:${w}px;height:${h}px">${"<i></i>".repeat(L.cols)}</div>${L.label}`;
    b.addEventListener("click", () => { layout = key; markLayout(); save(); });
    layoutsEl.appendChild(b);
  });
  function markLayout() {
    layoutsEl.querySelectorAll(".layout").forEach((b) => b.classList.toggle("on", b.dataset.key === layout));
  }

  // ---- 記住上次的設定 ----
  const FIELDS = ["titleSize", "bodySize", "cjkFont", "lineSpacing", "margin", "fixIndent", "colLine",
    "pageNumbers", "addHeader", "nameLine", "h_school", "h_year", "h_term", "h_exam", "h_grade",
    "h_subject", "h_teacher", "h_time"];
  function save() {
    const s = { layout };
    FIELDS.forEach((k) => { const el = $(k); s[k] = el.type === "checkbox" ? el.checked : el.value; });
    try { localStorage.setItem(STORE, JSON.stringify(s)); } catch (e) { /* 無痕模式 */ }
  }
  function restore() {
    let s = null;
    try { s = JSON.parse(localStorage.getItem(STORE) || "null"); } catch (e) { s = null; }
    if (s) {
      if (s.layout && F.LAYOUTS[s.layout]) layout = s.layout;
      FIELDS.forEach((k) => {
        const el = $(k);
        if (!(k in s)) return;
        if (el.type === "checkbox") el.checked = !!s[k]; else el.value = s[k];
      });
    }
    markLayout();
    $("headerForm").classList.toggle("off", !$("addHeader").checked);
  }
  FIELDS.forEach((k) => $(k).addEventListener("change", save));
  $("addHeader").addEventListener("change", () => $("headerForm").classList.toggle("off", !$("addHeader").checked));
  restore();

  // ---- 選檔 ----
  const drop = $("drop");
  $("file").addEventListener("change", (e) => e.target.files[0] && pick(e.target.files[0]));
  ["dragenter", "dragover"].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.add("over"); }));
  ["dragleave", "drop"].forEach((t) => drop.addEventListener(t, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
  drop.addEventListener("drop", (e) => e.dataTransfer.files[0] && pick(e.dataTransfer.files[0]));

  function status(msg, cls) {
    const el = $("status");
    el.textContent = msg;
    el.className = "status" + (cls ? " " + cls : "");
  }

  async function pick(file) {
    $("download").hidden = true;
    $("previewCard").hidden = true;
    if (/\.doc$/i.test(file.name)) {
      status("這是舊的 .doc 檔：請先用 Word 打開，「另存新檔」選「Word 文件 (*.docx)」再上傳。", "err");
      return;
    }
    fileName = file.name.replace(/\.docx$/i, "");
    $("dropText").textContent = "已選擇：" + file.name;
    try {
      fileBuf = await file.arrayBuffer();
      const a = await F.analyze(fileBuf);
      showAnalysis(a);
      $("run").disabled = false;
      status("已讀取考卷，確認設定後按「校正並產生 Word」。");
    } catch (err) {
      fileBuf = null;
      $("run").disabled = true;
      $("analysis").hidden = true;
      status(err.message || String(err), "err");
    }
  }

  function esc(s) {
    return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  }

  function showAnalysis(a) {
    const c = a.counts;
    const box = $("analysis");
    const stats = [
      `大題 ${c.section}`, `題目 ${c.question}`, c.sub ? `小題 ${c.sub}` : "",
      c.option ? `選項行 ${c.option}` : "", a.tables ? `表格 ${a.tables}` : "", a.images ? `圖片 ${a.images}` : "",
    ].filter(Boolean).map((s) => `<span>${s}</span>`).join("");
    const rows = a.lead.map((p) => `
      <label class="${p.suggestDelete ? "del" : ""}">
        <input type="checkbox" data-index="${p.index}" ${p.suggestDelete ? "checked" : ""}>
        <span class="txt">${p.text ? esc(p.text) : "<em>（空行）</em>"}</span>
        <span class="kind">${KIND[p.kind] || ""}</span>
      </label>`).join("");
    box.innerHTML = `<div class="stats">${stats}</div>
      <p class="hint" style="margin:0 0 6px">勾選要刪掉的「舊表頭」段落（已先幫你勾出像表頭的行）：</p>
      <div class="lead">${rows}</div>`;
    box.querySelectorAll("input[type=checkbox]").forEach((cb) =>
      cb.addEventListener("change", () => cb.parentElement.classList.toggle("del", cb.checked)));
    box.hidden = false;
  }

  function options() {
    const v = (id) => $(id).value;
    const on = (id) => $(id).checked;
    return {
      layout,
      titleSize: +v("titleSize"),
      bodySize: +v("bodySize"),
      cjkFont: v("cjkFont"),
      lineSpacing: v("lineSpacing"),
      margin: v("margin"),
      fixIndent: on("fixIndent"),
      colLine: on("colLine"),
      pageNumbers: on("pageNumbers"),
      addHeader: on("addHeader"),
      nameLine: on("nameLine"),
      deleteLead: Array.from($("analysis").querySelectorAll("input[data-index]:checked")).map((cb) => +cb.dataset.index),
      header: {
        school: v("h_school"), year: v("h_year"), term: v("h_term"), exam: v("h_exam"),
        grade: v("h_grade"), subject: v("h_subject"), teacher: v("h_teacher"), time: v("h_time"),
      },
    };
  }

  $("run").addEventListener("click", async () => {
    if (!fileBuf) return;
    const btn = $("run");
    btn.disabled = true;
    status("處理中…");
    try {
      const blob = await F.format(fileBuf, options());
      if (lastUrl) URL.revokeObjectURL(lastUrl);
      lastUrl = URL.createObjectURL(blob);
      const a = $("download");
      a.href = lastUrl;
      a.download = fileName + "_格式統一.docx";
      a.hidden = false;
      status("完成！請下載 Word 檔，打開後檢查一下換頁位置。", "ok");
      await renderPreview(blob);
    } catch (err) {
      console.error(err);
      status("處理失敗：" + (err.message || err), "err");
    } finally {
      btn.disabled = false;
    }
  });

  async function renderPreview(blob) {
    const box = $("preview");
    box.innerHTML = "";
    $("previewCard").hidden = false;
    try {
      await window.docx.renderAsync(blob, box, null, {
        inWrapper: true, ignoreWidth: false, ignoreHeight: true, breakPages: false,
        renderHeaders: false, renderFooters: false, experimental: true,
      });
      fitPreview();
    } catch (err) {
      box.innerHTML = '<p class="hint">這份檔案無法在網頁預覽，但 Word 檔已經產生，請直接下載用 Word 打開。</p>';
    }
  }

  // 整張縮小到預覽框的寬度
  function fitPreview() {
    const box = $("preview");
    const page = box.querySelector("section.docx");
    const wrap = box.querySelector(".docx-wrapper");
    if (!page || !wrap) return;
    wrap.style.zoom = "";
    const k = Math.min(1, (box.clientWidth - 30) / page.offsetWidth);
    wrap.style.zoom = k;
  }
  window.addEventListener("resize", fitPreview);

})();
