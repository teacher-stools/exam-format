(function () {
  "use strict";
  const $ = (id) => document.getElementById(id);
  const F = window.ExamFormatter;
  const KIND = { section: "大題", question: "題目", sub: "小題", option: "選項", text: "文字", empty: "空行", table: "表格" };
  const STORE = "examFormat.settings.v1";

  let fileBuf = null;
  let fileName = "";
  let lastUrl = null;
  let layout = "B4-land-2";
  let lastAnalysis = null;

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
    "pageNumbers", "modeKeep", "nameLine", "h_school", "h_year", "h_term", "h_exam", "h_grade",
    "h_subject", "h_teacher", "h_time"];
  function save() {
    const s = { layout };
    FIELDS.forEach((k) => { const el = $(k); s[k] = isCheck(el) ? el.checked : el.value; });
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
        if (isCheck(el)) el.checked = !!s[k]; else el.value = s[k];
      });
      $("modeReplace").checked = !$("modeKeep").checked;
    }
    markLayout();
    syncMode();
  }
  function isCheck(el) { return el.type === "checkbox" || el.type === "radio"; }
  function keepHeader() { return $("modeKeep").checked; }
  function syncMode() {
    $("headerForm").classList.toggle("off", keepHeader());
    if (lastAnalysis) showAnalysis(lastAnalysis);
  }
  FIELDS.forEach((k) => $(k).addEventListener("change", save));
  $("keepTableSize").addEventListener("change", () => { $("keepTableSize").dataset.touched = "1"; });
  ["modeKeep", "modeReplace"].forEach((id) => $(id).addEventListener("change", () => { syncMode(); save(); }));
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
      lastAnalysis = a;
      showAnalysis(a);
      $("run").disabled = false;
      status("已讀取考卷，確認設定後按「校正並產生 Word」。");
    } catch (err) {
      fileBuf = null;
      lastAnalysis = null;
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
    // 「換成統一表頭」才預先勾選舊表頭；「保留原本表頭」全部不勾
    const keep = keepHeader();
    const rows = a.lead.map((p) => {
      const on = !keep && p.suggestDelete;
      return `
      <label class="${on ? "del" : ""}">
        <input type="checkbox" data-index="${p.index}" ${on ? "checked" : ""}>
        <span class="txt">${p.text ? esc(p.text) : "<em>（空行）</em>"}</span>
        <span class="kind">${KIND[p.kind] || ""}</span>
      </label>`;
    }).join("");

    const z = a.zhuyin;
    let zhuyinNote = "";
    const parts = [];
    if (z.fontRuns || z.styleDefault) parts.push(`<li><b>注音字型</b>${z.fonts.length ? "（" + esc(z.fonts.join("、")) + "）" : ""}：保留字型，只改字級</li>`);
    if (z.ruby) parts.push(`<li><b>Word 注音標示</b> ${z.ruby} 處：照原本比例縮放</li>`);
    if (z.eq) parts.push(`<li><b>方程式欄位注音</b> ${z.eq} 處：照原本比例縮放</li>`);
    if (z.plainParas) parts.push(`<li><b>直接打的注音符號</b> ${z.plainParas} 段：當一般文字，統一字級</li>`);
    if (z.tables) parts.push(`<li><b>表格裡有注音或直書</b> ${z.tables} 個（可能是國字注音格）：已自動勾選右邊的「表格保留原字級」，表格裡的字不會被放大</li>`);
    if (parts.length) {
      zhuyinNote = `<div class="note">🔤 偵測到注音：<ul>${parts.join("")}</ul>有注音的段落不會用固定行高，避免注音被切掉。</div>`;
    }
    if (z.tables && !$("keepTableSize").dataset.touched) $("keepTableSize").checked = true;

    const wh = a.wordHeader;
    const whRow = wh.text ? `
      <label class="wordhdr ${!keep && wh.suggestDelete ? "del" : ""}">
        <input type="checkbox" id="rmWordHeader" ${!keep && wh.suggestDelete ? "checked" : ""}>
        <span class="txt">${esc(wh.text)}</span>
        <span class="kind">Word 頁首</span>
      </label>` : "";

    box.innerHTML = `<div class="stats">${stats}</div>${zhuyinNote}
      <p class="hint" style="margin:0 0 6px">${keep
        ? "目前選「保留原本表頭」：原本的表頭會留著，只統一字型字級。要刪的行可以自己勾。"
        : "勾選要刪掉的「舊表頭」（已先幫你勾出像表頭的行和表格，請確認）："}</p>
      <div class="lead">${whRow}${rows}</div>`;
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
      keepTableSize: on("keepTableSize"),
      colLine: on("colLine"),
      pageNumbers: on("pageNumbers"),
      addHeader: !keepHeader(),
      removeWordHeader: !!($("rmWordHeader") && $("rmWordHeader").checked),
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
