let templateBuffer = null;
let parsedVouchers = [];

const templateStatus = document.getElementById("templateStatus");
const templateFileInput = document.getElementById("templateFileInput");
const jsonInput = document.getElementById("jsonInput");
const btnSample = document.getElementById("btnSample");
const btnClear = document.getElementById("btnClear");
const btnParse = document.getElementById("btnParse");
const btnGenerateAll = document.getElementById("btnGenerateAll");
const errorMsg = document.getElementById("errorMsg");
const previewSection = document.getElementById("previewSection");
const previewList = document.getElementById("previewList");

async function autoLoadTemplate() {
  try {
    const res = await fetch("./template.xlsx");
    if (!res.ok) throw new Error("not found");
    templateBuffer = await res.arrayBuffer();
    setTemplateReady("已自動載入 template.xlsx");
  } catch {
    templateStatus.textContent = "請手動選取空白範本";
    templateStatus.className = "badge badge-warn";
  }
}

function setTemplateReady(text) {
  templateStatus.textContent = text;
  templateStatus.className = "badge badge-ok";
}

templateFileInput.addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  templateBuffer = await file.arrayBuffer();
  setTemplateReady(`已載入：${file.name}`);
});

btnSample.addEventListener("click", () => {
  const sample = [
    {
      title: "樓梯防滑膠帶與小心地滑立牌",
      receipt_count: 2,
      purpose: "校園樓梯與走廊防滑安全改善用品採購",
      items: [
        { name: "磨砂防滑膠帶（樓梯止滑條）", unit: "捲", qty: 5, price: 56, note: "校園樓梯及通道防滑安全維護用" },
        { name: "小心地滑立牌", unit: "個", qty: 6, price: 199, note: "" }
      ]
    }
  ];
  jsonInput.value = JSON.stringify(sample, null, 2);
});

btnClear.addEventListener("click", () => {
  jsonInput.value = "";
  parsedVouchers = [];
  previewSection.hidden = true;
  previewList.innerHTML = "";
  btnGenerateAll.disabled = true;
  hideError();
});

function showError(msg) {
  errorMsg.textContent = msg;
  errorMsg.hidden = false;
}

function hideError() {
  errorMsg.hidden = true;
  errorMsg.textContent = "";
}

function cleanItemName(name) {
  return String(name ?? "")
    .replace(/#[YN]/gi, "")
    .replace(/^\*+|\*+$/g, "")
    .trim();
}

function sanitizeFilename(name) {
  return String(name ?? "")
    .replace(/[\\/:*?"<>|]/g, "")
    .trim()
    .slice(0, 40);
}

function buildVoucherFilename(v, total) {
  const summary = sanitizeFilename(v.fileTitle || v.purposeSummary || "支出憑證");
  return `${summary} ${total}.xlsx`;
}

function parseJsonInput() {
  hideError();
  let raw = jsonInput.value.trim();
  if (!raw) {
    showError("請先貼上 JSON 內容。");
    return false;
  }
  raw = raw.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/\s*```$/, "");

  try {
    let data = JSON.parse(raw);
    if (!Array.isArray(data)) data = [data];
    parsedVouchers = data.map((v) => ({
      docCount: Number(v.docCount ?? v.doc_count ?? v.receipt_count) || 1,
      purposeSummary: v.purposeSummary || v.summary || v.purpose || v.title || "",
      fileTitle: v.title || v.purposeSummary || v.summary || v.purpose || "支出憑證",
      items: (v.items || []).map((it) => ({
        name: cleanItemName(it.name),
        unit: it.unit || "個",
        qty: Number(it.qty) || 0,
        price: Number(it.price) || 0,
        note: it.note || ""
      }))
    }));
    renderPreview();
    btnGenerateAll.disabled = parsedVouchers.length === 0;
    return true;
  } catch (err) {
    showError(`JSON 格式解析失敗：${err.message}`);
    return false;
  }
}

function renderPreview() {
  previewList.innerHTML = "";
  previewSection.hidden = parsedVouchers.length === 0;

  parsedVouchers.forEach((v, idx) => {
    const total = v.items.reduce((s, it) => s + it.qty * it.price, 0);
    const filename = buildVoucherFilename(v, total);
    const card = document.createElement("div");
    card.className = "preview-card";

    const rowsHtml = v.items.map((it) => `
      <tr>
        <td>${XlsxPatcher.escapeXml(it.name)}</td>
        <td>${XlsxPatcher.escapeXml(it.unit)}</td>
        <td class="num">${it.qty}</td>
        <td class="num">${it.price.toLocaleString()}</td>
        <td class="num">${(it.qty * it.price).toLocaleString()}</td>
        <td>${XlsxPatcher.escapeXml(it.note)}</td>
      </tr>
    `).join("");

    const overWarn = v.items.length > 8
      ? `<div class="warn-box">ℹ️ 此筆共 ${v.items.length} 項，下載時將保持分頁「1」明細空白，並自動新增「請購單」分頁填入全部品項。</div>`
      : "";

    card.innerHTML = `
      <div class="preview-top">
        <div>
          <strong>憑證 #${idx + 1}｜${XlsxPatcher.escapeXml(filename)}</strong>
          <div class="preview-meta">單據 ${XlsxPatcher.toDocCountChinese(v.docCount)} 張 ｜ 大寫：${XlsxPatcher.toFinancialChinese(total)}（元整）</div>
          <div class="preview-meta">用途：${XlsxPatcher.escapeXml(v.purposeSummary)}</div>
        </div>
        <div style="text-align:right">
          <div class="preview-total">NT$ ${total.toLocaleString()}</div>
          <button type="button" class="btn btn-success btn-dl-one" data-idx="${idx}" style="margin-top:6px;">下載此份 Excel</button>
        </div>
      </div>
      <table>
        <thead>
          <tr>
            <th>品名</th><th>單位</th><th class="num">數量</th><th class="num">單價</th><th class="num">金額</th><th>用途說明</th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
      ${overWarn}
    `;
    previewList.appendChild(card);
  });

  document.querySelectorAll(".btn-dl-one").forEach((btn) => {
    btn.addEventListener("click", () => downloadSingle(Number(btn.dataset.idx)));
  });
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function downloadSingle(idx) {
  if (!templateBuffer) {
    showError("請先確認已載入空白範本 template.xlsx！");
    return;
  }
  const v = parsedVouchers[idx];
  const total = v.items.reduce((s, it) => s + it.qty * it.price, 0);
  const blob = await XlsxPatcher.buildVoucherBlob(templateBuffer, v);
  triggerDownload(blob, buildVoucherFilename(v, total));
}

btnParse.addEventListener("click", parseJsonInput);

btnGenerateAll.addEventListener("click", async () => {
  if (!templateBuffer) {
    showError("請先確認已載入空白範本 template.xlsx！");
    return;
  }
  if (parsedVouchers.length === 1) {
    await downloadSingle(0);
    return;
  }
  const bundleZip = new JSZip();
  for (let i = 0; i < parsedVouchers.length; i++) {
    const v = parsedVouchers[i];
    const total = v.items.reduce((s, it) => s + it.qty * it.price, 0);
    const blob = await XlsxPatcher.buildVoucherBlob(templateBuffer, v);
    const baseName = buildVoucherFilename(v, total).replace(/\.xlsx$/, "");
    bundleZip.file(`${baseName}_${i + 1}.xlsx`, blob);
  }
  const zipBlob = await bundleZip.generateAsync({ type: "blob" });
  triggerDownload(zipBlob, `支出憑證批次_${new Date().toISOString().slice(0, 10)}.zip`);
});

autoLoadTemplate();
