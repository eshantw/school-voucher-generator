/**
 * 水利國小支出憑證 xlsx XML 修補引擎
 * 依賴：JSZip 3.10.1
 */
const XlsxPatcher = (() => {
  // 原版分頁 '1' 物品請購單 8 列明細座標
  const DETAIL_ROWS = [15, 17, 19, 21, 23, 25, 27, 29];

  // 數字轉台灣金融國字大寫（不加「元整」，避免與右側 P2 固定字樣重複）
  function toFinancialChinese(num) {
    const n = Math.round(Number(num) || 0);
    if (n === 0) return "零";
    const digits = ["零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"];
    const units = ["", "拾", "佰", "仟"];
    const bigUnits = ["", "萬", "億"];
    const s = String(n);
    let result = "";
    let zeroFlag = false;

    for (let i = 0; i < s.length; i++) {
      const d = Number(s[i]);
      const pos = s.length - 1 - i;
      const unitIdx = pos % 4;
      const bigIdx = Math.floor(pos / 4);

      if (d === 0) {
        zeroFlag = true;
      } else {
        if (zeroFlag) {
          result += "零";
          zeroFlag = false;
        }
        result += digits[d] + units[unitIdx];
      }

      if (unitIdx === 0 && bigIdx > 0) {
        if (result.length > 0 && !result.endsWith(bigUnits[bigIdx])) {
          result += bigUnits[bigIdx];
        }
        zeroFlag = false;
      }
    }
    return result;
  }

  function toDocCountChinese(count) {
    const map = ["零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖", "拾"];
    const c = Math.max(1, Number(count) || 1);
    return map[c] || String(c);
  }

  function escapeXml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  // 在 sheet XML 中精準更新單一儲存格（保留原有 style s="..." 屬性）
  function setCellInlineString(xmlDoc, cellRef, text) {
    const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let cell = findOrCreateCell(xmlDoc, cellRef, ns);
    cell.setAttribute("t", "inlineStr");
    // 清除舊內容
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    const isEl = xmlDoc.createElementNS(ns, "is");
    const tEl = xmlDoc.createElementNS(ns, "t");
    tEl.textContent = String(text ?? "");
    isEl.appendChild(tEl);
    cell.appendChild(isEl);
  }

  function setCellNumber(xmlDoc, cellRef, value, formula = null) {
    const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let cell = findOrCreateCell(xmlDoc, cellRef, ns);
    cell.removeAttribute("t");
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    if (formula) {
      const fEl = xmlDoc.createElementNS(ns, "f");
      fEl.textContent = formula;
      cell.appendChild(fEl);
    }
    const vEl = xmlDoc.createElementNS(ns, "v");
    vEl.textContent = String(value);
    cell.appendChild(vEl);
  }

  function findOrCreateCell(xmlDoc, cellRef, ns) {
    const rowNum = cellRef.replace(/[A-Z]+/, "");
    const sheetData = xmlDoc.getElementsByTagNameNS(ns, "sheetData")[0];
    let row = Array.from(sheetData.getElementsByTagNameNS(ns, "row"))
      .find((r) => r.getAttribute("r") === rowNum);

    if (!row) {
      row = xmlDoc.createElementNS(ns, "row");
      row.setAttribute("r", rowNum);
      sheetData.appendChild(row);
    }

    let cell = Array.from(row.getElementsByTagNameNS(ns, "c"))
      .find((c) => c.getAttribute("r") === cellRef);

    if (!cell) {
      cell = xmlDoc.createElementNS(ns, "c");
      cell.setAttribute("r", cellRef);
      row.appendChild(cell);
    }
    return cell;
  }

  // 解析 workbook.xml 找出第一個工作表（或名稱為 '1' 的工作表）的 xml 路徑
  async function findMainSheetPath(zip) {
    const wbXmlText = await zip.file("xl/workbook.xml").async("string");
    const relsText = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const parser = new DOMParser();
    const wbDoc = parser.parseFromString(wbXmlText, "application/xml");
    const relsDoc = parser.parseFromString(relsText, "application/xml");

    const sheets = Array.from(wbDoc.getElementsByTagName("sheet"));
    const targetSheet = sheets.find((s) => s.getAttribute("name") === "1") || sheets[0];
    const rId = targetSheet.getAttribute("r:id");

    const rels = Array.from(relsDoc.getElementsByTagName("Relationship"));
    const matchRel = rels.find((r) => r.getAttribute("Id") === rId);
    const target = matchRel.getAttribute("Target").replace(/^\/?/, "");
    return target.startsWith("xl/") ? target : `xl/${target}`;
  }

  // 主函式：傳入範本 ArrayBuffer 與單筆憑證物件，回傳新的 xlsx Blob
  async function buildVoucherBlob(templateBuffer, voucher) {
    const zip = await JSZip.loadAsync(templateBuffer);
    const sheetPath = await findMainSheetPath(zip);
    const sheetXmlText = await zip.file(sheetPath).async("string");

    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(sheetXmlText, "application/xml");

    const items = voucher.items || [];
    const total = items.reduce((sum, it) => sum + (Number(it.qty) || 0) * (Number(it.price) || 0), 0);

    // 1. 表頭欄位
    setCellInlineString(xmlDoc, "D2", `單據 ${toDocCountChinese(voucher.docCount)} 張 共新台幣`);
    setCellInlineString(xmlDoc, "G2", toFinancialChinese(total));
    setCellInlineString(xmlDoc, "D7", voucher.purposeSummary || "");

    // 2. 下方物品請購單 8 列明細（超過 8 項先寫前 8 項並於 UI 提示）
    DETAIL_ROWS.forEach((r, idx) => {
      const it = items[idx];
      if (it) {
        const qty = Number(it.qty) || 0;
        const price = Number(it.price) || 0;
        setCellInlineString(xmlDoc, `E${r}`, it.name || "");
        setCellInlineString(xmlDoc, `F${r}`, it.unit || "");
        setCellNumber(xmlDoc, `H${r}`, qty);
        setCellNumber(xmlDoc, `J${r}`, price);
        setCellNumber(xmlDoc, `L${r}`, qty * price, `IF(OR(H${r}="",J${r}=""),"",H${r}*J${r})`);
        setCellInlineString(xmlDoc, `O${r}`, it.note || "");
      } else {
        setCellInlineString(xmlDoc, `E${r}`, "");
        setCellInlineString(xmlDoc, `F${r}`, "");
        setCellInlineString(xmlDoc, `H${r}`, "");
        setCellInlineString(xmlDoc, `J${r}`, "");
        setCellNumber(xmlDoc, `L${r}`, "", `IF(OR(H${r}="",J${r}=""),"",H${r}*J${r})`);
        setCellInlineString(xmlDoc, `O${r}`, "");
      }
    });

    // 3. 合計列
    setCellNumber(xmlDoc, "L31", total, "SUM(L15:L29)");

    // 寫回 XML
    const serializer = new XMLSerializer();
    const updatedXml = serializer.serializeToString(xmlDoc);
    zip.file(sheetPath, updatedXml);

    return await zip.generateAsync({ type: "blob" });
  }

  return {
    toFinancialChinese,
    toDocCountChinese,
    buildVoucherBlob,
    escapeXml
  };
})();
