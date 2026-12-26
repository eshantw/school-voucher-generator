/**
 * 水利國小支出憑證 xlsx XML 修補引擎
 * - 支援超過 8 項自動新增「請購單」分頁
 * - 自動將 A1 標題中的年度數字（如 115）留空
 * 依賴：JSZip 3.10.1
 */
const XlsxPatcher = (() => {
  const DETAIL_ROWS = [15, 17, 19, 21, 23, 25, 27, 29];
  const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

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

  function setCellInlineString(xmlDoc, cellRef, text) {
    let cell = findOrCreateCell(xmlDoc, cellRef);
    cell.setAttribute("t", "inlineStr");
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    const isEl = xmlDoc.createElementNS(NS_MAIN, "is");
    const tEl = xmlDoc.createElementNS(NS_MAIN, "t");
    tEl.textContent = String(text ?? "");
    isEl.appendChild(tEl);
    cell.appendChild(isEl);
  }

  function setCellNumber(xmlDoc, cellRef, value, formula = null) {
    let cell = findOrCreateCell(xmlDoc, cellRef);
    cell.removeAttribute("t");
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    if (formula) {
      const fEl = xmlDoc.createElementNS(NS_MAIN, "f");
      fEl.textContent = formula;
      cell.appendChild(fEl);
    }
    if (value !== "" && value !== null && value !== undefined) {
      const vEl = xmlDoc.createElementNS(NS_MAIN, "v");
      vEl.textContent = String(value);
      cell.appendChild(vEl);
    }
  }

  function findOrCreateCell(xmlDoc, cellRef) {
    const rowNum = cellRef.replace(/[A-Z]+/, "");
    const sheetData = xmlDoc.getElementsByTagNameNS(NS_MAIN, "sheetData")[0];
    let row = Array.from(sheetData.getElementsByTagNameNS(NS_MAIN, "row"))
      .find((r) => r.getAttribute("r") === rowNum);

    if (!row) {
      row = xmlDoc.createElementNS(NS_MAIN, "row");
      row.setAttribute("r", rowNum);
      sheetData.appendChild(row);
    }

    let cell = Array.from(row.getElementsByTagNameNS(NS_MAIN, "c"))
      .find((c) => c.getAttribute("r") === cellRef);

    if (!cell) {
      cell = xmlDoc.createElementNS(NS_MAIN, "c");
      cell.setAttribute("r", cellRef);
      row.appendChild(cell);
    }
    return cell;
  }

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

  // 讀取儲存格文字（支援 inlineStr 與 sharedStrings）
  async function readSharedStrings(zip) {
    const ssFile = zip.file("xl/sharedStrings.xml");
    if (!ssFile) return [];
    const ssText = await ssFile.async("string");
    const parser = new DOMParser();
    const ssDoc = parser.parseFromString(ssText, "application/xml");
    return Array.from(ssDoc.getElementsByTagNameNS(NS_MAIN, "si")).map((si) =>
      Array.from(si.getElementsByTagNameNS(NS_MAIN, "t")).map((t) => t.textContent || "").join("")
    );
  }

  function getCellText(cell, sharedStrings) {
    if (!cell) return "";
    const type = cell.getAttribute("t");
    if (type === "s") {
      const vEl = cell.getElementsByTagNameNS(NS_MAIN, "v")[0];
      const idx = vEl ? Number(vEl.textContent) : -1;
      return sharedStrings[idx] ?? "";
    }
    if (type === "inlineStr") {
      return Array.from(cell.getElementsByTagNameNS(NS_MAIN, "t")).map((t) => t.textContent || "").join("");
    }
    return cell.textContent || "";
  }

  function buildRequisitionSheetXml(items, total) {
    const lastItemRow = 2 + items.length;
    const totalRow = lastItemRow + 1;
    const signRow = totalRow + 1;

    let rowsXml = `
      <row r="1" ht="28" customHeight="1">
        <c r="A1" t="inlineStr"><is><t>物品請購單</t></is></c>
      </row>
      <row r="2" ht="22" customHeight="1">
        <c r="A2" t="inlineStr"><is><t>品名</t></is></c>
        <c r="B2" t="inlineStr"><is><t>單位</t></is></c>
        <c r="C2" t="inlineStr"><is><t>數量</t></is></c>
        <c r="D2" t="inlineStr"><is><t>單價</t></is></c>
        <c r="E2" t="inlineStr"><is><t>金額</t></is></c>
        <c r="F2" t="inlineStr"><is><t>用途說明</t></is></c>
      </row>`;

    items.forEach((it, idx) => {
      const r = 3 + idx;
      const qty = Number(it.qty) || 0;
      const price = Number(it.price) || 0;
      const amt = qty * price;
      rowsXml += `
      <row r="${r}" ht="20" customHeight="1">
        <c r="A${r}" t="inlineStr"><is><t>${escapeXml(it.name || "")}</t></is></c>
        <c r="B${r}" t="inlineStr"><is><t>${escapeXml(it.unit || "")}</t></is></c>
        <c r="C${r}"><v>${qty}</v></c>
        <c r="D${r}"><v>${price}</v></c>
        <c r="E${r}"><f>C${r}*D${r}</f><v>${amt}</v></c>
        <c r="F${r}" t="inlineStr"><is><t>${escapeXml(it.note || "")}</t></is></c>
      </row>`;
    });

    rowsXml += `
      <row r="${totalRow}" ht="22" customHeight="1">
        <c r="A${totalRow}" t="inlineStr"><is><t>合計</t></is></c>
        <c r="E${totalRow}"><f>SUM(E3:E${lastItemRow})</f><v>${total}</v></c>
      </row>
      <row r="${signRow}" ht="26" customHeight="1">
        <c r="A${signRow}" t="inlineStr"><is><t>請購人：              主任：              主計：              校長：</t></is></c>
      </row>`;

    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">
  <cols>
    <col min="1" max="1" width="32" customWidth="1"/>
    <col min="2" max="2" width="10" customWidth="1"/>
    <col min="3" max="3" width="10" customWidth="1"/>
    <col min="4" max="4" width="12" customWidth="1"/>
    <col min="5" max="5" width="14" customWidth="1"/>
    <col min="6" max="6" width="28" customWidth="1"/>
  </cols>
  <sheetData>${rowsXml}</sheetData>
  <mergeCells count="3">
    <mergeCell ref="A1:F1"/>
    <mergeCell ref="A${totalRow}:D${totalRow}"/>
    <mergeCell ref="A${signRow}:F${signRow}"/>
  </mergeCells>
</worksheet>`;
  }

  async function addRequisitionSheet(zip, items, total) {
    const parser = new DOMParser();
    const serializer = new XMLSerializer();

    const wbText = await zip.file("xl/workbook.xml").async("string");
    const relsText = await zip.file("xl/_rels/workbook.xml.rels").async("string");
    const ctText = await zip.file("[Content_Types].xml").async("string");

    const wbDoc = parser.parseFromString(wbText, "application/xml");
    const relsDoc = parser.parseFromString(relsText, "application/xml");
    const ctDoc = parser.parseFromString(ctText, "application/xml");

    const existingNums = Object.keys(zip.files)
      .map((name) => name.match(/^xl\/worksheets\/sheet(\d+)\.xml$/))
      .filter(Boolean)
      .map((m) => Number(m[1]));
    const nextNum = existingNums.length ? Math.max(...existingNums) + 1 : 2;
    const newSheetPath = `xl/worksheets/sheet${nextNum}.xml`;
    const newSheetRelTarget = `worksheets/sheet${nextNum}.xml`;

    zip.file(newSheetPath, buildRequisitionSheetXml(items, total));

    const ctTypes = ctDoc.getElementsByTagName("Types")[0];
    const override = ctDoc.createElementNS(ctTypes.namespaceURI, "Override");
    override.setAttribute("PartName", `/${newSheetPath}`);
    override.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
    ctTypes.appendChild(override);
    zip.file("[Content_Types].xml", serializer.serializeToString(ctDoc));

    const relsRoot = relsDoc.getElementsByTagName("Relationships")[0];
    const rIdNums = Array.from(relsDoc.getElementsByTagName("Relationship"))
      .map((r) => Number((r.getAttribute("Id") || "").replace(/\D/g, "")))
      .filter((n) => !Number.isNaN(n));
    const newRId = `rId${rIdNums.length ? Math.max(...rIdNums) + 1 : 10}`;

    const newRel = relsDoc.createElementNS(relsRoot.namespaceURI, "Relationship");
    newRel.setAttribute("Id", newRId);
    newRel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet");
    newRel.setAttribute("Target", newSheetRelTarget);
    relsRoot.appendChild(newRel);
    zip.file("xl/_rels/workbook.xml.rels", serializer.serializeToString(relsDoc));

    const sheetsEl = wbDoc.getElementsByTagName("sheets")[0];
    const sheetIds = Array.from(sheetsEl.getElementsByTagName("sheet"))
      .map((s) => Number(s.getAttribute("sheetId")))
      .filter((n) => !Number.isNaN(n));
    const newSheetId = sheetIds.length ? Math.max(...sheetIds) + 1 : 2;

    const newSheetEl = wbDoc.createElementNS(sheetsEl.namespaceURI, "sheet");
    newSheetEl.setAttribute("name", "請購單");
    newSheetEl.setAttribute("sheetId", String(newSheetId));
    newSheetEl.setAttributeNS(NS_REL, "r:id", newRId);
    sheetsEl.appendChild(newSheetEl);
    zip.file("xl/workbook.xml", serializer.serializeToString(wbDoc));
  }

  async function buildVoucherBlob(templateBuffer, voucher) {
    const zip = await JSZip.loadAsync(templateBuffer);
    const sheetPath = await findMainSheetPath(zip);
    const sheetXmlText = await zip.file(sheetPath).async("string");
    const sharedStrings = await readSharedStrings(zip);

    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(sheetXmlText, "application/xml");

    const items = voucher.items || [];
    const total = items.reduce((sum, it) => sum + (Number(it.qty) || 0) * (Number(it.price) || 0), 0);

    // 自動將 A1 標題中的年度數字（如 115）留空
    const a1Cell = findOrCreateCell(xmlDoc, "A1");
    const a1Text = getCellText(a1Cell, sharedStrings);
    if (/\d{2,3}\s*年度/.test(a1Text)) {
      setCellInlineString(xmlDoc, "A1", a1Text.replace(/\d{2,3}(\s*年度)/, "      $1"));
    }

    // 表頭欄位
    setCellInlineString(xmlDoc, "D2", `單據 ${toDocCountChinese(voucher.docCount)} 張 共新台幣`);
    setCellInlineString(xmlDoc, "G2", toFinancialChinese(total));
    setCellInlineString(xmlDoc, "D7", voucher.purposeSummary || "");

    if (items.length <= 8) {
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
      setCellNumber(xmlDoc, "L31", total, "SUM(L15:L29)");
    } else {
      DETAIL_ROWS.forEach((r) => {
        setCellInlineString(xmlDoc, `E${r}`, "");
        setCellInlineString(xmlDoc, `F${r}`, "");
        setCellInlineString(xmlDoc, `H${r}`, "");
        setCellInlineString(xmlDoc, `J${r}`, "");
        setCellNumber(xmlDoc, `L${r}`, "");
        setCellInlineString(xmlDoc, `O${r}`, "");
      });
      const totalRow = 2 + items.length + 1;
      setCellNumber(xmlDoc, "L31", total, `'請購單'!E${totalRow}`);
      await addRequisitionSheet(zip, items, total);
    }

    const serializer = new XMLSerializer();
    zip.file(sheetPath, serializer.serializeToString(xmlDoc));

    return await zip.generateAsync({ type: "blob" });
  }

  return {
    toFinancialChinese,
    toDocCountChinese,
    buildVoucherBlob,
    escapeXml
  };
})();
