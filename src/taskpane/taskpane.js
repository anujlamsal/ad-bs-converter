/* global Excel, Office */
import NepaliDate from "nepali-date-converter";

const MIN_BS_YEAR = 2000;
const MAX_BS_YEAR = 2090;

const BS_MONTHS_EN = [
  "Baisakh", "Jestha", "Ashadh", "Shrawan", "Bhadra", "Ashwin",
  "Kartik", "Mangsir", "Poush", "Magh", "Falgun", "Chaitra"
];

const AD_MONTHS_EN = [
  "Jan", "Feb", "Mar", "Apr", "May", "Jun",
  "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"
];

const DEVANAGARI_DIGITS = ["०", "१", "२", "३", "४", "५", "६", "७", "८", "९"];

let lastSnapshot = null;
let previewTimer = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("adToBsBtn").onclick = () => runConversion("AD_TO_BS");
    document.getElementById("bsToAdBtn").onclick = () => runConversion("BS_TO_AD");
    document.getElementById("undoBtn").onclick = undoLastConversion;

    for (const id of ["inputFormat", "outputFormat", "skipHeaders"]) {
      document.getElementById(id).addEventListener("change", schedulePreview);
    }

    Excel.run(async (context) => {
      context.workbook.worksheets.onSelectionChanged.add(schedulePreview);
      await context.sync();
    }).catch(() => {});

    schedulePreview();
  }
});

function toDevanagari(str) {
  return String(str).replace(/\d/g, (d) => DEVANAGARI_DIGITS[Number(d)]);
}

function setStatus(msg) {
  const el = document.getElementById("status");
  if (el) el.textContent = msg;
}

function setPreview(html) {
  const el = document.getElementById("preview");
  if (el) el.innerHTML = html;
}

function schedulePreview() {
  clearTimeout(previewTimer);
  previewTimer = setTimeout(updateLivePreview, 120);
}

function excelSerialToDate(serial) {
  const utcDays = Math.floor(serial - 25569);
  const d = new Date(utcDays * 86400 * 1000);
  return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
}

function isHeaderLabel(cell) {
  if (typeof cell !== "string") return false;
  const s = cell.trim().toLowerCase();
  return [
    "date", "ad", "bs", "ad date", "bs date", "nepali date", "english date",
    "txn date", "voucher date", "fy", "fiscal year"
  ].includes(s);
}

function stripCalendarSuffix(value) {
  return String(value)
    .trim()
    .replace(/\b(a\.?d\.?|b\.?s\.?)\s*$/i, "")
    .trim();
}

function parseDelimitedParts(raw, formatMode) {
  const iso = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(raw);
  if (iso) {
    return { year: Number(iso[1]), monthIndex: Number(iso[2]) - 1, day: Number(iso[3]) };
  }

  const dmyOrMdy = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})$/.exec(raw);
  if (!dmyOrMdy) return null;

  const a = Number(dmyOrMdy[1]);
  const b = Number(dmyOrMdy[2]);
  const year = Number(dmyOrMdy[3]);

  if (formatMode === "DMY") return { year, monthIndex: b - 1, day: a };
  if (formatMode === "MDY") return { year, monthIndex: a - 1, day: b };
  if (a > 12 && b <= 12) return { year, monthIndex: b - 1, day: a };
  return { year, monthIndex: a - 1, day: b };
}

function parseAdValue(cell, formatMode) {
  if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
    return new Date(cell.getFullYear(), cell.getMonth(), cell.getDate());
  }
  if (typeof cell === "number" && Number.isFinite(cell)) {
    return excelSerialToDate(cell);
  }
  if (typeof cell === "string") {
    const trimmed = stripCalendarSuffix(cell);
    if (!trimmed) return null;
    const parts = parseDelimitedParts(trimmed, formatMode);
    if (parts && parts.monthIndex >= 0 && parts.monthIndex <= 11) {
      const d = new Date(parts.year, parts.monthIndex, parts.day);
      if (d.getFullYear() === parts.year && d.getMonth() === parts.monthIndex && d.getDate() === parts.day) {
        return d;
      }
    }
    if (formatMode === "AUTO") {
      const parsed = new Date(trimmed);
      if (!Number.isNaN(parsed.getTime())) {
        return new Date(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
      }
    }
  }
  return null;
}

function parseBsValue(cell, formatMode) {
  if (cell === null || cell === "") return null;
  if (typeof cell === "number" && Number.isFinite(cell)) {
    const d = excelSerialToDate(cell);
    return { year: d.getFullYear(), monthIndex: d.getMonth(), day: d.getDate(), fromSerial: true };
  }
  const parts = parseDelimitedParts(stripCalendarSuffix(cell), formatMode);
  if (!parts || parts.monthIndex < 0 || parts.monthIndex > 11) return null;
  return { ...parts, fromSerial: false };
}

function formatOutputDate(year, monthIndex, day, calendarType, outputFormat) {
  const yyyy = String(year).padStart(4, "0");
  const mm = String(monthIndex + 1).padStart(2, "0");
  const dd = String(day).padStart(2, "0");

  if (outputFormat === "SLASH") return `${yyyy}/${mm}/${dd}`;
  if (outputFormat === "DMY") return `${dd}/${mm}/${yyyy}`;
  if (outputFormat === "NAME") {
    const monthName = calendarType === "BS" ? BS_MONTHS_EN[monthIndex] : AD_MONTHS_EN[monthIndex];
    return `${day} ${monthName} ${year}`;
  }
  if (outputFormat === "DEVANAGARI") {
    return toDevanagari(`${yyyy}-${mm}-${dd}`);
  }
  return `${yyyy}-${mm}-${dd}`;
}

function getFiscalYear(bsObj) {
  const startYear = bsObj.month >= 3 ? bsObj.year : bsObj.year - 1;
  const endShort = String((startYear + 1) % 100).padStart(2, "0");
  return `FY ${startYear}/${endShort}`;
}

function getQuarter(bsObj) {
  // Shrawan(3)-Ashwin(5)=Q1, Kartik(6)-Poush(8)=Q2, Magh(9)-Chaitra(11)=Q3, Baisakh(0)-Ashadh(2)=Q4
  if (bsObj.month >= 3 && bsObj.month <= 5) return "Q1";
  if (bsObj.month >= 6 && bsObj.month <= 8) return "Q2";
  if (bsObj.month >= 9 && bsObj.month <= 11) return "Q3";
  return "Q4";
}

function convertCell(cell, direction, inputFormat, outputFormat, skipHeaders) {
  if (cell === null || cell === "") return { value: cell, fy: "", qtr: "", status: "BLANK" };
  if (skipHeaders && isHeaderLabel(cell)) return { value: cell, fy: "", qtr: "", status: "HEADER" };

  try {
    if (direction === "AD_TO_BS") {
      const adDate = parseAdValue(cell, inputFormat);
      if (!adDate) return { value: cell, fy: "", qtr: "", status: "SKIPPED", reason: `Invalid AD: ${cell}` };

      const bs = new NepaliDate(adDate);
      const bsParts = bs.getBS();
      if (bsParts.year < MIN_BS_YEAR || bsParts.year > MAX_BS_YEAR) {
        return { value: cell, fy: "", qtr: "", status: "RANGE", reason: `BS ${bsParts.year} out of range` };
      }
      return {
        value: formatOutputDate(bsParts.year, bsParts.month, bsParts.date, "BS", outputFormat),
        fy: getFiscalYear(bsParts),
        qtr: getQuarter(bsParts),
        status: "CONVERTED"
      };
    }

    const bsParts = parseBsValue(cell, inputFormat);
    if (!bsParts) return { value: cell, fy: "", qtr: "", status: "SKIPPED", reason: `Invalid BS: ${cell}` };
    if (bsParts.year < MIN_BS_YEAR || bsParts.year > MAX_BS_YEAR) {
      return { value: cell, fy: "", qtr: "", status: "RANGE", reason: `BS ${bsParts.year} out of range` };
    }

    const bsDate = new NepaliDate(bsParts.year, bsParts.monthIndex, bsParts.day);
    const ad = bsDate.getAD();
    const bsForMeta = bsDate.getBS();
    return {
      value: formatOutputDate(ad.year, ad.month, ad.date, "AD", outputFormat),
      fy: getFiscalYear(bsForMeta),
      qtr: getQuarter(bsForMeta),
      status: "CONVERTED",
      serialWarn: bsParts.fromSerial
    };
  } catch (err) {
    return { value: cell, fy: "", qtr: "", status: "SKIPPED", reason: err.message || String(err) };
  }
}

async function updateLivePreview() {
  const inputFormat = document.getElementById("inputFormat").value;
  const outputFormat = document.getElementById("outputFormat").value;
  const skipHeaders = document.getElementById("skipHeaders").checked;

  try {
    await Excel.run(async (context) => {
      const cell = context.workbook.getActiveCell();
      cell.load(["values", "address"]);
      await context.sync();

      const val = cell.values[0][0];
      if (val === null || val === "") {
        setPreview(`<strong>Preview (${cell.address}):</strong> Empty cell.`);
        return;
      }

      const adRes = convertCell(val, "AD_TO_BS", inputFormat, outputFormat, skipHeaders);
      const bsRes = convertCell(val, "BS_TO_AD", inputFormat, outputFormat, skipHeaders);

      const parts = [];
      if (adRes.status === "CONVERTED") parts.push(`AD→BS: ${adRes.value} (${adRes.fy}, ${adRes.qtr})`);
      if (bsRes.status === "CONVERTED") parts.push(`BS→AD: ${bsRes.value}`);

      setPreview(
        parts.length
          ? `<strong>Preview (${cell.address}):</strong> ${parts.join(" • ")}`
          : `<strong>Preview (${cell.address}):</strong> No valid conversion for "${val}".`
      );
    });
  } catch {
    // Ignore transient selection errors
  }
}

async function resolveTargetRange(context, sheet, range, clampUsedRange) {
  if (!clampUsedRange) return range;
  const used = sheet.getUsedRange(true);
  used.load(["rowIndex", "rowCount", "columnIndex", "columnCount"]);
  range.load(["rowIndex", "rowCount", "columnIndex", "columnCount"]);
  await context.sync();

  const startRow = Math.max(range.rowIndex, used.rowIndex);
  const endRow = Math.min(range.rowIndex + range.rowCount - 1, used.rowIndex + used.rowCount - 1);
  const startCol = Math.max(range.columnIndex, used.columnIndex);
  const endCol = Math.min(range.columnIndex + range.columnCount - 1, used.columnIndex + used.columnCount - 1);

  if (startRow > endRow || startCol > endCol) return range;
  return sheet.getRangeByIndexes(startRow, startCol, endRow - startRow + 1, endCol - startCol + 1);
}

async function runConversion(direction) {
  const inputFormat = document.getElementById("inputFormat").value;
  const outputFormat = document.getElementById("outputFormat").value;
  const writeAdjacent = document.getElementById("writeAdjacent").checked;
  const addHeaders = document.getElementById("addHeaders").checked;
  const skipHeaders = document.getElementById("skipHeaders").checked;
  const clampUsedRange = document.getElementById("clampUsedRange").checked;
  const includeFy = document.getElementById("includeFy").checked;
  const includeQuarter = document.getElementById("includeQuarter").checked;
  const highlightErrors = document.getElementById("highlightErrors").checked;

  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      const rawSelection = context.workbook.getSelectedRange();
      const range = await resolveTargetRange(context, sheet, rawSelection, clampUsedRange);
      sheet.load("name");
      range.load(["values", "rowCount", "columnCount", "address", "rowIndex", "columnIndex"]);
      await context.sync();

      const outRange = writeAdjacent ? range.getOffsetRange(0, range.columnCount) : range;
      outRange.load(["address", "rowIndex", "columnIndex"]);

      const extraCols = [];
      let nextOffset = writeAdjacent ? range.columnCount * 2 : range.columnCount;
      if (includeFy) {
        const r = range.getOffsetRange(0, nextOffset);
        r.load(["address"]);
        extraCols.push({ type: "FY", range: r, header: "FY" });
        nextOffset += range.columnCount;
      }
      if (includeQuarter) {
        const r = range.getOffsetRange(0, nextOffset);
        r.load(["address"]);
        extraCols.push({ type: "QTR", range: r, header: "Quarter" });
      }
      await context.sync();

      // Capture undo snapshot for modified ranges
      const snapshotRanges = [outRange.address, ...extraCols.map((x) => x.range.address)];
      const snapshotData = [];
      for (const addr of snapshotRanges) {
        const sr = sheet.getRange(addr);
        sr.load(["values", "numberFormat"]);
        snapshotData.push({ address: addr, range: sr });
      }
      await context.sync();

      lastSnapshot = {
        sheetName: sheet.name,
        entries: snapshotData.map((d) => ({
          address: d.address,
          values: d.range.values,
          numberFormat: d.range.numberFormat
        }))
      };
      document.getElementById("undoBtn").disabled = false;

      const targetHeaderLabel = direction === "AD_TO_BS" ? "BS Date" : "AD Date";
      let converted = 0, skipped = 0, outOfRange = 0, headersSkipped = 0, serialWarnings = 0, firstReason = "";
      const outValues = [], fyValues = [], qtrValues = [], errMask = [];

      for (let r = 0; r < range.rowCount; r++) {
        const rowOut = [], rowFy = [], rowQtr = [], rowErr = [];
        for (let c = 0; c < range.columnCount; c++) {
          const res = convertCell(range.values[r][c], direction, inputFormat, outputFormat, skipHeaders);
          rowOut.push(res.value);
          rowFy.push(res.fy);
          rowQtr.push(res.qtr);

          if (res.status === "CONVERTED") {
            converted += 1;
            if (res.serialWarn) serialWarnings += 1;
            rowErr.push(false);
          } else if (res.status === "HEADER") {
            headersSkipped += 1;
            rowErr.push(false);
            rowOut[c] = targetHeaderLabel;
            if (includeFy) rowFy[c] = "FY";
            if (includeQuarter) rowQtr[c] = "Quarter";
          } else if (res.status === "RANGE") {
            outOfRange += 1;
            rowErr.push(true);
            if (!firstReason) firstReason = res.reason;
          } else if (res.status === "SKIPPED") {
            skipped += 1;
            rowErr.push(true);
            if (!firstReason) firstReason = res.reason;
          } else {
            rowErr.push(false);
          }
        }
        outValues.push(rowOut);
        fyValues.push(rowFy);
        qtrValues.push(rowQtr);
        errMask.push(rowErr);
      }

      if (direction === "AD_TO_BS") {
        outRange.numberFormat = Array.from({ length: range.rowCount }, () => Array(range.columnCount).fill("@"));
      }
      outRange.values = outValues;

      for (const col of extraCols) {
        col.range.values = col.type === "FY" ? fyValues : qtrValues;
      }

      if (addHeaders && range.rowIndex > 0) {
        const outHeader = outRange.getOffsetRange(-1, 0);
        outHeader.load(["values"]);
        await context.sync();
        if (outHeader.values[0][0] === null || outHeader.values[0][0] === "") {
          outHeader.values = [Array(range.columnCount).fill(targetHeaderLabel)];
        }
        for (const col of extraCols) {
          const h = col.range.getOffsetRange(-1, 0);
          h.load(["values"]);
          await context.sync();
          if (h.values[0][0] === null || h.values[0][0] === "") {
            h.values = [Array(range.columnCount).fill(col.header)];
          }
        }
      }

      if (highlightErrors) {
        for (let r = 0; r < range.rowCount; r++) {
          for (let c = 0; c < range.columnCount; c++) {
            const targetCell = outRange.getCell(r, c);
            if (errMask[r][c]) {
              targetCell.format.fill.color = "#FEF3C7";
            } else {
              targetCell.format.fill.clear();
            }
          }
        }
      }

      await context.sync();

      const summary = [
        `Converted: ${converted}`,
        `Headers skipped: ${headersSkipped}`,
        `Out of range: ${outOfRange}`,
        `Skipped: ${skipped}`
      ];
      if (serialWarnings) summary.push(`Serial warnings: ${serialWarnings}`);
      if (firstReason) summary.push(`First issue: ${firstReason}`);
      setStatus(summary.join(" • "));
    });
  } catch (err) {
    setStatus(`Error: ${err.message || String(err)}`);
  }
}

async function undoLastConversion() {
  if (!lastSnapshot) return;
  try {
    await Excel.run(async (context) => {
      const sheet = context.workbook.worksheets.getItem(lastSnapshot.sheetName);
      for (const entry of lastSnapshot.entries) {
        const r = sheet.getRange(entry.address);
        r.numberFormat = entry.numberFormat;
        r.values = entry.values;
      }
      await context.sync();
      lastSnapshot = null;
      document.getElementById("undoBtn").disabled = true;
      setStatus("Undid last conversion.");
    });
  } catch (err) {
    setStatus(`Undo failed: ${err.message || String(err)}`);
  }
}
