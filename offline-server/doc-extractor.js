const fs = require("fs");
const path = require("path");
const os = require("os");
const zlib = require("zlib");
const crypto = require("crypto");
const { spawn } = require("child_process");

const TESSDATA_DIR = path.join(__dirname, "tessdata");
let _tesseractPkg = null;
function loadTesseractPkg() {
  if (_tesseractPkg !== null) return _tesseractPkg || null;
  try {
    _tesseractPkg = require("tesseract.js");
  } catch (_e) {
    _tesseractPkg = false;
  }
  return _tesseractPkg || null;
}

function getLocalVieTessdataSpec() {
  const gzPath = path.join(TESSDATA_DIR, "vie.traineddata.gz");
  if (fs.existsSync(gzPath)) return { available: true, gzip: true, langPath: TESSDATA_DIR };
  const rawPath = path.join(TESSDATA_DIR, "vie.traineddata");
  if (fs.existsSync(rawPath)) return { available: true, gzip: false, langPath: TESSDATA_DIR };
  return { available: false, gzip: true, langPath: TESSDATA_DIR };
}

async function runTesseractViOcrOnPages(pages) {
  const list = (Array.isArray(pages) ? pages : []).filter((p) => p && (p.pngBase64 || p.imageBase64));
  if (list.length === 0) return { available: false, pages: [] };
  const pkg = loadTesseractPkg();
  const spec = getLocalVieTessdataSpec();
  if (!pkg || typeof pkg.createWorker !== "function" || !spec.available) {
    return { available: false, pages: [] };
  }

  let worker = null;
  try {
    worker = await pkg.createWorker("vie", 1, {
      langPath: spec.langPath,
      cacheMethod: "none",
      gzip: spec.gzip
    });
    const outPages = [];
    for (let i = 0; i < list.length; i++) {
      const p = list[i];
      const b64 = String(p.pngBase64 || p.imageBase64 || "");
      const imgBuf = Buffer.from(b64, "base64");
      if (imgBuf.length === 0) {
        outPages.push({ page: p.page || i + 1, text: "" });
        continue;
      }
      const res = await worker.recognize(imgBuf);
      const txt = String(res && res.data && res.data.text ? res.data.text : "")
        .replace(/\r/g, "")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
      outPages.push({ page: p.page || i + 1, text: txt });
    }
    return { available: true, pages: outPages };
  } finally {
    if (worker && typeof worker.terminate === "function") {
      try {
        await worker.terminate();
      } catch (_e) {}
    }
  }
}

function decodeXmlEntities(str) {
  return String(str || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&amp;/g, "&");
}

function decodeSmartTextBuffer(buf) {
  if (!Buffer.isBuffer(buf) || buf.length === 0) return "";
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return buf.slice(2).toString("utf16le");
  }
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) {
    const swapped = Buffer.alloc(buf.length - 2);
    for (let i = 2; i + 1 < buf.length; i += 2) {
      swapped[i - 2] = buf[i + 1];
      swapped[i - 1] = buf[i];
    }
    return swapped.toString("utf16le");
  }
  let txt = buf.toString("utf8");
  if (txt.charCodeAt(0) === 0xfeff) txt = txt.slice(1);
  return txt;
}

// ============================================================================
// 1. BỘ ĐỌC ZIP PHỤC HỒI LỖI (HỖ TRỢ CẢ TỆP .DOCX/.XLSX LỖI EOCD TỪ WPS/EOFFICE)
// ============================================================================
function readResilientZipEntries(buf, maxExpandedBytes = 60 * 1024 * 1024) {
  const entries = new Map();
  if (!Buffer.isBuffer(buf) || buf.length < 22) return entries;

  let totalExpanded = 0;
  const inflateEntry = (compMethod, rawSlice) => {
    if (compMethod === 0) return rawSlice;
    if (compMethod === 8) {
      return zlib.inflateRawSync(rawSlice, { maxOutputLength: maxExpandedBytes - totalExpanded });
    }
    return null;
  };

  // Cách 1: Dò ngược Central Directory End Record (0x06054b50)
  let eocdOffset = -1;
  const minSearch = Math.max(0, buf.length - 65558);
  for (let i = buf.length - 22; i >= minSearch; i--) {
    if (buf[i] === 0x50 && buf[i + 1] === 0x4b && buf[i + 2] === 0x05 && buf[i + 3] === 0x06) {
      eocdOffset = i;
      break;
    }
  }

  if (eocdOffset >= 0) {
    try {
      const totalEntries = buf.readUInt16LE(eocdOffset + 10);
      const cdSize = buf.readUInt32LE(eocdOffset + 12);
      const cdOffset = buf.readUInt32LE(eocdOffset + 16);
      if (cdOffset + cdSize <= buf.length) {
        let ptr = cdOffset;
        for (let idx = 0; idx < totalEntries && ptr + 46 <= buf.length; idx++) {
          if (buf.readUInt32LE(ptr) !== 0x02014b50) break;
          const compMethod = buf.readUInt16LE(ptr + 10);
          const compSize = buf.readUInt32LE(ptr + 20);
          const nameLen = buf.readUInt16LE(ptr + 28);
          const extraLen = buf.readUInt16LE(ptr + 30);
          const commentLen = buf.readUInt16LE(ptr + 32);
          const localHdrOffset = buf.readUInt32LE(ptr + 42);
          const entryName = buf.slice(ptr + 46, ptr + 46 + nameLen).toString("utf8").replace(/\\/g, "/");
          ptr += 46 + nameLen + extraLen + commentLen;

          if (!entryName || entryName.endsWith("/")) continue;
          if (localHdrOffset + 30 > buf.length) continue;
          if (buf.readUInt32LE(localHdrOffset) !== 0x04034b50) continue;
          const lNameLen = buf.readUInt16LE(localHdrOffset + 26);
          const lExtraLen = buf.readUInt16LE(localHdrOffset + 28);
          const dataStart = localHdrOffset + 30 + lNameLen + lExtraLen;
          if (dataStart + compSize > buf.length) continue;

          try {
            const out = inflateEntry(compMethod, buf.slice(dataStart, dataStart + compSize));
            if (out) {
              totalExpanded += out.length;
              entries.set(entryName, out);
              if (totalExpanded >= maxExpandedBytes) break;
            }
          } catch (_e) {}
        }
      }
    } catch (_err) {}
  }

  // Cách 2 (Phục hồi khẩn cấp khi mất/hỏng EOCD): Quét tuần tự Local File Header (0x04034b50)
  if (entries.size === 0) {
    let pos = 0;
    while (pos + 30 <= buf.length && totalExpanded < maxExpandedBytes) {
      if (buf[pos] !== 0x50 || buf[pos + 1] !== 0x4b || buf[pos + 2] !== 0x03 || buf[pos + 3] !== 0x04) {
        pos++;
        continue;
      }
      const flags = buf.readUInt16LE(pos + 6);
      const compMethod = buf.readUInt16LE(pos + 8);
      const compSize = buf.readUInt32LE(pos + 18);
      const nameLen = buf.readUInt16LE(pos + 26);
      const extraLen = buf.readUInt16LE(pos + 28);
      const dataStart = pos + 30 + nameLen + extraLen;
      if (dataStart > buf.length) break;
      const entryName = buf.slice(pos + 30, pos + 30 + nameLen).toString("utf8").replace(/\\/g, "/");

      if (compSize > 0 && dataStart + compSize <= buf.length && !(flags & 0x08)) {
        try {
          const out = inflateEntry(compMethod, buf.slice(dataStart, dataStart + compSize));
          if (out && entryName && !entryName.endsWith("/")) {
            totalExpanded += out.length;
            entries.set(entryName, out);
          }
        } catch (_e) {}
        pos = dataStart + compSize;
      } else {
        pos = dataStart + Math.max(1, compSize);
      }
    }
  }

  return entries;
}

function getZipText(entries, targetName) {
  const low = targetName.toLowerCase();
  for (const [k, v] of entries.entries()) {
    if (k.toLowerCase() === low) return v.toString("utf8");
  }
  return "";
}

function formatRowsAsMarkdownTable(rows) {
  const cleanRows = (rows || [])
    .map((r) => r.map((c) => String(c || "").replace(/\r?\n+/g, " ").replace(/\|/g, "\\|").trim()))
    .filter((r) => r.some(Boolean));
  if (cleanRows.length === 0) return "";
  const colCount = Math.max(...cleanRows.map((r) => r.length));
  if (colCount === 0) return "";
  const padRow = (r) => {
    const copy = r.slice();
    while (copy.length < colCount) copy.push("");
    return copy;
  };
  const header = padRow(cleanRows[0]);
  const sep = header.map(() => "---");
  const lines = [
    `| ${header.join(" | ")} |`,
    `| ${sep.join(" | ")} |`
  ];
  for (let i = 1; i < cleanRows.length; i++) {
    lines.push(`| ${padRow(cleanRows[i]).join(" | ")} |`);
  }
  return lines.join("\n");
}

// ============================================================================
// 2. TRÍCH XUẤT WORD (.DOCX / .DOCM / .DOTX)
// ============================================================================
function extractParagraphTextFromWordXml(pXml) {
  let out = "";
  const tokenRe = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\b[^>]*\/>|<w:br\b[^>]*\/>/g;
  let m;
  while ((m = tokenRe.exec(pXml)) !== null) {
    if (m[1] !== undefined) out += decodeXmlEntities(m[1]);
    else if (m[0].startsWith("<w:tab")) out += "\t";
    else out += "\n";
  }
  return out.replace(/[ \t]+/g, " ").trim();
}

function findMatchingTopLevelTags(xml, tagNames) {
  const results = [];
  const tagSet = new Set(tagNames);
  const anyTagRe = /<(\/?)(w:[a-zA-Z0-9]+)(?:\s[^>]*?)?(\/?)>/g;
  let depth = 0;
  let currentTag = "";
  let startIdx = -1;
  let m;
  while ((m = anyTagRe.exec(xml)) !== null) {
    const isClose = m[1] === "/";
    const tName = m[2];
    const isSelfClose = m[3] === "/";
    if (!tagSet.has(tName)) continue;

    if (!isClose && !isSelfClose) {
      if (depth === 0) {
        currentTag = tName;
        startIdx = m.index;
      }
      if (tName === currentTag) depth++;
    } else if (!isClose && isSelfClose && depth === 0) {
      results.push({ tag: tName, xml: m[0] });
    } else if (isClose && tName === currentTag && depth > 0) {
      depth--;
      if (depth === 0) {
        results.push({ tag: currentTag, xml: xml.slice(startIdx, m.index + m[0].length) });
        currentTag = "";
        startIdx = -1;
      }
    }
  }
  return results;
}

function extractDocxBuffer(buf) {
  const entries = readResilientZipEntries(buf);
  const docXml = getZipText(entries, "word/document.xml");
  if (!docXml) {
    throw new Error("Tệp .docx không hợp lệ hoặc bị hỏng nặng (không tìm thấy word/document.xml).");
  }

  const bodyMatch = docXml.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/);
  const bodyXml = bodyMatch ? bodyMatch[1] : docXml;
  const blocks = findMatchingTopLevelTags(bodyXml, ["w:p", "w:tbl"]);

  const outBlocks = [];
  const tables = [];

  for (const blk of blocks) {
    if (blk.tag === "w:p") {
      const txt = extractParagraphTextFromWordXml(blk.xml);
      if (txt) outBlocks.push(txt);
    } else if (blk.tag === "w:tbl") {
      const trBlocks = findMatchingTopLevelTags(blk.xml.replace(/^<w:tbl\b[^>]*>|<\/w:tbl>$/g, ""), ["w:tr"]);
      const rows = [];
      for (const tr of trBlocks) {
        const tcBlocks = findMatchingTopLevelTags(tr.xml.replace(/^<w:tr\b[^>]*>|<\/w:tr>$/g, ""), ["w:tc"]);
        const cells = tcBlocks.map((tc) => {
          const pList = findMatchingTopLevelTags(tc.xml.replace(/^<w:tc\b[^>]*>|<\/w:tc>$/g, ""), ["w:p"]);
          return pList.map((p) => extractParagraphTextFromWordXml(p.xml)).filter(Boolean).join(" / ");
        });
        if (cells.some(Boolean)) rows.push(cells);
      }
      if (rows.length > 0) {
        tables.push({ rows });
        outBlocks.push(formatRowsAsMarkdownTable(rows));
      }
    }
  }

  return {
    text: outBlocks.join("\n\n"),
    tables,
    pageCount: 1,
    needsOcr: false
  };
}

// ============================================================================
// 3. TRÍCH XUẤT EXCEL (.XLSX / .XLSM) — GIỮ CẤU TRÚC BẢNG & NGÀY THÁNG EXCEL
// ============================================================================
function excelColToIndex(colLetters) {
  let idx = 0;
  const up = String(colLetters || "").toUpperCase();
  for (let i = 0; i < up.length; i++) {
    idx = idx * 26 + (up.charCodeAt(i) - 64);
  }
  return Math.max(0, idx - 1);
}

function formatExcelDateSerial(serial) {
  const days = Math.floor(Number(serial));
  if (!Number.isFinite(days) || days < 1000 || days > 80000) return String(serial);
  const utcMs = (days - 25569) * 86400 * 1000;
  const d = new Date(utcMs);
  const dd = String(d.getUTCDate()).padStart(2, "0");
  const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
  const yyyy = d.getUTCFullYear();
  return `${dd}/${mm}/${yyyy}`;
}

function extractXlsxBuffer(buf) {
  const entries = readResilientZipEntries(buf);
  const sharedXml = getZipText(entries, "xl/sharedStrings.xml");
  const stylesXml = getZipText(entries, "xl/styles.xml");
  const wbXml = getZipText(entries, "xl/workbook.xml");
  const relsXml = getZipText(entries, "xl/_rels/workbook.xml.rels");

  const sharedStrings = [];
  if (sharedXml) {
    const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
    let m;
    while ((m = siRe.exec(sharedXml)) !== null) {
      let s = "";
      const tRe = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
      let tm;
      while ((tm = tRe.exec(m[1])) !== null) s += decodeXmlEntities(tm[1]);
      sharedStrings.push(s);
    }
  }

  // Nhận diện style ngày tháng trong Excel
  const dateStyleIndices = new Set();
  if (stylesXml) {
    const customDateFmtIds = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);
    const numFmtRe = /<numFmt\b[^>]*numFmtId="(\d+)"[^>]*formatCode="([^"]*)"/g;
    let nm;
    while ((nm = numFmtRe.exec(stylesXml)) !== null) {
      const id = Number(nm[1]);
      const code = decodeXmlEntities(nm[2]).replace(/\[[^\]]*\]/g, "");
      if (/[dmyDMY]/.test(code) && !/[#0]/.test(code)) customDateFmtIds.add(id);
    }
    const cellXfsMatch = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
    if (cellXfsMatch) {
      const xfRe = /<xf\b([^>]*)\/?>/g;
      let xm;
      let xfIdx = 0;
      while ((xm = xfRe.exec(cellXfsMatch[1])) !== null) {
        const nfMatch = xm[1].match(/numFmtId="(\d+)"/);
        if (nfMatch && customDateFmtIds.has(Number(nfMatch[1]))) {
          dateStyleIndices.add(xfIdx);
        }
        xfIdx++;
      }
    }
  }

  const relMap = new Map();
  if (relsXml) {
    const relRe = /<Relationship\b[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"/g;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      let target = rm[2].replace(/^\/+/, "");
      if (!target.startsWith("xl/")) target = "xl/" + target.replace(/^\.\.\//, "");
      relMap.set(rm[1], target);
    }
  }

  const sheetMetas = [];
  if (wbXml) {
    const shRe = /<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"/g;
    let sm;
    while ((sm = shRe.exec(wbXml)) !== null) {
      const pathInZip = relMap.get(sm[2]) || `xl/worksheets/sheet${sheetMetas.length + 1}.xml`;
      sheetMetas.push({ name: decodeXmlEntities(sm[1]), path: pathInZip });
    }
  }
  if (sheetMetas.length === 0) {
    for (const k of entries.keys()) {
      if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(k)) {
        sheetMetas.push({ name: path.basename(k, ".xml"), path: k });
      }
    }
  }

  const outSections = [];
  const tables = [];

  for (const sh of sheetMetas) {
    const xml = getZipText(entries, sh.path);
    if (!xml) continue;
    const rows = [];
    const rowRe = /<row\b[^>]*>([\s\S]*?)<\/row>/g;
    let rm;
    while ((rm = rowRe.exec(xml)) !== null) {
      const rowCells = [];
      const cRe = /<c\b([^>]*)>([\s\S]*?)<\/c>/g;
      let cm;
      while ((cm = cRe.exec(rm[1])) !== null) {
        const attrs = cm[1];
        const inner = cm[2];
        const refM = attrs.match(/\br="([A-Z]+)\d+"/i);
        const colIdx = refM ? excelColToIndex(refM[1]) : rowCells.length;
        const typeM = attrs.match(/\bt="([^"]+)"/);
        const styleM = attrs.match(/\bs="(\d+)"/);
        const cellType = typeM ? typeM[1] : "";
        const styleIdx = styleM ? Number(styleM[1]) : -1;

        let val = "";
        if (cellType === "inlineStr") {
          const tM = inner.match(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/);
          val = tM ? decodeXmlEntities(tM[1]) : "";
        } else {
          const vM = inner.match(/<v>([\s\S]*?)<\/v>/);
          const rawV = vM ? decodeXmlEntities(vM[1]).trim() : "";
          if (cellType === "s") {
            val = sharedStrings[Number(rawV)] ?? rawV;
          } else if (cellType === "b") {
            val = rawV === "1" ? "TRUE" : "FALSE";
          } else if (!cellType && styleIdx >= 0 && dateStyleIndices.has(styleIdx) && rawV && !isNaN(Number(rawV))) {
            val = formatExcelDateSerial(Number(rawV));
          } else {
            val = rawV;
          }
        }
        while (rowCells.length <= colIdx) rowCells.push("");
        rowCells[colIdx] = val;
      }
      while (rowCells.length > 0 && !String(rowCells[rowCells.length - 1] || "").trim()) {
        rowCells.pop();
      }
      if (rowCells.some((c) => String(c || "").trim())) {
        rows.push(rowCells);
      }
    }
    if (rows.length > 0) {
      tables.push({ sheetName: sh.name, rows });
      outSections.push(`### Sheet: ${sh.name}\n${formatRowsAsMarkdownTable(rows)}`);
    }
  }

  return {
    text: outSections.join("\n\n"),
    tables,
    pageCount: sheetMetas.length || 1,
    needsOcr: false
  };
}

// ============================================================================
// 4. TRÍCH XUẤT POWERPOINT (.PPTX) & OPENDOCUMENT (.ODT / .ODS / .ODP)
// ============================================================================
function extractPptxBuffer(buf) {
  const entries = readResilientZipEntries(buf);
  const slideKeys = Array.from(entries.keys())
    .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
    .sort((a, b) => {
      const na = Number((a.match(/slide(\d+)\.xml/i) || [])[1] || 0);
      const nb = Number((b.match(/slide(\d+)\.xml/i) || [])[1] || 0);
      return na - nb;
    });

  const sections = [];
  slideKeys.forEach((k, idx) => {
    const xml = getZipText(entries, k);
    const paras = [];
    const pRe = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
    let pm;
    while ((pm = pRe.exec(xml)) !== null) {
      let line = "";
      const tRe = /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g;
      let tm;
      while ((tm = tRe.exec(pm[1])) !== null) line += decodeXmlEntities(tm[1]);
      if (line.trim()) paras.push(line.trim());
    }
    if (paras.length > 0) {
      sections.push(`### Slide ${idx + 1}\n${paras.join("\n")}`);
    }
  });

  return {
    text: sections.join("\n\n"),
    tables: [],
    pageCount: slideKeys.length || 1,
    needsOcr: false
  };
}

function extractOdfBuffer(buf) {
  const entries = readResilientZipEntries(buf);
  const xml = getZipText(entries, "content.xml");
  if (!xml) throw new Error("Không tìm thấy content.xml trong tệp OpenDocument.");
  const cleaned = xml
    .replace(/<text:tab\b[^>]*\/>/g, "\t")
    .replace(/<text:line-break\b[^>]*\/>/g, "\n")
    .replace(/<\/text:p>|<\/text:h>|<\/table:table-row>/g, "\n")
    .replace(/<\/table:table-cell>/g, " | ")
    .replace(/<[^>]+>/g, "");
  return {
    text: decodeXmlEntities(cleaned).replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim(),
    tables: [],
    pageCount: 1,
    needsOcr: false
  };
}

// ============================================================================
// 5. TRÍCH XUẤT CSV / TSV / HTML / RTF / TXT / JSON / XML
// ============================================================================
function parseCsvToRows(text) {
  const lines = String(text || "").split(/\r?\n/).filter((l) => l.trim());
  if (lines.length === 0) return [];
  const sample = lines.slice(0, 5).join("\n");
  const tabCnt = (sample.match(/\t/g) || []).length;
  const semiCnt = (sample.match(/;/g) || []).length;
  const commaCnt = (sample.match(/,/g) || []).length;
  const delim = tabCnt > commaCnt && tabCnt >= semiCnt ? "\t" : semiCnt > commaCnt ? ";" : ",";

  const rows = [];
  for (const line of lines) {
    const row = [];
    let cur = "";
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === delim && !inQuotes) {
        row.push(cur.trim());
        cur = "";
      } else {
        cur += ch;
      }
    }
    row.push(cur.trim());
    rows.push(row);
  }
  return rows;
}

function extractRtfText(raw) {
  let s = String(raw || "");
  s = s.replace(/\\par\b|\\line\b/g, "\n").replace(/\\tab\b/g, "\t");
  s = s.replace(/\\u(-?\d+)\??/g, (_, code) => {
    const n = Number(code);
    const cp = n < 0 ? n + 65536 : n;
    return cp >= 32 ? String.fromCodePoint(cp) : "";
  });
  s = s.replace(/\\'([0-9a-fA-F]{2})/g, (_, hex) => Buffer.from([parseInt(hex, 16)]).toString("latin1"));
  s = s.replace(/\{\\(?:fonttbl|colortbl|stylesheet|info|pict)[\s\S]*?\}/g, "");
  s = s.replace(/\\[a-zA-Z]+-?\d*\s?/g, "");
  s = s.replace(/[{}]/g, "");
  return s.replace(/\r?\n{3,}/g, "\n\n").trim();
}

function extractHtmlText(raw) {
  const s = String(raw || "")
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "")
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|div|tr|li|h[1-6])>/gi, "\n")
    .replace(/<\/t[dh]>/gi, " | ")
    .replace(/<[^>]+>/g, "");
  return decodeXmlEntities(s).replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();
}

// ============================================================================
// 6. TRÍCH XUẤT PDF LỚP CHỮ + KẾT XUẤT ẢNH PDF & OCR NGOẠI TUYẾN QUA WINRT
// ============================================================================
function decodePdfLiteralString(str) {
  let out = "";
  for (let i = 0; i < str.length; i++) {
    const c = str[i];
    if (c === "\\" && i + 1 < str.length) {
      const nx = str[++i];
      if (nx === "n") out += "\n";
      else if (nx === "r") out += "\r";
      else if (nx === "t") out += "\t";
      else if (/[0-7]/.test(nx)) {
        let oct = nx;
        if (i + 1 < str.length && /[0-7]/.test(str[i + 1])) oct += str[++i];
        if (i + 1 < str.length && /[0-7]/.test(str[i + 1])) oct += str[++i];
        out += String.fromCharCode(parseInt(oct, 8));
      } else out += nx;
    } else {
      out += c;
    }
  }
  if (out.length >= 2 && out.charCodeAt(0) === 0xfe && out.charCodeAt(1) === 0xff) {
    let u = "";
    for (let j = 2; j + 1 < out.length; j += 2) {
      u += String.fromCharCode((out.charCodeAt(j) << 8) | out.charCodeAt(j + 1));
    }
    return u;
  }
  return out;
}

function decodePdfHexString(hexStr) {
  const clean = hexStr.replace(/\s+/g, "");
  const padded = clean.length % 2 === 1 ? clean + "0" : clean;
  const bytes = Buffer.from(padded, "hex");
  if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    let u = "";
    for (let i = 2; i + 1 < bytes.length; i += 2) {
      u += String.fromCharCode((bytes[i] << 8) | bytes[i + 1]);
    }
    return u;
  }
  return bytes.toString("latin1");
}

function extractTextFromPdfContentStream(contentStr) {
  const chunks = [];
  const btRe = /BT\b([\s\S]*?)ET\b/g;
  let bm;
  while ((bm = btRe.exec(contentStr)) !== null) {
    const blk = bm[1];
    const opRe = /\((?:\\.|[^\\()])*\)\s*Tj|<([0-9A-Fa-f\s]+)>\s*Tj|\[([\s\S]*?)\]\s*TJ/g;
    let om;
    const lineParts = [];
    while ((om = opRe.exec(blk)) !== null) {
      if (om[1] !== undefined) {
        lineParts.push(decodePdfHexString(om[1]));
      } else if (om[2] !== undefined) {
        const arrStr = om[2];
        const subRe = /\(((?:\\.|[^\\()])*)\)|<([0-9A-Fa-f\s]+)>/g;
        let sm;
        while ((sm = subRe.exec(arrStr)) !== null) {
          if (sm[1] !== undefined) lineParts.push(decodePdfLiteralString(sm[1]));
          else if (sm[2] !== undefined) lineParts.push(decodePdfHexString(sm[2]));
        }
      } else {
        const litM = om[0].match(/^\(((?:\\.|[^\\()])*)\)/);
        if (litM) lineParts.push(decodePdfLiteralString(litM[1]));
      }
    }
    const joined = lineParts.join("").replace(/\x00/g, "").trim();
    if (joined) chunks.push(joined);
  }
  return chunks.join("\n");
}

function extractPdfDigitalText(buf) {
  const latin = buf.toString("latin1");
  const pageMatches = latin.match(/\/Type\s*\/Page\b(?!s)/g);
  const pageCount = pageMatches ? pageMatches.length : 1;

  const extractedParts = [];
  let streamPos = 0;
  while (true) {
    const sIdx = latin.indexOf("stream", streamPos);
    if (sIdx < 0) break;
    const eIdx = latin.indexOf("endstream", sIdx + 6);
    if (eIdx < 0) break;

    const headerBack = latin.slice(Math.max(0, sIdx - 260), sIdx);
    let dataStart = sIdx + 6;
    if (latin[dataStart] === "\r" && latin[dataStart + 1] === "\n") dataStart += 2;
    else if (latin[dataStart] === "\n" || latin[dataStart] === "\r") dataStart += 1;

    let dataEnd = eIdx;
    if (latin[dataEnd - 2] === "\r" && latin[dataEnd - 1] === "\n") dataEnd -= 2;
    else if (latin[dataEnd - 1] === "\n" || latin[dataEnd - 1] === "\r") dataEnd -= 1;

    if (dataEnd > dataStart && dataEnd - dataStart < 15 * 1024 * 1024 && !/\/Subtype\s*\/Image/.test(headerBack)) {
      const rawSlice = buf.slice(dataStart, dataEnd);
      let decoded = null;
      if (/\/FlateDecode\b/.test(headerBack)) {
        try {
          decoded = zlib.inflateSync(rawSlice).toString("latin1");
        } catch (_e1) {
          try {
            decoded = zlib.inflateRawSync(rawSlice).toString("latin1");
          } catch (_e2) {}
        }
      } else if (!/\/Filter\b/.test(headerBack)) {
        decoded = rawSlice.toString("latin1");
      }
      if (decoded && decoded.includes("BT") && decoded.includes("ET")) {
        const txt = extractTextFromPdfContentStream(decoded);
        if (txt) extractedParts.push(txt);
      }
    }
    streamPos = eIdx + 9;
  }

  const combined = extractedParts.join("\n").replace(/[ \t]+/g, " ").replace(/\n{3,}/g, "\n\n").trim();
  // Kiểm tra chất lượng lớp chữ: nếu quá ngắn so với số trang hoặc bị lỗi CID/garbled -> đánh dấu cần OCR
  const validChars = (combined.match(/[a-zA-ZÀ-ỹ0-9]/g) || []).length;
  const weirdChars = (combined.match(/[\x01-\x08\x0E-\x1F\uFFFD]/g) || []).length;
  const avgValidPerPage = validChars / Math.max(1, pageCount);
  const needsOcr = avgValidPerPage < 45 || weirdChars > validChars * 0.15;

  return {
    text: combined,
    pageCount,
    needsOcr
  };
}

function runPowerShellJson(psScript, timeoutMs = 45000) {
  return new Promise((resolve, reject) => {
    const encoded = Buffer.from(psScript, "utf16le").toString("base64");
    const child = spawn("powershell.exe", ["-NoProfile", "-NonInteractive", "-STA", "-EncodedCommand", encoded], {
      windowsHide: true
    });
    const outChunks = [];
    const errChunks = [];
    let finished = false;

    const timer = setTimeout(() => {
      if (!finished) {
        finished = true;
        try { child.kill(); } catch (_e) {}
        reject(new Error("Quá thời gian xử lý cục bộ PowerShell."));
      }
    }, timeoutMs);

    child.stdout.on("data", (d) => outChunks.push(d));
    child.stderr.on("data", (d) => errChunks.push(d));
    child.on("error", (err) => {
      if (!finished) {
        finished = true;
        clearTimeout(timer);
        reject(err);
      }
    });
    child.on("close", (code) => {
      if (finished) return;
      finished = true;
      clearTimeout(timer);
      const outStr = Buffer.concat(outChunks).toString("utf8").trim();
      if (!outStr && code !== 0) {
        const errStr = Buffer.concat(errChunks).toString("utf8").trim();
        return reject(new Error(errStr || `PowerShell thoát với mã ${code}`));
      }
      try {
        const lastBrace = outStr.indexOf("{");
        const parsed = JSON.parse(lastBrace >= 0 ? outStr.slice(lastBrace) : outStr);
        resolve(parsed);
      } catch (e) {
        reject(new Error("Không đọc được JSON trả về từ trình xử lý cục bộ: " + e.message));
      }
    });
  });
}

async function renderAndWinRtOcrFile(buf, ext, opts = {}) {
  const maxPages = Math.max(1, Math.min(200, Number(opts.maxPages) || 25));
  const startPage = Math.max(1, Number(opts.startPage) || 1);
  const includeImages = Boolean(opts.includeImages);
  const targetWidth = Math.max(900, Math.min(2400, Number(opts.renderWidth) || 1500));

  const tmpFile = path.join(os.tmpdir(), `pcdt_doc_${crypto.randomBytes(6).toString("hex")}${ext}`);
  fs.writeFileSync(tmpFile, buf);

  const safePath = tmpFile.replace(/'/g, "''");
  const isPdf = ext.toLowerCase() === ".pdf";

  const psScript = `
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation\`1'
})[0]
function AwaitOp($op, [Type]$resType) {
  $m = $asTaskGeneric.MakeGenericMethod($resType)
  $t = $m.Invoke($null, @($op))
  $t.Wait(-1) | Out-Null
  return $t.Result
}
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
})[0]
function AwaitAct($act) {
  $t = $asTaskAction.Invoke($null, @($act))
  $t.Wait(-1) | Out-Null
}

$langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
$viLang = $langs | Where-Object { $_.LanguageTag -match '^vi' } | Select-Object -First 1
$ocrEngine = if ($viLang) { [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($viLang) } else { [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
$hasVi = [bool]($null -ne $viLang)

$file = AwaitOp ([Windows.Storage.StorageFile]::GetFileFromPathAsync('${safePath}')) ([Windows.Storage.StorageFile])
$pagesOut = @()
$totalPages = 1

if (${isPdf ? "$true" : "$false"}) {
  $pdf = AwaitOp ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
  $totalPages = [int]$pdf.PageCount
  $fromIdx = [Math]::Max(0, ${startPage - 1})
  $toIdx = [Math]::Min($totalPages - 1, $fromIdx + ${maxPages} - 1)
  for ($i = $fromIdx; $i -le $toIdx; $i++) {
    $page = $pdf.GetPage([uint32]$i)
    $mem = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
    $ropts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
    $ratio = $page.Size.Height / [Math]::Max(1.0, $page.Size.Width)
    $ropts.DestinationWidth = [uint32]${targetWidth}
    $ropts.DestinationHeight = [uint32]([Math]::Round(${targetWidth} * $ratio))
    AwaitAct ($page.RenderToStreamAsync($mem, $ropts))
    $mem.Seek(0)

    $txt = ''
    if ($ocrEngine) {
      $dec = AwaitOp ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($mem)) ([Windows.Graphics.Imaging.BitmapDecoder])
      $bmp = AwaitOp ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
      $ocrRes = AwaitOp ($ocrEngine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
      $txt = ($ocrRes.Lines | ForEach-Object { $_.Text }) -join "\`n"
    }

    $b64 = ''
    if (${includeImages ? "$true" : "$false"}) {
      $mem.Seek(0)
      $netStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($mem)
      $ms = New-Object System.IO.MemoryStream
      $netStream.CopyTo($ms)
      $b64 = [Convert]::ToBase64String($ms.ToArray())
      $ms.Dispose()
    }
    $mem.Dispose()
    $page.Dispose()
    $pagesOut += @{ page = ($i + 1); text = $txt; pngBase64 = $b64 }
  }
} else {
  $stream = AwaitOp ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
  $txt = ''
  if ($ocrEngine) {
    $dec = AwaitOp ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $bmp = AwaitOp ($dec.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
    $ocrRes = AwaitOp ($ocrEngine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    $txt = ($ocrRes.Lines | ForEach-Object { $_.Text }) -join "\`n"
  }
  $b64 = ''
  if (${includeImages ? "$true" : "$false"}) {
    $b64 = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes('${safePath}'))
  }
  $stream.Dispose()
  $pagesOut += @{ page = 1; text = $txt; pngBase64 = $b64 }
}

$outObj = @{ totalPages = $totalPages; hasViWinRtOcr = $hasVi; pages = $pagesOut }
[Console]::WriteLine(($outObj | ConvertTo-Json -Depth 5 -Compress))
`;

  try {
    return await runPowerShellJson(psScript, 90000);
  } finally {
    try { fs.unlinkSync(tmpFile); } catch (_e) {}
  }
}

// ============================================================================
// 7. TRÍCH XUẤT ĐỊNH DẠNG OFFICE CŨ (.DOC / .XLS / .PPT) QUA OFFICE COM
// ============================================================================
async function extractLegacyOfficeViaCom(buf, ext) {
  const tmpFile = path.join(os.tmpdir(), `pcdt_leg_${crypto.randomBytes(6).toString("hex")}${ext}`);
  fs.writeFileSync(tmpFile, buf);
  const safePath = tmpFile.replace(/'/g, "''");
  const lowExt = ext.toLowerCase();

  let psBody = "";
  if (lowExt === ".doc") {
    psBody = `
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open('${safePath}', $false, $true)
  $txt = $doc.Content.Text
  $doc.Close($false)
  @{ text = $txt } | ConvertTo-Json -Compress
} finally {
  $word.Quit()
}`;
  } else if (lowExt === ".xls") {
    psBody = `
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
  $wb = $excel.Workbooks.Open('${safePath}', 0, $true)
  $parts = @()
  foreach ($sh in $wb.Worksheets) {
    $ur = $sh.UsedRange
    $rCnt = [Math]::Min(300, $ur.Rows.Count)
    $cCnt = [Math]::Min(30, $ur.Columns.Count)
    $lines = @("### Sheet: " + $sh.Name)
    for ($r = 1; $r -le $rCnt; $r++) {
      $vals = @()
      for ($c = 1; $c -le $cCnt; $c++) {
        $vals += [string]$ur.Cells.Item($r, $c).Text
      }
      if (($vals -join '').Trim().Length -gt 0) {
        $lines += ('| ' + ($vals -join ' | ') + ' |')
      }
    }
    $parts += ($lines -join "\`n")
  }
  $wb.Close($false)
  @{ text = ($parts -join "\`n\`n") } | ConvertTo-Json -Compress
} finally {
  $excel.Quit()
}`;
  } else {
    psBody = `
$ppt = New-Object -ComObject PowerPoint.Application
try {
  $pres = $ppt.Presentations.Open('${safePath}', -1, 0, 0)
  $parts = @()
  $idx = 1
  foreach ($sl in $pres.Slides) {
    $lines = @("### Slide " + $idx)
    foreach ($sh in $sl.Shapes) {
      if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
        $lines += $sh.TextFrame.TextRange.Text
      }
    }
    $parts += ($lines -join "\`n")
    $idx++
  }
  $pres.Close()
  @{ text = ($parts -join "\`n\`n") } | ConvertTo-Json -Compress
} finally {
  $ppt.Quit()
}`;
  }

  const fullPs = `[Console]::OutputEncoding = [System.Text.Encoding]::UTF8\n$ErrorActionPreference = 'Stop'\n${psBody}`;
  try {
    const res = await runPowerShellJson(fullPs, 35000);
    return { text: String(res.text || "").replace(/\r/g, "\n").trim(), tables: [], pageCount: 1, needsOcr: false };
  } finally {
    try { fs.unlinkSync(tmpFile); } catch (_e) {}
  }
}

// ============================================================================
// 8. ĐIỂM VÀO THỐNG NHẤT: EXTRACT SINGLE FILE
// ============================================================================
async function extractSingleFile({ name, base64, forceOcr = false, maxOcrPages = 30, includePageImages = false }) {
  const fileName = String(name || "tai-lieu.txt").trim();
  const ext = path.extname(fileName).toLowerCase();
  const buf = Buffer.from(String(base64 || ""), "base64");

  if (buf.length === 0) {
    return { name: fileName, ext, text: "", tables: [], pageCount: 0, needsOcr: false, warning: "Tệp rỗng." };
  }

  if ([".docx", ".docm", ".dotx"].includes(ext)) {
    return { name: fileName, ext, ...extractDocxBuffer(buf) };
  }
  if ([".xlsx", ".xlsm"].includes(ext)) {
    return { name: fileName, ext, ...extractXlsxBuffer(buf) };
  }
  if ([".pptx", ".ppsx", ".pptm"].includes(ext)) {
    return { name: fileName, ext, ...extractPptxBuffer(buf) };
  }
  if ([".odt", ".ods", ".odp"].includes(ext)) {
    return { name: fileName, ext, ...extractOdfBuffer(buf) };
  }
  if ([".csv", ".tsv"].includes(ext)) {
    const raw = decodeSmartTextBuffer(buf);
    const rows = parseCsvToRows(raw);
    return {
      name: fileName,
      ext,
      text: formatRowsAsMarkdownTable(rows),
      tables: rows.length ? [{ rows }] : [],
      pageCount: 1,
      needsOcr: false
    };
  }
  if (ext === ".rtf") {
    return { name: fileName, ext, text: extractRtfText(buf.toString("latin1")), tables: [], pageCount: 1, needsOcr: false };
  }
  if ([".html", ".htm", ".mht"].includes(ext)) {
    return { name: fileName, ext, text: extractHtmlText(decodeSmartTextBuffer(buf)), tables: [], pageCount: 1, needsOcr: false };
  }
  if ([".txt", ".md", ".json", ".xml"].includes(ext)) {
    return { name: fileName, ext, text: decodeSmartTextBuffer(buf).trim(), tables: [], pageCount: 1, needsOcr: false };
  }
  if ([".doc", ".xls", ".ppt"].includes(ext)) {
    const leg = await extractLegacyOfficeViaCom(buf, ext);
    return { name: fileName, ext, ...leg };
  }
  if (ext === ".pdf") {
    const digital = extractPdfDigitalText(buf);
    if (!forceOcr && !digital.needsOcr && !includePageImages) {
      return {
        name: fileName,
        ext,
        text: digital.text,
        tables: [],
        pageCount: digital.pageCount,
        needsOcr: false,
        ocrUsed: false
      };
    }
    // PDF scan dấu đỏ / lỗi font CID / ép OCR -> dùng WinRT PDF Renderer + chuỗi OCR (WinRT vi -> Tesseract vie cục bộ)
    try {
      const winrt = await renderAndWinRtOcrFile(buf, ".pdf", {
        maxPages: maxOcrPages,
        includeImages: includePageImages || true,
        renderWidth: 1600
      });
      const renderedPages = (winrt.pages || []).map((p) => ({ page: p.page, pngBase64: p.pngBase64 }));
      let ocrEngine = winrt.hasViWinRtOcr ? "winrt-vi" : "";
      let pageTexts = (winrt.pages || []).map((p) => ({
        page: p.page,
        text: String(p.text || "").trim()
      }));

      // Nếu Windows chưa cài gói OCR tiếng Việt (vi-VN) -> tự động fallback sang tesseract.js + vie.traineddata cục bộ
      if (!winrt.hasViWinRtOcr && (forceOcr || digital.needsOcr)) {
        try {
          const tess = await runTesseractViOcrOnPages(renderedPages);
          if (tess.available && tess.pages.some((tp) => tp.text)) {
            pageTexts = tess.pages;
            ocrEngine = "tesseract-vie";
          }
        } catch (_tessErr) {}
      }

      const ocrText = pageTexts
        .map((p) => (p.text ? `--- Trang ${p.page} ---\n${p.text}` : ""))
        .filter(Boolean)
        .join("\n\n");
      const hasLocalViOcr = Boolean(winrt.hasViWinRtOcr || ocrEngine === "tesseract-vie");
      const enoughText = ocrText.replace(/\s+/g, "").length >= 25;
      return {
        name: fileName,
        ext,
        text: ocrText || digital.text,
        tables: [],
        pageCount: winrt.totalPages || digital.pageCount,
        needsOcr: !hasLocalViOcr || !enoughText,
        hasViWinRtOcr: Boolean(winrt.hasViWinRtOcr),
        hasLocalViOcr,
        ocrEngine,
        ocrUsed: Boolean(ocrText),
        renderedPages
      };
    } catch (err) {
      return {
        name: fileName,
        ext,
        text: digital.text,
        tables: [],
        pageCount: digital.pageCount,
        needsOcr: digital.needsOcr,
        warning: "Không kết xuất được trang PDF cục bộ: " + err.message
      };
    }
  }
  if ([".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"].includes(ext)) {
    try {
      const winrt = await renderAndWinRtOcrFile(buf, ext, { maxPages: 1, includeImages: true });
      const p0 = (winrt.pages && winrt.pages[0]) || {};
      let imgText = String(p0.text || "").trim();
      let ocrEngine = winrt.hasViWinRtOcr ? "winrt-vi" : "";
      const pngB64 = p0.pngBase64 || buf.toString("base64");

      if (!winrt.hasViWinRtOcr) {
        try {
          const tess = await runTesseractViOcrOnPages([{ page: 1, pngBase64: pngB64 }]);
          if (tess.available && tess.pages[0] && tess.pages[0].text) {
            imgText = tess.pages[0].text;
            ocrEngine = "tesseract-vie";
          }
        } catch (_tessErr) {}
      }

      const hasLocalViOcr = Boolean(winrt.hasViWinRtOcr || ocrEngine === "tesseract-vie");
      return {
        name: fileName,
        ext,
        text: imgText,
        tables: [],
        pageCount: 1,
        needsOcr: !hasLocalViOcr || imgText.replace(/\s+/g, "").length < 20,
        hasViWinRtOcr: Boolean(winrt.hasViWinRtOcr),
        hasLocalViOcr,
        ocrEngine,
        ocrUsed: Boolean(imgText),
        renderedPages: p0.pngBase64 ? [{ page: 1, pngBase64: p0.pngBase64 }] : []
      };
    } catch (err) {
      let fallbackText = "";
      let ocrEngine = "";
      try {
        const tess = await runTesseractViOcrOnPages([{ page: 1, pngBase64: buf.toString("base64") }]);
        if (tess.available && tess.pages[0] && tess.pages[0].text) {
          fallbackText = tess.pages[0].text;
          ocrEngine = "tesseract-vie";
        }
      } catch (_tessErr) {}
      return {
        name: fileName,
        ext,
        text: fallbackText,
        tables: [],
        pageCount: 1,
        needsOcr: !fallbackText,
        hasLocalViOcr: Boolean(ocrEngine),
        ocrEngine,
        ocrUsed: Boolean(fallbackText),
        renderedPages: [{ page: 1, pngBase64: buf.toString("base64") }],
        warning: fallbackText ? "" : err.message
      };
    }
  }

  // Fallback đọc văn bản thuần
  return { name: fileName, ext, text: decodeSmartTextBuffer(buf).trim(), tables: [], pageCount: 1, needsOcr: false };
}

module.exports = {
  extractSingleFile,
  renderAndWinRtOcrFile,
  runTesseractViOcrOnPages,
  getLocalVieTessdataSpec,
  extractDocxBuffer,
  extractXlsxBuffer,
  extractPptxBuffer,
  parseCsvToRows,
  formatRowsAsMarkdownTable
};
