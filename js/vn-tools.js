window.PCDT = window.PCDT || {};

(function (PCDT) {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

  // =========================================================================
  // 1. ĐỌC SỐ TIỀN VND SANG CHỮ (CHUẨN TÀI CHÍNH KẾ TOÁN PC ĐỒNG THÁP)
  // =========================================================================
  const DIGITS = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"];
  const SCALES = ["", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ"];

  function readThreeDigits(num, showLeadingZeroHundred) {
    const tram = Math.floor(num / 100);
    const chuc = Math.floor((num % 100) / 10);
    const donvi = num % 10;
    const parts = [];

    if (tram > 0 || showLeadingZeroHundred) {
      parts.push(`${DIGITS[tram]} trăm`);
    }
    if (chuc > 1) {
      parts.push(`${DIGITS[chuc]} mươi`);
      if (donvi === 1) parts.push("mốt");
      else if (donvi === 5) parts.push("lăm");
      else if (donvi > 0) parts.push(DIGITS[donvi]);
    } else if (chuc === 1) {
      parts.push("mười");
      if (donvi === 5) parts.push("lăm");
      else if (donvi > 0) parts.push(DIGITS[donvi]);
    } else if (donvi > 0) {
      if (tram > 0 || showLeadingZeroHundred) {
        parts.push("lẻ");
      }
      parts.push(DIGITS[donvi]);
    }
    return parts.join(" ");
  }

  function readVndAmountToWords(rawInput) {
    const raw = String(rawInput || "").trim();
    if (!raw) return "";
    // Bỏ chữ đơn vị tiền tệ và dấu phân cách nghìn (. hoặc , hoặc khoảng trắng)
    const stripped = raw
      .replace(/(vnđ|vnd|đồng|đ)\b/gi, "")
      .replace(/[\s.,_]/g, "")
      .trim();
    if (!/^-?\d+$/.test(stripped)) return "";

    const isNegative = stripped.startsWith("-");
    const digitsOnly = stripped.replace(/^-/, "").replace(/^0+/, "") || "0";
    if (digitsOnly === "0") return "Không đồng";

    const groups = [];
    for (let i = digitsOnly.length; i > 0; i -= 3) {
      groups.unshift(parseInt(digitsOnly.slice(Math.max(0, i - 3), i), 10));
    }

    const phraseParts = [];
    const total = groups.length;
    groups.forEach((val, idx) => {
      if (val === 0) return;
      const scaleIdx = total - 1 - idx;
      const showHundred = idx > 0;
      const text = readThreeDigits(val, showHundred);
      const scale = SCALES[scaleIdx] || "";
      phraseParts.push(scale ? `${text} ${scale}` : text);
    });

    let sentence = phraseParts.join(", ").replace(/\s+/g, " ").trim();
    if (isNegative) sentence = `âm ${sentence}`;
    sentence = sentence.charAt(0).toUpperCase() + sentence.slice(1) + " đồng";
    return sentence;
  }

  async function convertSelectedVndToWords(mode = "append") {
    try {
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.load("text");
        await context.sync();

        const raw = (sel.text || "").trim();
        if (!raw) {
          PCDT.setStatus("⚠️ Hãy bôi đen con số tiền cần đọc trong Word (VD: 54.903.814.522).");
          return;
        }
        const words = readVndAmountToWords(raw);
        if (!words) {
          PCDT.setStatus(`⚠️ Không nhận diện được số tiền hợp lệ từ "${raw.slice(0, 40)}".`);
          return;
        }

        if (mode === "replace") {
          sel.insertText(words, Word.InsertLocation.replace);
        } else {
          const suffix = /(đồng|vnđ|vnd)$/i.test(raw) ? ` (Bằng chữ: ${words})` : ` đồng (Bằng chữ: ${words})`;
          sel.insertText(suffix, Word.InsertLocation.after);
        }
        await context.sync();
        PCDT.setStatus(`✅ Đã đọc tiền: ${words}`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi đọc số tiền sang chữ: " + err.message);
    }
  }

  // =========================================================================
  // 2. CHUYỂN ĐỔI FONT CŨ TCVN3 (.VnTime) & VNI (VNI-Times) -> UNICODE
  // =========================================================================
  const TCVN3_MAP = {
    "µ": "à", "¸": "á", "¶": "ả", "·": "ã", "¹": "ạ",
    "¨": "ă", "»": "ằ", "¾": "ắ", "¼": "ẳ", "½": "ẵ", "Æ": "ặ",
    "©": "â", "Ç": "ầ", "Ê": "ấ", "È": "ẩ", "É": "ẫ", "Ë": "ậ",
    "Ì": "è", "Ð": "é", "Î": "ẻ", "Ï": "ẽ", "Ñ": "ẹ",
    "ª": "ê", "Ò": "ề", "Õ": "ế", "Ó": "ể", "Ô": "ễ", "Ö": "ệ",
    "×": "ì", "Ý": "í", "Ø": "ỉ", "Ü": "ĩ", "Þ": "ị",
    "ß": "ò", "ã": "ó", "á": "ỏ", "â": "õ", "ä": "ọ",
    "«": "ô", "å": "ồ", "è": "ố", "æ": "ổ", "ç": "ỗ", "é": "ộ",
    "¬": "ơ", "ê": "ờ", "í": "ớ", "ë": "ở", "ì": "ỡ", "î": "ợ",
    "ï": "ù", "ó": "ú", "ñ": "ủ", "ò": "ũ", "ô": "ụ",
    "­": "ư", "õ": "ừ", "ø": "ứ", "ö": "ử", "÷": "ữ", "ù": "ự",
    "ú": "ỳ", "ý": "ý", "û": "ỷ", "ü": "ỹ", "þ": "ỵ",
    "®": "đ", "§": "Đ", "¡": "Ă", "¢": "Â", "£": "Ê", "¤": "Ô", "¥": "Ơ", "¦": "Ư"
  };

  // Bảng mã VNI-Windows chuẩn (giải mã 1 lượt: tra 2 ký tự trước, rồi 1 ký tự — không bao giờ ghi đè kép)
  const VNI_2CHAR = {
    // a + dấu đơn: ù=sắc, ø=huyền, û=hỏi, õ=ngã, ï=nặng
    "aù": "á", "aø": "à", "aû": "ả", "aõ": "ã", "aï": "ạ",
    "AÙ": "Á", "AØ": "À", "AÛ": "Ả", "AÕ": "Ã", "AÏ": "Ạ",
    // â + dấu: â, á=ấ, à=ầ, å=ẩ, ã=ẫ, ä=ậ
    "aâ": "â", "aá": "ấ", "aà": "ầ", "aå": "ẩ", "aã": "ẫ", "aä": "ậ",
    "AÂ": "Â", "AÁ": "Ấ", "AÀ": "Ầ", "AÅ": "Ẩ", "AÃ": "Ẫ", "AÄ": "Ậ",
    // ă + dấu: ê=ă, é=ắ, è=ằ, ú=ẳ, ü=ẵ, ë=ặ
    "aê": "ă", "aé": "ắ", "aè": "ằ", "aú": "ẳ", "aü": "ẵ", "aë": "ặ",
    "AÊ": "Ă", "AÉ": "Ắ", "AÈ": "Ằ", "AÚ": "Ẳ", "AÜ": "Ẵ", "AË": "Ặ",
    // e + dấu đơn
    "eù": "é", "eø": "è", "eû": "ẻ", "eõ": "ẽ", "eï": "ẹ",
    "EÙ": "É", "EØ": "È", "EÛ": "Ẻ", "EÕ": "Ẽ", "EÏ": "Ẹ",
    // ê + dấu
    "eâ": "ê", "eá": "ế", "eà": "ề", "eå": "ể", "eã": "ễ", "eä": "ệ",
    "EÂ": "Ê", "EÁ": "Ế", "EÀ": "Ề", "EÅ": "Ể", "EÃ": "Ễ", "EÄ": "Ệ",
    // o + dấu đơn
    "où": "ó", "oø": "ò", "oû": "ỏ", "oõ": "õ", "oï": "ọ",
    "OÙ": "Ó", "OØ": "Ò", "OÛ": "Ỏ", "OÕ": "Õ", "OÏ": "Ọ",
    // ô + dấu
    "oâ": "ô", "oá": "ố", "oà": "ồ", "oå": "ổ", "oã": "ỗ", "oä": "ộ",
    "OÂ": "Ô", "OÁ": "Ố", "OÀ": "Ồ", "OÅ": "Ổ", "OÃ": "Ỗ", "OÄ": "Ộ",
    // ơ (VNI ký tự ô) + dấu đơn
    "ôù": "ớ", "ôø": "ờ", "ôû": "ở", "ôõ": "ỡ", "ôï": "ợ",
    "ÔÙ": "Ớ", "ÔØ": "Ờ", "ÔÛ": "Ở", "ÔÕ": "Ỡ", "ÔÏ": "Ợ",
    // u + dấu đơn
    "uù": "ú", "uø": "ù", "uû": "ủ", "uõ": "ũ", "uï": "ụ",
    "UÙ": "Ú", "UØ": "Ù", "UÛ": "Ủ", "UÕ": "Ũ", "UÏ": "Ụ",
    // ư (VNI ký tự ö) + dấu đơn
    "öù": "ứ", "öø": "ừ", "öû": "ử", "öõ": "ữ", "öï": "ự",
    "ÖÙ": "Ứ", "ÖØ": "Ừ", "ÖÛ": "Ử", "ÖÕ": "Ữ", "ÖÏ": "Ự",
    // y + dấu đơn
    "yù": "ý", "yø": "ỳ", "yû": "ỷ", "yõ": "ỹ", "yï": "ỵ",
    "YÙ": "Ý", "YØ": "Ỳ", "YÛ": "Ỷ", "YÕ": "Ỹ", "YÏ": "Ỵ"
  };

  const VNI_1CHAR = {
    "í": "í", "ì": "ì", "æ": "ỉ", "ó": "ĩ", "ò": "ị",
    "Í": "Í", "Ì": "Ì", "Æ": "Ỉ", "Ó": "Ĩ", "Ò": "Ị",
    "ô": "ơ", "Ô": "Ơ", "ö": "ư", "Ö": "Ư", "ñ": "đ", "Ñ": "Đ"
  };

  function convertTcvn3ToUnicode(str) {
    let out = "";
    for (let i = 0; i < str.length; i++) {
      out += TCVN3_MAP[str[i]] || str[i];
    }
    return out.normalize("NFC");
  }

  function convertVniToUnicode(str) {
    let out = "";
    let i = 0;
    while (i < str.length) {
      if (i + 1 < str.length) {
        const pair = str.slice(i, i + 2);
        if (VNI_2CHAR[pair]) {
          out += VNI_2CHAR[pair];
          i += 2;
          continue;
        }
      }
      const ch = str[i];
      out += VNI_1CHAR[ch] || ch;
      i += 1;
    }
    return out.normalize("NFC");
  }

  function convertLegacyTextToUnicode(text, encoding = "auto") {
    if (!text) return "";
    const enc = String(encoding || "auto").toLowerCase();
    if (enc === "tcvn3" || enc.startsWith(".vn")) return convertTcvn3ToUnicode(text);
    if (enc === "vni" || enc.startsWith("vni")) return convertVniToUnicode(text);
    // Tự đoán dựa trên dấu hiệu đặc trưng của TCVN3 và VNI
    if (/[µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉË®§]/.test(text)) return convertTcvn3ToUnicode(text);
    if (/(?:aâ|aê|eâ|oâ|ñ|Ñ|öù|öø|ôù|ôø|aù|aø)/.test(text)) return convertVniToUnicode(text);
    return text.normalize("NFC");
  }

  async function convertDocumentLegacyFonts() {
    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items/text, items/font/name");
        await context.sync();

        let converted = 0;
        paragraphs.items.forEach((p) => {
          const fname = (p.font.name || "").toLowerCase();
          const isTcvn = fname.startsWith(".vn");
          const isVni = fname.startsWith("vni-");
          if (!isTcvn && !isVni) return;
          const orig = p.text || "";
          if (!orig.trim()) return;
          const next = isTcvn ? convertTcvn3ToUnicode(orig) : convertVniToUnicode(orig);
          p.insertText(next, Word.InsertLocation.replace);
          p.font.name = "Times New Roman";
          converted++;
        });

        await context.sync();
        if (converted === 0) {
          PCDT.setStatus("Không phát hiện đoạn văn bản dùng font cũ (.VnTime / VNI-Times).");
        } else {
          PCDT.setStatus(`✅ Đã chuyển đổi ${converted} đoạn từ font cũ (VNI/TCVN3) sang Unicode Times New Roman!`);
        }
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chuyển đổi font cũ: " + err.message);
    }
  }

  // =========================================================================
  // 3. LÀM SẠCH MARKDOWN AI & DỌN TRANG TRỐNG / DÒNG TRỐNG THỪA CUỐI TÀI LIỆU
  // =========================================================================
  async function cleanMarkdownAndBlankLines() {
    try {
      await Word.run(async (context) => {
        const paragraphs = context.document.body.paragraphs;
        paragraphs.load("items/text, items/parentTableOrNullObject/isNullObject");
        await context.sync();

        let cleanedCount = 0;
        let removedBlank = 0;

        for (let i = 0; i < paragraphs.items.length; i++) {
          const p = paragraphs.items[i];
          const inTable = p.parentTableOrNullObject && !p.parentTableOrNullObject.isNullObject;
          if (inTable) continue;
          const raw = p.text || "";
          const trimmed = raw.trim();

          // Xóa dòng kẻ ngang Markdown (--- / === / ***)
          if (/^([-=*_])\1{2,}$/.test(trimmed)) {
            p.delete();
            cleanedCount++;
            continue;
          }

          // Làm sạch ký hiệu Markdown trong dòng (**, __, ###, •)
          let next = raw;
          let changed = false;
          if (/^\s*#{1,6}\s+/.test(next)) {
            next = next.replace(/^\s*#{1,6}\s+/, "");
            changed = true;
          }
          if (/^\s*[•●▪]\s+/.test(next)) {
            next = next.replace(/^\s*[•●▪]\s+/, "- ");
            changed = true;
          }
          if (/\*\*([^*]+)\*\*/.test(next)) {
            next = next.replace(/\*\*([^*]+)\*\*/g, "$1");
            changed = true;
          }
          if (/__([^_]+)__/.test(next)) {
            next = next.replace(/__([^_]+)__/g, "$1");
            changed = true;
          }

          if (changed) {
            p.insertText(next, Word.InsertLocation.replace);
            cleanedCount++;
          }
        }

        // Xóa các dòng Enter trống dư thừa ở cuối tài liệu (chống trang trắng khi in)
        for (let i = paragraphs.items.length - 1; i >= 1; i--) {
          const p = paragraphs.items[i];
          const inTable = p.parentTableOrNullObject && !p.parentTableOrNullObject.isNullObject;
          if (inTable) break;
          const txt = (p.text || "").replace(/[\s\u00A0\f\v\r\n]+/g, "");
          if (txt.length === 0) {
            try {
              p.delete();
              removedBlank++;
            } catch (_e) {
              break;
            }
          } else {
            break;
          }
        }

        await context.sync();
        PCDT.setStatus(`✅ Đã làm sạch ${cleanedCount} đoạn chứa ký tự Markdown AI và xóa ${removedBlank} dòng trống cuối tài liệu.`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi làm sạch văn bản AI: " + err.message);
    }
  }

  // =========================================================================
  // 4. ĐÁNH SỐ TRANG CHUẨN NĐ 30 (GIỮA LỀ TRÊN HEADER, ẨN TRANG 1)
  // =========================================================================
  function buildPageNumberOoxml(fontSizePt = 13, jcVal = "center", opts = {}) {
    const szHalfPt = Math.round(fontSizePt * 2);
    const jc = jcVal === "right" ? "right" : "center";
    const rPrXml = `<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="${szHalfPt}"/><w:szCs w:val="${szHalfPt}"/></w:rPr>`;
    let innerXml = "";
    const isSimplePage =
      opts.mode !== "from_page" ||
      (Number(opts.startPage) <= 2 && opts.matchPageOrder);
    if (!isSimplePage) {
      const startPage = Math.max(1, parseInt(opts.startPage, 10) || 2);
      const startNum = opts.matchPageOrder ? startPage : Math.max(1, parseInt(opts.startNum, 10) || 1);
      const offset = startNum - startPage;
      const fldRun = (instr) => `<w:r>${rPrXml}<w:instrText xml:space="preserve">${instr}</w:instrText></w:r>`;
      const fldBegin = `<w:r>${rPrXml}<w:fldChar w:fldCharType="begin"/></w:r>`;
      const fldSep = `<w:r>${rPrXml}<w:fldChar w:fldCharType="separate"/></w:r>`;
      const fldEnd = `<w:r>${rPrXml}<w:fldChar w:fldCharType="end"/></w:r>`;
      const pageFld = `${fldBegin}${fldRun(" PAGE ")}${fldSep}<w:r>${rPrXml}<w:t>${startPage}</w:t></w:r>${fldEnd}`;
      const trueBranch = offset === 0
        ? pageFld
        : `${fldBegin}${fldRun(" = ")}${pageFld}${fldRun(` ${offset > 0 ? "+" : "-"} ${Math.abs(offset)} `)}${fldSep}<w:r>${rPrXml}<w:t>${startNum}</w:t></w:r>${fldEnd}`;
      innerXml =
        `${fldBegin}${fldRun(" IF ")}${pageFld}${fldRun(` >= ${startPage} "`)}${trueBranch}${fldRun('" "" ')}${fldSep}` +
        `<w:r>${rPrXml}<w:t>${startNum}</w:t></w:r>${fldEnd}`;
    } else {
      innerXml = `<w:fldSimple w:instr=" PAGE "><w:r>${rPrXml}<w:t>2</w:t></w:r></w:fldSimple>`;
    }
    return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-officedocument.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.microsoft.com/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.microsoft.com/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr>${innerXml}</w:p></w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
  }


  async function applyPageNumbersND30() {
    return applyPageNumbersCustom({ mode: "from_start", hideFirstPage: true, position: "top_center" });
  }

  async function applyPageNumbersCustom(opts = {}) {
    try {
      await Word.run(async (context) => {
        const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13 };
        const pageNumSize = defaults.fontSize || 13;
        const position = opts.position || "top_center";
        const jcVal = position === "bottom_right" ? "right" : "center";
        const isTop = position === "top_center";
        const isFromStart = opts.mode !== "from_page";
        const startPage = Math.max(1, parseInt(opts.startPage, 10) || 2);
        const hideFirst = isFromStart ? opts.hideFirstPage !== false : startPage >= 2;

        const sections = context.document.sections;
        sections.load("items");
        await context.sync();

        const ooxml = buildPageNumberOoxml(pageNumSize, jcVal, opts);
        const simpleOoxml = buildPageNumberOoxml(pageNumSize, jcVal, { mode: "from_start" });
        const secList = sections.items || [];

        for (let i = 0; i < secList.length; i++) {
          const sec = secList[i];
          try {
            sec.differentFirstPageHeaderFooter = hideFirst;
            await context.sync();
          } catch (_eProp) {}

          const target = isTop
            ? sec.getHeader(Word.HeaderFooterType.primary)
            : sec.getFooter(Word.HeaderFooterType.primary);

          try {
            target.clear();
            await context.sync();
          } catch (_eClr) {}

          let inserted = false;
          for (const loc of [Word.InsertLocation.replace, Word.InsertLocation.start, Word.InsertLocation.end]) {
            try {
              target.insertOoxml(ooxml, loc);
              await context.sync();
              inserted = true;
              break;
            } catch (_eIns) {}
          }
          if (!inserted && ooxml !== simpleOoxml) {
            try {
              target.insertOoxml(simpleOoxml, Word.InsertLocation.replace);
              await context.sync();
              inserted = true;
            } catch (_eSim) {}
          }
          if (!inserted) {
            // Fallback cuối cùng dùng API insertField thuần của Word nếu OOXML bị chặn
            const p = target.insertParagraph("", Word.InsertLocation.start);
            p.alignment = position === "bottom_right" ? Word.Alignment.right : Word.Alignment.centered;
            p.font.name = "Times New Roman";
            p.font.size = pageNumSize;
            const rng = p.getRange(Word.RangeLocation.end);
            if (typeof rng.insertField === "function" && Word.FieldType && Word.FieldType.page) {
              rng.insertField(Word.InsertLocation.replace, Word.FieldType.page);
            }
            await context.sync();
          }

          // Dọn lề đối diện ở lượt riêng
          try {
            const opposite = isTop
              ? sec.getFooter(Word.HeaderFooterType.primary)
              : sec.getHeader(Word.HeaderFooterType.primary);
            opposite.clear();
            await context.sync();
          } catch (_eOpp) {}
        }

        const posLabel = isTop ? "giữa lề trên" : position === "bottom_right" ? "phải lề dưới" : "giữa lề dưới";
        PCDT.setStatus(`✅ Đã áp dụng đánh số trang (${posLabel}, Times New Roman ${pageNumSize}pt).`);
      });
      try { localStorage.setItem("pcdt_pn_result", JSON.stringify({ ok: true })); } catch (_e) {}
      return { ok: true };
    } catch (err) {
      const detail = err && err.debugInfo && err.debugInfo.errorLocation ? ` (${err.debugInfo.errorLocation})` : "";
      const msg = (err && err.message ? err.message : String(err)) + detail;
      PCDT.setStatus("Lỗi khi đánh số trang: " + msg);
      try { localStorage.setItem("pcdt_pn_result", JSON.stringify({ ok: false, error: msg })); } catch (_e) {}
      return { ok: false, error: msg };
    }
  }

  async function removePageNumbers() {
    try {
      await Word.run(async (context) => {
        const sections = context.document.sections;
        sections.load("items");
        await context.sync();
        sections.items.forEach((sec) => {
          sec.getHeader(Word.HeaderFooterType.primary).clear();
          sec.getFooter(Word.HeaderFooterType.primary).clear();
          sec.getHeader(Word.HeaderFooterType.firstPage).clear();
          sec.getFooter(Word.HeaderFooterType.firstPage).clear();
        });
        await context.sync();
        PCDT.setStatus("🗑️ Đã bỏ toàn bộ đánh số trang trong văn bản.");
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi bỏ đánh số trang: " + err.message);
    }
  }

  // =========================================================================
  // 5. ÉP GỌN DÒNG ĐANG CHỌN (CHỐNG RỚT 1-2 CHỮ LẺ BẰNG OOXML CONDENSED)
  // =========================================================================
  function applyCondensedSpacingOoxml(ooxmlStr, twipsDelta = -4) {
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(ooxmlStr, "application/xml");
    if (xmlDoc.getElementsByTagName("parsererror").length > 0) return null;

    const runs = xmlDoc.getElementsByTagNameNS(W_NS, "r");
    if (!runs || runs.length === 0) return null;

    for (let i = 0; i < runs.length; i++) {
      const r = runs[i];
      let rPr = null;
      for (let c = 0; c < r.childNodes.length; c++) {
        if (r.childNodes[c].localName === "rPr" && r.childNodes[c].namespaceURI === W_NS) {
          rPr = r.childNodes[c];
          break;
        }
      }
      if (!rPr) {
        rPr = xmlDoc.createElementNS(W_NS, "w:rPr");
        r.insertBefore(rPr, r.firstChild);
      }
      const oldSpacing = rPr.getElementsByTagNameNS(W_NS, "spacing");
      while (oldSpacing.length > 0) {
        oldSpacing[0].parentNode.removeChild(oldSpacing[0]);
      }
      const spEl = xmlDoc.createElementNS(W_NS, "w:spacing");
      spEl.setAttributeNS(W_NS, "w:val", String(twipsDelta));
      rPr.appendChild(spEl);
    }
    return new XMLSerializer().serializeToString(xmlDoc);
  }

  async function condenseSelectedParagraph(ptDelta = -0.2) {
    try {
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        const paras = sel.paragraphs;
        paras.load("items");
        await context.sync();

        if (paras.items.length === 0) {
          PCDT.setStatus("⚠️ Hãy đặt con trỏ hoặc bôi đen đoạn văn bị rớt 1–2 chữ lẻ.");
          return;
        }

        const twips = Math.round(ptDelta * 20);
        const ooxmlList = paras.items.map((p) => ({ p, ooxml: p.getRange().getOoxml() }));
        await context.sync();

        let count = 0;
        ooxmlList.forEach(({ p, ooxml }) => {
          const updated = applyCondensedSpacingOoxml(ooxml.value, twips);
          if (updated) {
            p.getRange().insertOoxml(updated, Word.InsertLocation.replace);
            count++;
          }
        });

        await context.sync();
        PCDT.setStatus(`✅ Đã ép gọn chữ (${ptDelta} pt) cho ${count} đoạn đang chọn.`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi ép gọn dòng: " + err.message);
    }
  }

  // =========================================================================
  // 6. XÓA COMMENT THÔNG MINH (CHỈ XÓA COMMENT CỦA ADD-IN HOẶC XÓA TẤT CẢ)
  // =========================================================================
  async function deleteCommentsInWord(onlyAddin = true) {
    try {
      if (!onlyAddin) {
        const ok = typeof confirm === "function" ? confirm("Bạn có chắc chắn muốn xóa TOÀN BỘ nhận xét (Comment) trong văn bản này không?") : true;
        if (!ok) return;
      }

      await Word.run(async (context) => {
        if (!Office.context.requirements.isSetSupported("WordApi", "1.4")) {
          PCDT.setStatus("⚠️ Phiên bản Word hiện tại chưa hỗ trợ API quản lý Comment (yêu cầu WordApi 1.4+).");
          return;
        }
        const comments = context.document.body.getComments();
        comments.load("items/content");
        await context.sync();

        let deleted = 0;
        comments.items.forEach((c) => {
          const txt = (c.content || "").trim();
          const isAddinComment =
            txt.startsWith("[PCĐT]") ||
            txt.startsWith("[📐") ||
            txt.startsWith("[✍️") ||
            txt.startsWith("[⚖️");
          if (!onlyAddin || isAddinComment) {
            c.delete();
            deleted++;
          }
        });

        await context.sync();
        PCDT.setStatus(
          onlyAddin
            ? `✅ Đã xóa ${deleted} Comment của Add-in (giữ nguyên góp ý của lãnh đạo/đồng nghiệp).`
            : `✅ Đã xóa toàn bộ ${deleted} Comment trong tài liệu.`
        );
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi xóa Comment: " + err.message);
    }
  }

  // =========================================================================
  // 7. BỘ SINH MÃ QR CODE 100% OFFLINE (ISO 18004 BYTE MODE, ECC LEVEL L/M)
  // =========================================================================
  const QR_GF_EXP = new Uint8Array(512);
  const QR_GF_LOG = new Uint8Array(256);
  (function initGf() {
    let x = 1;
    for (let i = 0; i < 255; i++) {
      QR_GF_EXP[i] = x;
      QR_GF_LOG[x] = i;
      x <<= 1;
      if (x & 0x100) x ^= 0x11d;
    }
    for (let i = 255; i < 512; i++) QR_GF_EXP[i] = QR_GF_EXP[i - 255];
  })();

  function gfMul(a, b) {
    return a === 0 || b === 0 ? 0 : QR_GF_EXP[QR_GF_LOG[a] + QR_GF_LOG[b]];
  }

  function rsGeneratorPoly(ecLen) {
    let poly = [1];
    for (let i = 0; i < ecLen; i++) {
      const next = new Array(poly.length + 1).fill(0);
      for (let j = 0; j < poly.length; j++) {
        next[j] ^= poly[j];
        next[j + 1] ^= gfMul(poly[j], QR_GF_EXP[i]);
      }
      poly = next;
    }
    return poly;
  }

  function rsEncode(data, ecLen) {
    const gen = rsGeneratorPoly(ecLen);
    const out = new Array(data.length + ecLen).fill(0);
    for (let i = 0; i < data.length; i++) out[i] = data[i];
    for (let i = 0; i < data.length; i++) {
      const factor = out[i];
      if (factor !== 0) {
        for (let j = 0; j < gen.length; j++) {
          out[i + j] ^= gfMul(gen[j], factor);
        }
      }
    }
    return out.slice(data.length);
  }

  // Bảng cấu hình QR Version 1..8 cho 4 mức ECC (L/M/Q/H)
  const QR_SPEC_BY_ECC = {
    L: {
      fmt: 0x77c4,
      versions: [
        [1, 19, 7, 1, 19, 0, 0, []],
        [2, 34, 10, 1, 34, 0, 0, [6, 18]],
        [3, 55, 15, 1, 55, 0, 0, [6, 22]],
        [4, 80, 20, 1, 80, 0, 0, [6, 26]],
        [5, 108, 26, 1, 108, 0, 0, [6, 30]],
        [6, 136, 18, 2, 68, 0, 0, [6, 34]],
        [7, 156, 20, 2, 78, 0, 0, [6, 22, 38]],
        [8, 194, 24, 2, 97, 0, 0, [6, 24, 42]]
      ]
    },
    M: {
      fmt: 0x5412,
      versions: [
        [1, 16, 10, 1, 16, 0, 0, []],
        [2, 28, 16, 1, 28, 0, 0, [6, 18]],
        [3, 44, 26, 1, 44, 0, 0, [6, 22]],
        [4, 64, 18, 2, 32, 0, 0, [6, 26]],
        [5, 86, 24, 2, 43, 0, 0, [6, 30]],
        [6, 108, 16, 4, 27, 0, 0, [6, 34]],
        [7, 124, 18, 4, 31, 0, 0, [6, 22, 38]],
        [8, 154, 22, 2, 38, 2, 39, [6, 24, 42]]
      ]
    },
    Q: {
      fmt: 0x355f,
      versions: [
        [1, 13, 13, 1, 13, 0, 0, []],
        [2, 22, 22, 1, 22, 0, 0, [6, 18]],
        [3, 34, 18, 2, 17, 0, 0, [6, 22]],
        [4, 48, 26, 2, 24, 0, 0, [6, 26]],
        [5, 62, 18, 2, 15, 2, 16, [6, 30]],
        [6, 76, 24, 4, 19, 0, 0, [6, 34]],
        [7, 88, 18, 2, 14, 4, 15, [6, 22, 38]],
        [8, 110, 22, 4, 18, 2, 19, [6, 24, 42]]
      ]
    },
    H: {
      fmt: 0x1689,
      versions: [
        [1, 9, 17, 1, 9, 0, 0, []],
        [2, 16, 28, 1, 16, 0, 0, [6, 18]],
        [3, 26, 22, 2, 13, 0, 0, [6, 22]],
        [4, 36, 16, 4, 9, 0, 0, [6, 26]],
        [5, 46, 22, 2, 11, 2, 12, [6, 30]],
        [6, 60, 28, 4, 15, 0, 0, [6, 34]],
        [7, 66, 26, 4, 13, 1, 14, [6, 22, 38]],
        [8, 86, 26, 4, 14, 2, 15, [6, 24, 42]]
      ]
    }
  };

  function generateQrMatrix(text, eccLevel = "M") {
    const eccKey = QR_SPEC_BY_ECC[eccLevel] ? eccLevel : "M";
    const spec = QR_SPEC_BY_ECC[eccKey];
    const bytes = Array.from(new TextEncoder().encode(String(text || "")));
    let verInfo = spec.versions.find((v) => bytes.length + 2 <= v[1]);
    let usedSpec = spec;
    if (!verInfo && eccKey !== "L") {
      usedSpec = QR_SPEC_BY_ECC.L;
      verInfo = usedSpec.versions.find((v) => bytes.length + 2 <= v[1]);
    }
    if (!verInfo) throw new Error("Nội dung quá dài cho QR Offline (tối đa ~190 byte).");

    const [version, dataCw, ecPerBlock, b1Count, b1Size, b2Count, b2Size, alignPos] = verInfo;
    const size = version * 4 + 17;

    // 1. Tạo bitstream (Mode Byte = 0100, Length 8-bit)
    const bits = [];
    const pushBits = (val, len) => {
      for (let i = len - 1; i >= 0; i--) bits.push((val >> i) & 1);
    };
    pushBits(0b0100, 4);
    pushBits(bytes.length, 8);
    bytes.forEach((b) => pushBits(b, 8));
    const totalBits = dataCw * 8;
    for (let i = 0; i < 4 && bits.length < totalBits; i++) bits.push(0);
    while (bits.length % 8 !== 0) bits.push(0);
    const padBytes = [0xec, 0x11];
    let padIdx = 0;
    while (bits.length < totalBits) {
      pushBits(padBytes[padIdx % 2], 8);
      padIdx++;
    }

    const codewords = [];
    for (let i = 0; i < bits.length; i += 8) {
      let byte = 0;
      for (let b = 0; b < 8; b++) byte = (byte << 1) | bits[i + b];
      codewords.push(byte);
    }

    // 2. Chia block + tính Reed-Solomon ECC + trộn xen kẽ
    const dataBlocks = [];
    const ecBlocks = [];
    let offset = 0;
    for (let b = 0; b < b1Count; b++) {
      const slice = codewords.slice(offset, offset + b1Size);
      offset += b1Size;
      dataBlocks.push(slice);
      ecBlocks.push(rsEncode(slice, ecPerBlock));
    }
    for (let b = 0; b < b2Count; b++) {
      const slice = codewords.slice(offset, offset + b2Size);
      offset += b2Size;
      dataBlocks.push(slice);
      ecBlocks.push(rsEncode(slice, ecPerBlock));
    }
    const maxDataLen = Math.max(b1Size, b2Size);
    const finalBytes = [];
    for (let i = 0; i < maxDataLen; i++) {
      for (let b = 0; b < dataBlocks.length; b++) {
        if (i < dataBlocks[b].length) finalBytes.push(dataBlocks[b][i]);
      }
    }
    for (let i = 0; i < ecPerBlock; i++) {
      for (let b = 0; b < ecBlocks.length; b++) finalBytes.push(ecBlocks[b][i]);
    }

    // 3. Khởi tạo ma trận & đặt finder/alignment/timing patterns
    const grid = Array.from({ length: size }, () => new Int8Array(size).fill(-1));
    const isFunc = Array.from({ length: size }, () => new Uint8Array(size));
    const setMod = (r, c, val, func = true) => {
      if (r >= 0 && r < size && c >= 0 && c < size) {
        grid[r][c] = val ? 1 : 0;
        if (func) isFunc[r][c] = 1;
      }
    };

    const drawFinder = (r0, c0) => {
      for (let dr = -1; dr <= 7; dr++) {
        for (let dc = -1; dc <= 7; dc++) {
          const r = r0 + dr;
          const c = c0 + dc;
          if (r < 0 || r >= size || c < 0 || c >= size) continue;
          const inBox = dr >= 0 && dr <= 6 && dc >= 0 && dc <= 6;
          const onBorder = dr === 0 || dr === 6 || dc === 0 || dc === 6;
          const inCore = dr >= 2 && dr <= 4 && dc >= 2 && dc <= 4;
          setMod(r, c, inBox && (onBorder || inCore), true);
        }
      }
    };
    drawFinder(0, 0);
    drawFinder(0, size - 7);
    drawFinder(size - 7, 0);

    for (let i = 8; i < size - 8; i++) {
      setMod(6, i, i % 2 === 0, true);
      setMod(i, 6, i % 2 === 0, true);
    }

    for (const r of alignPos) {
      for (const c of alignPos) {
        if (isFunc[r][c]) continue;
        for (let dr = -2; dr <= 2; dr++) {
          for (let dc = -2; dc <= 2; dc++) {
            const dist = Math.max(Math.abs(dr), Math.abs(dc));
            setMod(r + dr, c + dc, dist !== 1, true);
          }
        }
      }
    }

    // Reserve format info + dark module
    for (let i = 0; i <= 8; i++) {
      if (!isFunc[8][i]) setMod(8, i, 0, true);
      if (!isFunc[i][8]) setMod(i, 8, 0, true);
    }
    for (let i = size - 8; i < size; i++) {
      setMod(8, i, 0, true);
      setMod(i, 8, 0, true);
    }
    setMod(size - 8, 8, 1, true);

    if (version >= 7) {
      // Reserve version info bits (Version 7 & 8)
      const vBits = version === 7 ? 0x07c94 : 0x085bc;
      for (let i = 0; i < 18; i++) {
        const bit = (vBits >> i) & 1;
        const a = Math.floor(i / 3);
        const b = (i % 3) + size - 11;
        setMod(a, b, bit, true);
        setMod(b, a, bit, true);
      }
    }

    // 4. Đặt bit dữ liệu theo zic-zac + áp dụng Mask 0 ((r + c) % 2 === 0)
    const dataBits = [];
    finalBytes.forEach((b) => {
      for (let i = 7; i >= 0; i--) dataBits.push((b >> i) & 1);
    });
    let bitIdx = 0;
    let upward = true;
    for (let right = size - 1; right >= 1; right -= 2) {
      if (right === 6) right = 5;
      for (let vert = 0; vert < size; vert++) {
        const r = upward ? size - 1 - vert : vert;
        for (let j = 0; j < 2; j++) {
          const c = right - j;
          if (!isFunc[r][c]) {
            let bit = bitIdx < dataBits.length ? dataBits[bitIdx++] : 0;
            if ((r + c) % 2 === 0) bit ^= 1; // Mask pattern 0
            grid[r][c] = bit;
          }
        }
      }
      upward = !upward;
    }

    // 5. Ghi 15-bit Format Info cho ECC Level + Mask 0 (000)
    const fmt = usedSpec.fmt;
    for (let i = 0; i <= 5; i++) setMod(8, i, (fmt >> (14 - i)) & 1, true);
    setMod(8, 7, (fmt >> 8) & 1, true);
    setMod(8, 8, (fmt >> 7) & 1, true);
    setMod(7, 8, (fmt >> 6) & 1, true);
    for (let i = 9; i < 15; i++) setMod(14 - i, 8, (fmt >> (14 - i)) & 1, true);

    for (let i = 0; i < 8; i++) setMod(8, size - 1 - i, (fmt >> i) & 1, true);
    for (let i = 0; i < 7; i++) setMod(size - 7 + i, 8, (fmt >> (14 - i)) & 1, true);

    return grid;
  }

  function isFinderModule(r, c, size) {
    return (r < 7 && c < 7) || (r < 7 && c >= size - 7) || (r >= size - 7 && c < 7);
  }

  function drawRoundedRectPath(ctx, x, y, w, h, rad) {
    const r = Math.min(rad, w / 2, h / 2);
    ctx.beginPath();
    ctx.moveTo(x + r, y);
    ctx.lineTo(x + w - r, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h - r);
    ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
    ctx.lineTo(x + r, y + h);
    ctx.quadraticCurveTo(x, y + h, x, y + h - r);
    ctx.lineTo(x, y + r);
    ctx.quadraticCurveTo(x, y, x + r, y);
    ctx.closePath();
  }

  function drawFinderEye(ctx, r0, c0, quiet, ps, eyeStyle, fgColor, bgColor, transparentBg) {
    const x = (c0 + quiet) * ps;
    const y = (r0 + quiet) * ps;
    const outer = 7 * ps;
    const inner = 5 * ps;
    const core = 3 * ps;

    ctx.fillStyle = fgColor;
    if (eyeStyle === "circle") {
      ctx.beginPath();
      ctx.arc(x + outer / 2, y + outer / 2, outer / 2, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = transparentBg ? "#ffffff" : bgColor;
      ctx.beginPath();
      ctx.arc(x + outer / 2, y + outer / 2, inner / 2, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = fgColor;
      ctx.beginPath();
      ctx.arc(x + outer / 2, y + outer / 2, core / 2, 0, Math.PI * 2);
      ctx.fill();
      return;
    }
    if (eyeStyle === "rounded") {
      drawRoundedRectPath(ctx, x, y, outer, outer, ps * 1.6);
      ctx.fill();
      ctx.fillStyle = transparentBg ? "#ffffff" : bgColor;
      drawRoundedRectPath(ctx, x + ps, y + ps, inner, inner, ps * 1.1);
      ctx.fill();
      ctx.fillStyle = fgColor;
      drawRoundedRectPath(ctx, x + 2 * ps, y + 2 * ps, core, core, ps * 0.8);
      ctx.fill();
      return;
    }
    ctx.fillRect(x, y, outer, outer);
    ctx.fillStyle = transparentBg ? "#ffffff" : bgColor;
    ctx.fillRect(x + ps, y + ps, inner, inner);
    ctx.fillStyle = fgColor;
    ctx.fillRect(x + 2 * ps, y + 2 * ps, core, core);
  }

  function renderQrCustomInfo(text, opts = {}) {
    const matrix = generateQrMatrix(text, opts.ecc || "M");
    const size = matrix.length;
    const quiet = 3;
    const ps = opts.scale || 12;
    const dim = (size + quiet * 2) * ps;
    const canvas = document.createElement("canvas");
    canvas.width = dim;
    canvas.height = dim;
    const ctx = canvas.getContext("2d");
    const transparentBg = Boolean(opts.transparentBg);
    const bgColor = opts.bgColor || "#ffffff";
    const fgColor = opts.fgColor || "#000000";
    const pixelStyle = opts.pixelStyle || "square";
    const eyeStyle = opts.eyeStyle || "square";

    if (!transparentBg) {
      ctx.fillStyle = bgColor;
      ctx.fillRect(0, 0, dim, dim);
    }

    drawFinderEye(ctx, 0, 0, quiet, ps, eyeStyle, fgColor, bgColor, transparentBg);
    drawFinderEye(ctx, 0, size - 7, quiet, ps, eyeStyle, fgColor, bgColor, transparentBg);
    drawFinderEye(ctx, size - 7, 0, quiet, ps, eyeStyle, fgColor, bgColor, transparentBg);

    ctx.fillStyle = fgColor;
    for (let r = 0; r < size; r++) {
      for (let c = 0; c < size; c++) {
        if (!matrix[r][c] || isFinderModule(r, c, size)) continue;
        const x = (c + quiet) * ps;
        const y = (r + quiet) * ps;
        if (pixelStyle === "dot") {
          ctx.beginPath();
          ctx.arc(x + ps / 2, y + ps / 2, ps * 0.42, 0, Math.PI * 2);
          ctx.fill();
        } else if (pixelStyle === "rounded") {
          drawRoundedRectPath(ctx, x + ps * 0.06, y + ps * 0.06, ps * 0.88, ps * 0.88, ps * 0.28);
          ctx.fill();
        } else {
          ctx.fillRect(x, y, ps, ps);
        }
      }
    }
    return { dataUrl: canvas.toDataURL("image/png"), width: dim, height: dim };
  }

  function renderQrToCanvasDataUrl(text, opts = {}) {
    return renderQrCustomInfo(text, opts).dataUrl;
  }

  async function insertCustomQrToWord({ dataUrl, sizeCm = 2.5 }) {
    try {
      const base64 = String(dataUrl || "").replace(/^data:image\/png;base64,/, "");
      if (!base64) return;
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        const pic = sel.insertInlinePictureFromBase64(base64, Word.InsertLocation.after);
        const pxPt = Math.round((parseFloat(sizeCm) || 2.5) * 28.3465);
        pic.width = pxPt;
        pic.height = pxPt;
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn mã QR Code (${sizeCm} × ${sizeCm} cm) vào Word!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn mã QR Code: " + err.message);
    }
  }

  async function getWordSelectionText() {
    try {
      let out = "";
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.load("text");
        await context.sync();
        out = String(sel.text || "").trim();
      });
      return out;
    } catch (_e) {
      return "";
    }
  }

  async function insertQrCodeToWord(text, sizeCm = 3.0, fgColor = "#000000") {
    try {
      const content = (text || "").trim();
      let finalContent = content;

      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        if (!finalContent) {
          sel.load("text");
          await context.sync();
          finalContent = (sel.text || "").trim();
        }
        if (!finalContent) {
          PCDT.setStatus("⚠️ Hãy nhập nội dung hoặc bôi đen URL/số hiệu trong Word để tạo mã QR.");
          return;
        }
        const dataUrl = renderQrToCanvasDataUrl(finalContent, { fgColor, scale: 8 });
        const base64 = dataUrl.replace(/^data:image\/png;base64,/, "");
        const pic = sel.insertInlinePictureFromBase64(base64, Word.InsertLocation.after);
        const pxPt = Math.round((parseFloat(sizeCm) || 3.0) * 28.3465);
        pic.width = pxPt;
        pic.height = pxPt;
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn mã QR Code (${sizeCm} × ${sizeCm} cm) vào Word!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi tạo mã QR Code: " + err.message);
    }
  }

  const VN_POINT_ALPHABET = [
    "a", "b", "c", "d", "đ", "e", "g", "h", "i", "k", "l", "m",
    "n", "o", "ô", "ơ", "p", "q", "r", "s", "t", "u", "ư", "v", "x", "y"
  ];

  async function applyVietnamesePointNumbering() {
    try {
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        const paras = sel.paragraphs;
        paras.load("items/text");
        await context.sync();

        const items = paras.items || [];
        if (items.length === 0) {
          PCDT.setStatus("⚠️ Hãy đặt con trỏ hoặc bôi đen các đoạn cần đánh thứ tự điểm a, b, c, d, đ...");
          return;
        }

        // Trường hợp con trỏ đặt tại 1 dòng trống: dò đoạn phía trên để chèn ký tự kế tiếp (VD: d) -> đ))
        if (items.length === 1 && !String(items[0].text || "").trim()) {
          const bodyParas = context.document.body.paragraphs;
          bodyParas.load("items/text");
          await context.sync();
          const all = bodyParas.items || [];
          const curP = items[0];
          curP.load("text");
          await context.sync();
          let prevIdx = -1;
          for (let i = 1; i < all.length; i++) {
            const r1 = all[i].getRange();
            const r2 = curP.getRange();
            const cmp = r1.compareLocationWith(r2);
            await context.sync();
            if (cmp.value === Word.LocationRelation.equal || cmp.value === "Equal") {
              prevIdx = i - 1;
              break;
            }
          }
          let nextIdx = 0;
          if (prevIdx >= 0) {
            const prevTxt = String(all[prevIdx].text || "").trim();
            const m = prevTxt.match(/^([a-zđôơư])\s*[\)\.]/i);
            if (m) {
              const foundPos = VN_POINT_ALPHABET.indexOf(m[1].toLowerCase());
              if (foundPos >= 0 && foundPos + 1 < VN_POINT_ALPHABET.length) {
                nextIdx = foundPos + 1;
              }
            }
          }
          const prefix = `${VN_POINT_ALPHABET[nextIdx]}) `;
          curP.insertText(prefix, Word.InsertLocation.start);
          await context.sync();
          PCDT.setStatus(`✅ Đã chèn điểm "${prefix.trim()}" theo bảng chữ cái tiếng Việt NĐ 30!`);
          return;
        }

        let count = 0;
        items.forEach((p) => {
          const raw = String(p.text || "");
          if (!raw.trim()) return;
          const letter = VN_POINT_ALPHABET[count % VN_POINT_ALPHABET.length];
          const cleaned = raw.replace(/^\s*(?:[a-zđôơư]\s*[\)\.]|\d+\s*[\)\.]|[-•–])\s*/i, "");
          p.insertText(`${letter}) ${cleaned}`, Word.InsertLocation.replace);
          count++;
        });
        await context.sync();
        PCDT.setStatus(`✅ Đã đánh thứ tự ${count} điểm chuẩn NĐ 30 (a, b, c, d, đ, e...)!`);
      });
    } catch (err) {
      PCDT.setStatus("❌ Lỗi đánh thứ tự điểm NĐ 30: " + err.message);
    }
  }

  PCDT.readVndAmountToWords = readVndAmountToWords;
  PCDT.convertSelectedVndToWords = convertSelectedVndToWords;
  PCDT.convertLegacyTextToUnicode = convertLegacyTextToUnicode;
  PCDT.convertDocumentLegacyFonts = convertDocumentLegacyFonts;
  PCDT.cleanMarkdownAndBlankLines = cleanMarkdownAndBlankLines;
  PCDT.applyPageNumbersND30 = applyPageNumbersND30;
  PCDT.applyPageNumbersCustom = applyPageNumbersCustom;
  PCDT.removePageNumbers = removePageNumbers;
  PCDT.applyVietnamesePointNumbering = applyVietnamesePointNumbering;
  PCDT.condenseSelectedParagraph = condenseSelectedParagraph;
  PCDT.deleteCommentsInWord = deleteCommentsInWord;
  PCDT.generateQrMatrix = generateQrMatrix;
  PCDT.renderQrToCanvasDataUrl = renderQrToCanvasDataUrl;
  PCDT.renderQrCustomInfo = renderQrCustomInfo;
  PCDT.insertQrCodeToWord = insertQrCodeToWord;
  PCDT.insertCustomQrToWord = insertCustomQrToWord;
  PCDT.getWordSelectionText = getWordSelectionText;
})(window.PCDT);
