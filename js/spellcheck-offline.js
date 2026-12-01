window.PCDT = window.PCDT || {};

(function (PCDT) {
  let dictCache = null;

  const TECH_ALLOWLIST = new Set([
    "http", "https", "www", "com", "vn", "org", "net", "edu", "gov",
    "pdf", "doc", "docx", "xls", "xlsx", "ppt", "pptx", "txt", "json", "xml", "html", "css", "js",
    "file", "email", "online", "offline", "server", "local", "localhost", "port",
    "add", "addin", "word", "excel", "powerpoint", "outlook", "teams", "zoom", "zalo",
    "google", "gemini", "office", "windows", "microsoft", "android", "ios",
    "recloser", "scada", "dms", "oms", "pmis", "cmis", "erp", "hrms", "doffice", "eoffice",
    "internet", "website", "software", "hardware", "usb", "lan", "wan", "vpn", "wifi", "ip",
    "iso", "tcvn", "qcvn", "iec", "ieee", "kpi", "saidi", "saifi", "maifi",
    "pt", "mm", "cm", "dm", "km", "mg", "kg", "kv", "kw", "mw", "mva", "mvar", "kva", "kvar", "kwh", "hz", "ma",
    "btlt", "btct", "acxh", "cxv", "cxh", "cvv", "hdpe", "pvc", "fco", "lbs", "mccb", "mcb", "dcu",
    "cosse", "boulon", "bulông", "collier", "uclevis", "muller", "duplex", "composite", "polymer", "silicon", "hotline"
  ]);

  const VN_DIACRITIC_RE = /[àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]/i;
  const SKIP_SPAN_RE = /https?:\/\/\S+|www\.\S+|[\w.+-]+@[\w-]+\.[\w.-]+|\b\d+[\p{L}\-\/.]*\/[\p{L}0-9\-\/.]+|\b[A-ZĐ]{1,5}\d+[A-ZĐ0-9\-]*\b/gu;

  function isWordChar(ch) {
    if (!ch) return false;
    return /[\p{L}\p{N}_]/u.test(ch);
  }

  function preserveCase(source, target) {
    if (!source || !target) return target;
    if (source === source.toUpperCase() && source !== source.toLowerCase()) {
      return target.toUpperCase();
    }
    if (source[0] === source[0].toUpperCase() && source[0] !== source[0].toLowerCase()) {
      return target[0].toUpperCase() + target.slice(1);
    }
    return target;
  }

  async function loadOfflineDictionaries() {
    if (dictCache) return dictCache;

    const [syllablesRes, typosRes, evnRes] = await Promise.all([
      fetch("data/vn-syllables.json").then((r) => (r.ok ? r.json() : [])).catch(() => []),
      fetch("data/common-typos.json").then((r) => (r.ok ? r.json() : { typos: [] })).catch(() => ({ typos: [] })),
      fetch("data/evn-dict.json").then((r) => (r.ok ? r.json() : { terms: [] })).catch(() => ({ terms: [] }))
    ]);

    const syllableSet = new Set((Array.isArray(syllablesRes) ? syllablesRes : []).map((s) => s.normalize("NFC").toLowerCase()));
    if (window.ViDictionary && window.ViDictionary.VI_SYLLABLE_SET) {
      window.ViDictionary.VI_SYLLABLE_SET.forEach((s) => syllableSet.add(s));
    }

    const typoList = (typosRes && Array.isArray(typosRes.typos) ? typosRes.typos : []).filter((t) => !t.skip && t.wrong);

    const evnTermSet = new Set();
    const evnTokenSet = new Set();
    const terms = evnRes && Array.isArray(evnRes.terms) ? evnRes.terms : [];
    terms.forEach((term) => {
      const clean = (term || "").normalize("NFC").trim();
      if (!clean) return;
      evnTermSet.add(clean.toLowerCase());
      clean.split(/[\s\-\/]+/).forEach((part) => {
        if (part) evnTokenSet.add(part.toLowerCase());
      });
    });

    if (window.ViDictionary && window.ViDictionary.VI_WHITELIST_SET) {
      TECH_ALLOWLIST.forEach((w) => window.ViDictionary.VI_WHITELIST_SET.add(w));
      evnTokenSet.forEach((w) => window.ViDictionary.VI_WHITELIST_SET.add(w));
    }

    dictCache = { syllableSet, typoList, evnTermSet, evnTokenSet };
    return dictCache;
  }

  function isExcludedToken(token, customDictSet) {
    if (!token || token.length < 2) return true;
    const lower = token.normalize("NFC").toLowerCase();

    if (/^\d+$/.test(token) || /\d/.test(token)) return true;
    if (token === token.toUpperCase() && token !== token.toLowerCase()) return true;
    if (window.ViPhonotactics && window.ViPhonotactics.isRomanNumeral(token)) return true;

    if (dictCache.evnTermSet.has(lower) || dictCache.evnTokenSet.has(lower)) return true;
    if (TECH_ALLOWLIST.has(lower)) return true;
    if (customDictSet.has(lower)) return true;
    if (window.ViDictionary && window.ViDictionary.VI_WHITELIST_SET && window.ViDictionary.VI_WHITELIST_SET.has(lower)) {
      return true;
    }

    return false;
  }

  function getSkipRanges(text) {
    const ranges = [];
    SKIP_SPAN_RE.lastIndex = 0;
    let m;
    while ((m = SKIP_SPAN_RE.exec(text)) !== null) {
      ranges.push([m.index, m.index + m[0].length]);
    }
    return ranges;
  }

  function inRanges(start, end, ranges) {
    for (let i = 0; i < ranges.length; i++) {
      if (start < ranges[i][1] && end > ranges[i][0]) return true;
    }
    return false;
  }

  /**
   * Kiểm tra chính tả, ngữ âm, từ ghép (70.000 bigram), câu từ công vụ & viết hoa NĐ 30 Offline:
   * - Lớp 1: Chẩn đoán ngữ âm ViPhonotactics (quy tắc c/k/g/gh/ng/ngh, đảo phím Telex, dính chữ, lặp phím) + xếp hạng gợi ý theo 70.000 từ ghép ViCompounds
   * - Lớp 2: Cặp từ dễ nhầm (common-typos.json + ViRules.compiledSpelling), câu từ công vụ (compiledGrammar), viết hoa NĐ 30 (compiledCapitalization), lặp từ liền kề
   * - Lớp 3: Loại trừ evn-dict.json, Global Ignore và Từ điển riêng của người dùng
   */
  async function runStep2OfflineSpelling(documentText, options = {}) {
    const rulesOnly = Boolean(options.rulesOnly);
    if (!rulesOnly) {
      PCDT.setStatus("Bước 2/3 (Offline): Đang kiểm tra chính tả, ngữ âm & 70.000 từ ghép tiếng Việt...");
    }
    await loadOfflineDictionaries();

    const customDictSet = new Set(PCDT.getCustomDict().map((w) => w.normalize("NFC").toLowerCase()));
    const lines = (documentText || "").split(/\r?\n/);
    const issues = [];
    const seenQuotes = new Set();
    const viRules = window.ViRules;
    const viPhono = window.ViPhonotactics;

    for (const rawLine of lines) {
      const line = rawLine.replace(/[\u200B\u200C\u200D\uFEFF\u00AD]/g, "").normalize("NFC").trim();
      if (!line) continue;

      const skipRanges = getSkipRanges(line);
      const occupied = [];

      // 0. Ưu tiên cao nhất: Từ điển từ sai cố định của đơn vị (tusai)
      const customWrongList = PCDT.getCustomWrongDict ? PCDT.getCustomWrongDict() : [];
      const lineLower0 = line.toLowerCase();
      for (const pair of customWrongList) {
        const needle = (pair.wrong || "").normalize("NFC").toLowerCase();
        if (!needle) continue;
        let searchIdx = 0;
        while (searchIdx < lineLower0.length) {
          const foundIdx = lineLower0.indexOf(needle, searchIdx);
          if (foundIdx === -1) break;
          const endIdx = foundIdx + needle.length;
          const beforeChar = foundIdx > 0 ? line[foundIdx - 1] : "";
          const afterChar = endIdx < line.length ? line[endIdx] : "";
          if (!isWordChar(beforeChar) && !isWordChar(afterChar) && !inRanges(foundIdx, endIdx, skipRanges)) {
            const exactQuote = line.slice(foundIdx, endIdx);
            const key = `TUSAI::${exactQuote.toLowerCase()}`;
            if (!seenQuotes.has(key)) {
              seenQuotes.add(key);
              occupied.push([foundIdx, endIdx]);
              const replacement = preserveCase(exactQuote, (pair.right || "").normalize("NFC"));
              issues.push({
                category: "Chính tả",
                checkType: "spelling_custom_wrong",
                quote: exactQuote,
                issue: `Từ/cụm từ "${exactQuote}" nằm trong Từ điển từ sai cố định của đơn vị.`,
                suggestion: `Đề xuất sửa bắt buộc thành "${replacement}".`,
                replacement
              });
            }
          }
          searchIdx = endIdx;
        }
      }

      // 0.5. Bắt lỗi kẹt phím Shift (VD: "THực", "KẾt") & lỗi dính số với chữ (VD: "15ngày", trừ đơn vị điện 22kV, 160kVA...)
      const shiftStuckRe = /(?<!\p{L})(\p{Lu}{2})(\p{Ll}+)(?!\p{L})/gu;
      let sm;
      while ((sm = shiftStuckRe.exec(line)) !== null) {
        const start = sm.index;
        const end = start + sm[0].length;
        if (inRanges(start, end, skipRanges) || inRanges(start, end, occupied)) continue;
        const matched = sm[0];
        if (matched.length < 3 || customDictSet.has(matched.toLowerCase())) continue;
        // Bỏ qua các dạng viết tắt chuẩn có đuôi thường (VD: QĐ, ĐCLa, ĐMTh, kWh...)
        if (/^(ĐCLa|ĐMTh|VNeID|MacOS|IPad|IPhone)$/i.test(matched)) continue;
        const fixed = matched[0] + matched.slice(1).toLowerCase();
        const key = `SHIFT::${matched}`;
        if (seenQuotes.has(key)) continue;
        seenQuotes.add(key);
        occupied.push([start, end]);
        issues.push({
          category: "Chính tả",
          checkType: "spelling_shift_stuck",
          quote: matched,
          issue: `Lỗi kẹt phím Shift gõ lẫn 2 chữ hoa đầu ("${matched}").`,
          suggestion: `Sửa thành "${fixed}".`,
          replacement: fixed
        });
      }

      const gluedNumWordRe = /(?<![\p{L}\d\/\-])(\d+)([\p{L}]{2,})(?!\p{L})/gu;
      const ELECTRIC_UNIT_RE = /^(kv|kva|kvar|kw|kwh|mw|mva|mvar|mwh|mm|cm|dm|km|kg|mg|ml|hz|khz|mhz|ghz|pt|px|mb|gb|tb|pha|p\d*|d\d*|a\d*|v\d*|c\d*|st|nd|rd|th)$/i;
      let gm;
      while ((gm = gluedNumWordRe.exec(line)) !== null) {
        const start = gm.index;
        const end = start + gm[0].length;
        if (inRanges(start, end, skipRanges) || inRanges(start, end, occupied)) continue;
        const numPart = gm[1];
        const wordPart = gm[2];
        if (ELECTRIC_UNIT_RE.test(wordPart)) continue;
        if (wordPart === wordPart.toUpperCase()) continue; // Bỏ qua mã thiết bị kiểu 3P, 4D, 10KA
        const matched = gm[0];
        const fixed = `${numPart} ${wordPart}`;
        const key = `GLUED::${matched}`;
        if (seenQuotes.has(key)) continue;
        seenQuotes.add(key);
        occupied.push([start, end]);
        issues.push({
          category: "Chính tả",
          checkType: "spelling_glued_num",
          quote: matched,
          issue: `Lỗi gõ dính số với chữ ("${matched}").`,
          suggestion: `Tách khoảng trắng thành "${fixed}".`,
          replacement: fixed
        });
      }

      // 1. Kiểm tra cặp từ nhầm trong common-typos.json
      const lineLower = line.toLowerCase();
      for (const item of dictCache.typoList) {
        const needle = item.wrong.normalize("NFC").toLowerCase();
        let searchIdx = 0;
        while (searchIdx < lineLower.length) {
          const foundIdx = lineLower.indexOf(needle, searchIdx);
          if (foundIdx === -1) break;
          const endIdx = foundIdx + needle.length;
          const beforeChar = foundIdx > 0 ? line[foundIdx - 1] : "";
          const afterChar = endIdx < line.length ? line[endIdx] : "";
          if (!isWordChar(beforeChar) && !isWordChar(afterChar) && !inRanges(foundIdx, endIdx, skipRanges)) {
            const exactQuote = line.slice(foundIdx, endIdx);
            const key = `L2::${exactQuote.toLowerCase()}`;
            if (!customDictSet.has(exactQuote.toLowerCase()) && !seenQuotes.has(key)) {
              seenQuotes.add(key);
              occupied.push([foundIdx, endIdx]);
              const replacement = preserveCase(exactQuote, item.replacement.normalize("NFC"));
              issues.push({
                category: "Chính tả",
                checkType: "spelling_offline_typo",
                quote: exactQuote,
                issue: item.reason || `Từ/cụm từ "${exactQuote}" viết sai chính tả hoặc dùng từ dễ nhầm.`,
                suggestion: `Đề xuất sửa thành "${replacement}".`,
                replacement
              });
            }
          }
          searchIdx = endIdx;
        }
      }

      // 2. Kiểm tra bộ quy tắc ViRules (~150+ cặp từ nhầm, câu từ rườm rà, khẩu ngữ, viết hoa NĐ 30 & QĐ 4148)
      if (viRules) {
        const ruleGroups = [
          { list: viRules.compiledSpelling, applyCase: true },
          { list: viRules.compiledGrammar, applyCase: true },
          { list: viRules.compiledInformal, applyCase: true },
          { list: viRules.compiledCapitalization, applyCase: false }
        ];

        for (const group of ruleGroups) {
          for (const rule of group.list || []) {
            rule.regex.lastIndex = 0;
            let m;
            while ((m = rule.regex.exec(line)) !== null) {
              const start = m.index;
              const end = start + m[0].length;
              if (inRanges(start, end, skipRanges) || inRanges(start, end, occupied)) continue;
              const matched = m[0];
              const replacement = group.applyCase ? preserveCase(matched, rule.right) : rule.right;
              if (matched === replacement || customDictSet.has(matched.toLowerCase())) continue;

              const key = `VR::${matched}`;
              if (seenQuotes.has(key)) continue;
              seenQuotes.add(key);
              occupied.push([start, end]);

              issues.push({
                category: "Chính tả",
                checkType: "spelling_offline_rule",
                quote: matched,
                issue: rule.reason,
                suggestion: `Đề xuất sửa thành "${replacement}".`,
                replacement
              });
            }
          }
        }

        // Lặp từ liền kề (loại trừ từ láy hợp lệ VALID_REDUPLICATIVES)
        const dupWordRe = /(?<!\p{L})(\p{L}{2,})\s+\1(?!\p{L})/giu;
        let dm;
        while ((dm = dupWordRe.exec(line)) !== null) {
          const start = dm.index;
          const end = start + dm[0].length;
          if (inRanges(start, end, skipRanges) || inRanges(start, end, occupied)) continue;
          const single = dm[1];
          if (viRules.VALID_REDUPLICATIVES && viRules.VALID_REDUPLICATIVES.has(single.toLowerCase())) continue;
          if (viPhono && viPhono.isRomanNumeral(single)) continue;

          const key = `DUP::${dm[0].toLowerCase()}`;
          if (seenQuotes.has(key)) continue;
          seenQuotes.add(key);
          occupied.push([start, end]);

          issues.push({
            category: "Chính tả",
            checkType: "spelling_offline_dup",
            quote: dm[0],
            issue: `Từ "${single}" bị lặp lại 2 lần liên tiếp.`,
            suggestion: `Đề xuất rút gọn thành "${single}".`,
            replacement: single
          });
        }
      }

      if (rulesOnly) continue;

      // 3. LỚP 1 & LỚP 3: Chẩn đoán từng âm tiết với ViPhonotactics + 70.000 từ ghép ViCompounds
      const wordRe = /\p{L}+/gu;
      const wordTokens = [];
      let wm;
      while ((wm = wordRe.exec(line)) !== null) {
        wordTokens.push({ word: wm[0], start: wm.index, end: wm.index + wm[0].length });
      }

      for (let ti = 0; ti < wordTokens.length; ti++) {
        const { word: token, start, end } = wordTokens[ti];
        if (inRanges(start, end, skipRanges) || inRanges(start, end, occupied)) continue;
        if (isExcludedToken(token, customDictSet)) continue;

        const lower = token.toLowerCase();
        const hasVnDiacritic = VN_DIACRITIC_RE.test(lower);
        const isAllLower = token === lower;

        if (!hasVnDiacritic && !isAllLower) continue;
        if (dictCache.syllableSet.has(lower)) continue;
        if (viPhono && viPhono.isValidSyllable(lower)) continue;

        const key = `L1::${token}`;
        if (seenQuotes.has(key)) continue;
        seenQuotes.add(key);

        let prevWord = "";
        if (ti > 0 && /^[ \t]+$/.test(line.slice(wordTokens[ti - 1].end, start))) {
          prevWord = wordTokens[ti - 1].word;
        }
        let nextWord = "";
        if (ti + 1 < wordTokens.length && /^[ \t]+$/.test(line.slice(end, wordTokens[ti + 1].start))) {
          nextWord = wordTokens[ti + 1].word;
        }

        let reason = `Âm tiết "${token}" không có trong từ điển tiếng Việt chuẩn.`;
        let suggestionText = "Kiểm tra lại lỗi gõ phím/bỏ dấu tiếng Việt, hoặc thêm vào 'Từ điển riêng Offline' nếu là tên riêng/thuật ngữ đúng.";
        let bestReplacement = "";

        if (viPhono && typeof viPhono.diagnoseWord === "function") {
          const diag = viPhono.diagnoseWord(token, prevWord, nextWord);
          if (diag && diag.suggestions && diag.suggestions.length > 0) {
            bestReplacement = diag.suggestions[0];
            reason = `${diag.reason || reason}`;
            const alt = diag.suggestions.length > 1 ? ` (hoặc: ${diag.suggestions.slice(1).join(", ")})` : "";
            suggestionText = `Đề xuất sửa thành "${bestReplacement}"${alt}.`;
          }
        }

        const contextRadius = 22;
        const ctxStart = Math.max(0, start - contextRadius);
        const ctxEnd = Math.min(line.length, end + contextRadius);
        const quoteWithContext =
          bestReplacement && (prevWord || nextWord)
            ? [prevWord, token, nextWord].filter(Boolean).join(" ")
            : line.slice(ctxStart, ctxEnd).trim();
        const replacementWithContext =
          bestReplacement && (prevWord || nextWord)
            ? [prevWord, bestReplacement, nextWord].filter(Boolean).join(" ")
            : bestReplacement;

        issues.push({
          category: "Chính tả",
          checkType: "spelling_offline_syllable",
          quote: bestReplacement ? quoteWithContext : token,
          issue: reason,
          suggestion: suggestionText,
          replacement: replacementWithContext
        });
      }
    }

    return issues;
  }

  PCDT.runStep2OfflineSpelling = runStep2OfflineSpelling;
})(window.PCDT);
