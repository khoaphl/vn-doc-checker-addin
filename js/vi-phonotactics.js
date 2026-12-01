// Vietnamese Phonotactics, Typing Error Diagnosis & Weighted Suggestion Engine
// 100% Offline

(function (root) {
  const dict = typeof module !== 'undefined' && module.exports
    ? require('./vi-dictionary.js')
    : root.ViDictionary;
  const compounds = typeof module !== 'undefined' && module.exports
    ? require('./vi-compounds.js')
    : (root.ViCompounds || { hasBigram: () => false });

  // Map Vietnamese accented vowels -> base ASCII letter (without tone or vowel mark)
  const BASE_MAP = {
    à:'a', á:'a', ả:'a', ã:'a', ạ:'a',
    ă:'a', ằ:'a', ắ:'a', ẳ:'a', ẵ:'a', ặ:'a',
    â:'a', ầ:'a', ấ:'a', ẩ:'a', ẫ:'a', ậ:'a',
    è:'e', é:'e', ẻ:'e', ẽ:'e', ẹ:'e',
    ê:'e', ề:'e', ế:'e', ể:'e', ễ:'e', ệ:'e',
    ì:'i', í:'i', ỉ:'i', ĩ:'i', ị:'i',
    ò:'o', ó:'o', ỏ:'o', õ:'o', ọ:'o',
    ô:'o', ồ:'o', ố:'o', ổ:'o', ỗ:'o', ộ:'o',
    ơ:'o', ờ:'o', ớ:'o', ở:'o', ỡ:'o', ợ:'o',
    ù:'u', ú:'u', ủ:'u', ũ:'u', ụ:'u',
    ư:'u', ừ:'u', ứ:'u', ử:'u', ữ:'u', ự:'u',
    ỳ:'y', ý:'y', ỷ:'y', ỹ:'y', ỵ:'y',
    đ:'d',
  };

  // Strip tone mark ONLY, keep vowel quality (ă, â, ê, ô, ơ, ư, đ)
  const NO_TONE_MAP = {
    à:'a', á:'a', ả:'a', ã:'a', ạ:'a',
    ằ:'ă', ắ:'ă', ẳ:'ă', ẵ:'ă', ặ:'ă',
    ầ:'â', ấ:'â', ẩ:'â', ẫ:'â', ậ:'â',
    è:'e', é:'e', ẻ:'e', ẽ:'e', ẹ:'e',
    ề:'ê', ế:'ê', ể:'ê', ễ:'ê', ệ:'ê',
    ì:'i', í:'i', ỉ:'i', ĩ:'i', ị:'i',
    ò:'o', ó:'o', ỏ:'o', õ:'o', ọ:'o',
    ồ:'ô', ố:'ô', ổ:'ô', ỗ:'ô', ộ:'ô',
    ờ:'ơ', ớ:'ơ', ở:'ơ', ỡ:'ơ', ợ:'ơ',
    ù:'u', ú:'u', ủ:'u', ũ:'u', ụ:'u',
    ừ:'ư', ứ:'ư', ử:'ư', ữ:'ư', ự:'ư',
    ỳ:'y', ý:'y', ỷ:'y', ỹ:'y', ỵ:'y',
  };

  // High-frequency Vietnamese syllables (boosted when ranking suggestions)
  const FREQ_BOOST = new Set([
    'của','và','các','có','được','trong','là','cho','không','người','với','một','đã','những',
    'này','tại','về','công','việc','thực','hiện','nhà','nước','đảng','chính','quyền','nghị',
    'quyết','định','kế','hoạch','báo','cáo','thông','tờ','trình','văn','bản','ban','hành',
    'cơ','quan','đơn','vị','tổ','chức','cán','bộ','viên','chức','nhân','dân','xã','phường',
    'huyện','tỉnh','thành','phố','trung','ương','ủy','hội','đồng','bộ','sở','phòng','ngành',
    'chủ','tịch','bí','thư','phó','trưởng','thường','vụ','chấp','kiểm','tra','giám','sát',
    'tuyên','truyền','vận','động','triển','khai','quán','triệt','nâng','cao','chất','lượng',
    'hiệu','quả','phát','bảo','đảm','an','ninh','quốc','kinh','tế','hóa','giáo','dục','đào',
    'tạo','khoa','học','nghệ','môi','trường','tài','nguyên','chính','ngân','sách','đầu','tư',
    'xây','dựng','quản','lý','điều','phối','hợp','tham','mưu','đề','xuất','kiến','giải','pháp',
    'nhiệm','mục','tiêu','chỉ','đạo','kết','quả','luận','hướng','dẫn','chương','quy','chế',
    'ngày','tháng','năm','theo','căn','cứ','luật','số','kính','gửi','nơi','nhận','lưu','ký',
    'tên','họ','chữ','dấu','phát','từ','đến','trên','dưới','giữa','sau','trước','khi','nếu',
    'phải','cần','nên','để','nhằm','góp','phần','hoàn','nhất','trí','thống','nghiêm','túc',
    'kịp','thời','đầy','đủ','đúng','chuẩn','mực','vững','mạnh','toàn','diện','trọng','tâm',
    'sáp','nhập','xử','chẩn','đoán','bổ','sung','sắp','xếp','chỉn','chu','giấu','giếm',
    'xác','xét','trân','chân','nỗ','lực','lãnh','lĩnh','vực','rõ','ràng','chặt','chẽ',
  ]);

  function stripBase(str) {
    let out = '';
    for (let i = 0; i < str.length; i++) {
      const ch = str[i];
      out += BASE_MAP[ch] || ch;
    }
    return out;
  }

  function stripTone(str) {
    let out = '';
    for (let i = 0; i < str.length; i++) {
      const ch = str[i];
      out += NO_TONE_MAP[ch] || ch;
    }
    return out;
  }

  // Build fast indices once
  const byBase = new Map();
  const byNoTone = new Map();
  const byBaseLen = new Map();

  for (const syl of dict.syllableList) {
    const base = stripBase(syl);
    const noTone = stripTone(syl);
    if (!byBase.has(base)) byBase.set(base, []);
    byBase.get(base).push(syl);

    if (!byNoTone.has(noTone)) byNoTone.set(noTone, []);
    byNoTone.get(noTone).push(syl);

    const len = base.length;
    if (!byBaseLen.has(len)) byBaseLen.set(len, []);
    byBaseLen.get(len).push(syl);
  }

  // Apply original casing pattern to a lowercase suggestion
  function matchCase(original, suggestion) {
    if (!original) return suggestion;
    if (original === original.toUpperCase() && original !== original.toLowerCase()) {
      return suggestion.toUpperCase();
    }
    if (original[0] === original[0].toUpperCase() && original.slice(1) === original.slice(1).toLowerCase()) {
      return suggestion[0].toUpperCase() + suggestion.slice(1);
    }
    return suggestion;
  }

  // Vietnamese-weighted substitution cost between two characters
  function charSubCost(a, b) {
    if (a === b) return 0;
    const na = NO_TONE_MAP[a] || a;
    const nb = NO_TONE_MAP[b] || b;
    if (na === nb) return 0.25; // only tone differs
    const ba = BASE_MAP[a] || a;
    const bb = BASE_MAP[b] || b;
    if (ba === bb) return 0.4; // vowel quality or d/đ differs
    // Common Vietnamese confusion letters
    const pair = ba < bb ? ba + bb : bb + ba;
    if (pair === 'sx' || pair === 'ln' || pair === 'dr' || pair === 'iy' || pair === 'ck' || pair === 'dv' || pair === 'dt') {
      return 0.65;
    }
    return 1.0;
  }

  // Weighted Damerau-Levenshtein distance
  function viDistance(a, b) {
    const m = a.length;
    const n = b.length;
    const dp = Array.from({ length: m + 1 }, () => new Float32Array(n + 1));
    for (let i = 0; i <= m; i++) dp[i][0] = i;
    for (let j = 0; j <= n; j++) dp[0][j] = j;

    for (let i = 1; i <= m; i++) {
      for (let j = 1; j <= n; j++) {
        const cost = charSubCost(a[i - 1], b[j - 1]);
        let val = Math.min(
          dp[i - 1][j] + 1.0,
          dp[i][j - 1] + 1.0,
          dp[i - 1][j - 1] + cost
        );
        if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
          val = Math.min(val, dp[i - 2][j - 2] + 0.55);
        }
        dp[i][j] = val;
      }
    }
    return dp[m][n];
  }

  // Tone class lookup for Vietnamese accented vowels: s=sắc, f=huyền, r=hỏi, x=ngã, j=nặng
  const TONE_OF_CHAR = {
    á:'s', ắ:'s', ấ:'s', é:'s', ế:'s', í:'s', ó:'s', ố:'s', ớ:'s', ú:'s', ứ:'s', ý:'s',
    à:'f', ằ:'f', ầ:'f', è:'f', ề:'f', ì:'f', ò:'f', ồ:'f', ờ:'f', ù:'f', ừ:'f', ỳ:'f',
    ả:'r', ẳ:'r', ẩ:'r', ẻ:'r', ể:'r', ỉ:'r', ỏ:'r', ổ:'r', ở:'r', ủ:'r', ử:'r', ỷ:'r',
    ã:'x', ẵ:'x', ẫ:'x', ẽ:'x', ễ:'x', ĩ:'x', õ:'x', ỗ:'x', ỡ:'x', ũ:'x', ữ:'x', ỹ:'x',
    ạ:'j', ặ:'j', ậ:'j', ẹ:'j', ệ:'j', ị:'j', ọ:'j', ộ:'j', ợ:'j', ụ:'j', ự:'j', ỵ:'j',
  };

  function getSyllableTone(syl) {
    for (let i = 0; i < syl.length; i++) {
      const t = TONE_OF_CHAR[syl[i]];
      if (t) return t;
    }
    return '';
  }

  // Decode raw Telex typing mistakes (e.g. "đangr" -> "đảng", "quyeets" -> "quyết", "thuwcj" -> "thực", "dduwowcj" -> "được")
  function decodeTelexSingle(str) {
    const out = [];
    const seen = new Set();
    const push = (w) => {
      if (w && !seen.has(w) && dict.VI_SYLLABLE_SET.has(w)) {
        seen.add(w);
        out.push(w);
      }
    };

    // Apply standard Telex digraphs (dd->đ, aa->â, aw->ă, ee->ê, oo->ô, ow->ơ, uw->ư)
    let norm = str
      .replace(/dd/g, 'đ')
      .replace(/aa/g, 'â')
      .replace(/aw/g, 'ă')
      .replace(/ee/g, 'ê')
      .replace(/oo/g, 'ô')
      .replace(/ow/g, 'ơ')
      .replace(/uw/g, 'ư');
    if (norm.includes('w') && !norm.startsWith('w')) {
      norm = norm.replace(/w/g, 'ư');
    }

    push(norm);

    // Extract single Telex tone key (s, f, r, x, j) either at end or after vowel
    const toneKeys = new Set(['s', 'f', 'r', 'x', 'j']);
    const candidates = [norm];
    if (norm !== str) candidates.push(str);

    for (const cand of candidates) {
      // Check trailing tone key (most common Telex mistake: "đangr", "chinhs", "huyenj", "truyenf")
      const last = cand[cand.length - 1];
      if (cand.length >= 3 && toneKeys.has(last)) {
        const stem = cand.slice(0, -1);
        for (const s of byNoTone.get(stripTone(stem)) || []) {
          if (getSyllableTone(s) === last) push(s);
        }
        if (out.length === 0) {
          for (const s of byBase.get(stripBase(stem)) || []) {
            if (getSyllableTone(s) === last) push(s);
          }
        }
      }
      // Check inner tone key after vowel (e.g. "đarng", "nharns", "queyts")
      for (let i = 1; i < cand.length - 1; i++) {
        const ch = cand[i];
        if (!toneKeys.has(ch)) continue;
        const stem = cand.slice(0, i) + cand.slice(i + 1);
        for (const s of byNoTone.get(stripTone(stem)) || []) {
          if (getSyllableTone(s) === ch) push(s);
        }
      }
    }
    return out;
  }

  function contextBoost(cand, prevLower, nextLower) {
    if (!cand) return 0;
    const hitLeft = prevLower ? compounds.hasBigram(prevLower, cand) : false;
    const hitRight = nextLower ? compounds.hasBigram(cand, nextLower) : false;
    if (hitLeft && hitRight) return -1.25;
    if (hitLeft || hitRight) return -0.85;
    return 0;
  }

  // Detect Telex typos & adjacent key transpositions:
  // e.g. "đnagr" -> "đảng", "qyuết" -> "quyết", "cóa" -> "cáo" (tone-preserving swap!), "turyền" -> "truyền"
  function diagnoseTelexOrTranspose(lower, prevLower = '', nextLower = '') {
    if (lower.length < 3 || lower.length > 10) return null;
    const found = [];
    const seen = new Set([lower]);
    const addFound = (w, score) => {
      if (!w || seen.has(w)) return;
      seen.add(w);
      const freq = FREQ_BOOST.has(w) ? -0.15 : 0;
      const ctx = contextBoost(w, prevLower, nextLower);
      found.push({ word: w, score: score + freq + ctx });
    };

    // 1. Direct Telex decode (no swap needed, e.g. "đangr" -> "đảng", "quyeets" -> "quyết")
    for (const w of decodeTelexSingle(lower)) {
      addFound(w, 0.05);
    }

    // 2. Raw adjacent transposition (e.g. "qyuết" -> "quyết", "đnag" -> "đang")
    //    AND transposition + Telex decode (e.g. "đnagr" -> "đangr" -> "đảng"!)
    for (let i = 0; i < lower.length - 1; i++) {
      if (lower[i] === lower[i + 1]) continue;
      const swapped = lower.slice(0, i) + lower[i + 1] + lower[i] + lower.slice(i + 2);
      if (dict.VI_SYLLABLE_SET.has(swapped)) {
        addFound(swapped, 0.06);
      }
      for (const w of decodeTelexSingle(swapped)) {
        addFound(w, 0.09);
      }
    }

    // 3. Tone-preserving adjacent transposition on tone-stripped skeleton!
    //    e.g. "cóa" (tone='s', noTone='coa') -> swap o/a -> "cao" -> reapply tone 's' -> "cáo"!
    //    e.g. "đnảg" (tone='r', noTone='đnag') -> swap n/a -> "đang" -> reapply tone 'r' -> "đảng"!
    const tone = getSyllableTone(lower);
    const noTone = stripTone(lower);
    if (tone) {
      for (let i = 0; i < noTone.length - 1; i++) {
        if (noTone[i] === noTone[i + 1]) continue;
        const swNoTone = noTone.slice(0, i) + noTone[i + 1] + noTone[i] + noTone.slice(i + 2);
        const listNT = byNoTone.get(swNoTone);
        if (listNT) {
          for (const s of listNT) {
            if (getSyllableTone(s) === tone) addFound(s, 0.05);
          }
        }
      }
      // Also base-skeleton swap with same tone (e.g. "turyền" -> swap u/r -> "truyen" + tone 'f' -> "truyền")
      const base = stripBase(lower);
      for (let i = 0; i < base.length - 1; i++) {
        if (base[i] === base[i + 1]) continue;
        const swBase = base.slice(0, i) + base[i + 1] + base[i] + base.slice(i + 2);
        const listB = byBase.get(swBase);
        if (listB) {
          for (const s of listB) {
            if (getSyllableTone(s) === tone) addFound(s, 0.08);
          }
        }
      }
    }

    if (!found.length) return null;
    found.sort((a, b) => a.score - b.score);
    return {
      suggestions: found.slice(0, 4).map((x) => x.word),
      reason: 'Lỗi gõ phím hoặc đảo thứ tự phím bộ gõ Telex/VNI.',
    };
  }

  // Check if word is two valid Vietnamese syllables stuck together (missing space)
  function trySplitJoinedWord(word) {
    const lower = word.toLowerCase();
    if (lower.length < 3 || lower.length > 16) return null;

    // Case 1: CamelCase boundary (e.g. "củaĐảng", "quyếtĐịnh")
    for (let i = 1; i < word.length; i++) {
      if (word[i] === word[i].toUpperCase() && word[i] !== word[i].toLowerCase() &&
          word[i - 1] === word[i - 1].toLowerCase()) {
        const left = word.slice(0, i);
        const right = word.slice(i);
        if (dict.VI_SYLLABLE_SET.has(left.toLowerCase()) && dict.VI_SYLLABLE_SET.has(right.toLowerCase())) {
          return `${left} ${right}`;
        }
      }
    }

    // Never split Title-Case pure-ASCII proper/brand names like "Thabico", "Vinaco"
    const isTitleCase = word[0] === word[0].toUpperCase() && word[0] !== word[0].toLowerCase() &&
                        word.slice(1) === word.slice(1).toLowerCase();
    const hasDiacritic = /[^\x00-\x7F]/.test(lower);
    if (isTitleCase && !hasDiacritic) return null;

    // Case 2: Two valid Vietnamese syllables stuck together (e.g. "đốcphụ" -> "đốc phụ", "thựchiện" -> "thực hiện")
    let bestSplit = null;
    let bestScore = -1;
    for (let i = 1; i <= lower.length - 1; i++) {
      const l = lower.slice(0, i);
      const r = lower.slice(i);
      if (!dict.VI_SYLLABLE_SET.has(l) || !dict.VI_SYLLABLE_SET.has(r)) continue;
      // Avoid noisy 1-letter splits unless the 1-letter part has a Vietnamese diacritic (e.g. "ởđịa", "ýkiến")
      if ((l.length === 1 && !/[^\x00-\x7F]/.test(l)) || (r.length === 1 && !/[^\x00-\x7F]/.test(r))) {
        continue;
      }
      const lDia = /[^\x00-\x7F]/.test(l);
      const rDia = /[^\x00-\x7F]/.test(r);
      const isCompound = compounds.hasBigram(l, r);
      const freq = (FREQ_BOOST.has(l) ? 2 : 0) + (FREQ_BOOST.has(r) ? 2 : 0);
      // Require strong evidence: verified compound OR at least one syllable has Vietnamese diacritics
      // OR both are >= 2 letters and at least one is high-frequency Vietnamese
      if (!isCompound && !lDia && !rDia && (l.length < 2 || r.length < 2 || freq < 2)) continue;

      const score = (isCompound ? 3.5 : 0) + freq + (lDia ? 1.5 : 0) + (rDia ? 1.5 : 0) + Math.min(l.length, r.length) * 0.25;
      if (score > bestScore) {
        bestScore = score;
        bestSplit = `${word.slice(0, i)} ${word.slice(i)}`;
      }
    }
    return bestSplit;
  }

  // Check specific Vietnamese onset spelling rules (c/k/q, g/gh, ng/ngh)
  function diagnoseOnsetRule(lower) {
    const frontVowels = /^[eèéẻẽẹêềếểễệiìíỉĩịyỳýỷỹỵ]/;
    const backVowels = /^[aàáảãạăằắẳẵặâầấẩẫậoòóỏõọôồốổỗộơờớởỡợuùúủũụưừứửữự]/;

    // ngh + back vowel -> ng (e.g. nghành -> ngành, nghày -> ngày)
    if (lower.startsWith('ngh') && backVowels.test(lower.slice(3))) {
      const fixed = 'ng' + lower.slice(3);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: "ngh" chỉ đứng trước e, ê, i; trước các nguyên âm khác phải viết "ng".',
        };
      }
    }
    // ng + front vowel (e, ê, i) -> ngh (e.g. ngị -> nghị, ngiên -> nghiên)
    if (lower.startsWith('ng') && !lower.startsWith('ngh') && /^[eèéẻẽẹêềếểễệiìíỉĩị]/.test(lower.slice(2))) {
      const fixed = 'ngh' + lower.slice(2);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: trước nguyên âm e, ê, i phải viết "ngh" thay vì "ng".',
        };
      }
    }
    // gh + back vowel -> g
    if (lower.startsWith('gh') && backVowels.test(lower.slice(2))) {
      const fixed = 'g' + lower.slice(2);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: "gh" chỉ đứng trước e, ê, i; trước các nguyên âm khác phải viết "g".',
        };
      }
    }
    // g + e, ê -> gh
    if (lower.startsWith('g') && !lower.startsWith('gh') && !lower.startsWith('gi') && /^[eèéẻẽẹêềếểễệ]/.test(lower.slice(1))) {
      const fixed = 'gh' + lower.slice(1);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: trước nguyên âm e, ê phải viết "gh" thay vì "g".',
        };
      }
    }
    // c + e, ê, i, y -> k (excluding ch)
    if (lower.startsWith('c') && !lower.startsWith('ch') && frontVowels.test(lower.slice(1))) {
      const fixed = 'k' + lower.slice(1);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: trước nguyên âm e, ê, i, y phải viết "k" thay vì "c".',
        };
      }
    }
    // k + back vowel -> c (excluding kh)
    if (lower.startsWith('k') && !lower.startsWith('kh') && backVowels.test(lower.slice(1))) {
      const fixed = 'c' + lower.slice(1);
      if (dict.VI_SYLLABLE_SET.has(fixed)) {
        return {
          suggestion: fixed,
          reason: 'Quy tắc chính tả: "k" chỉ đứng trước e, ê, i, y; trước các nguyên âm khác phải viết "c".',
        };
      }
    }
    return null;
  }

  // Detect duplicated trailing/inner letter from Telex/VNI typo (e.g., "ngườii", "thựcc", "quyếtt")
  function diagnoseDuplicateChar(lower) {
    if (/(.)\1/.test(lower)) {
      const dedup = lower.replace(/(.)\1+/g, '$1');
      if (dedup !== lower && dict.VI_SYLLABLE_SET.has(dedup)) {
        return {
          suggestion: dedup,
          reason: 'Lỗi gõ lặp ký tự (thường do kẹt phím hoặc bộ gõ Telex/VNI).',
        };
      }
    }
    return null;
  }

  function isValidSyllable(lower) {
    const nfc = String(lower || '').normalize('NFC').toLowerCase();
    return dict.VI_SYLLABLE_SET.has(nfc) || dict.VI_WHITELIST_SET.has(nfc);
  }

  function isRomanNumeral(word) {
    return /^(?=[MDCLXVI])M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})$/.test(word);
  }

  // Generate top N ranked suggestions for a misspelled Vietnamese word (with scores if requested)
  function getSuggestionsScored(originalWord, maxSuggestions = 4, prevWord = '', nextWord = '') {
    const origNfc = String(originalWord || '').normalize('NFC');
    const lower = origNfc.toLowerCase();
    const prevLower = prevWord ? String(prevWord).normalize('NFC').toLowerCase() : '';
    const nextLower = nextWord ? String(nextWord).normalize('NFC').toLowerCase() : '';
    const results = [];
    const seen = new Set([lower]);
    let hasContextHit = false;

    function addCandidate(cand, score) {
      if (!cand || seen.has(cand)) return;
      seen.add(cand);
      const boost = FREQ_BOOST.has(cand) ? -0.22 : 0;
      const ctx = contextBoost(cand, prevLower, nextLower);
      if (ctx < 0) hasContextHit = true;
      results.push({ word: matchCase(origNfc, cand), score: score + boost + ctx, rawDist: score });
    }

    // 1. Exact onset rule fix
    const onset = diagnoseOnsetRule(lower);
    if (onset) addCandidate(onset.suggestion, 0.05);

    // 2. Duplicate char fix
    const dup = diagnoseDuplicateChar(lower);
    if (dup) addCandidate(dup.suggestion, 0.08);

    // 3. Telex / adjacent transposition fix (e.g. "đnagr" -> "đảng", "cóa" -> "cáo")
    const telex = diagnoseTelexOrTranspose(lower, prevLower, nextLower);
    if (telex) {
      telex.suggestions.forEach((w, idx) => addCandidate(w, 0.06 + idx * 0.04));
    }

    // 4. Joined two-word split (e.g. "đốcphụ" -> "đốc phụ")
    const split = trySplitJoinedWord(origNfc);
    if (split) {
      seen.add(split.toLowerCase());
      results.push({ word: split, score: 0.1, rawDist: 0.1 });
    }

    // 5. Same no-tone skeleton (only tone mark wrong/missing)
    const noTone = stripTone(lower);
    const sameNoTone = byNoTone.get(noTone) || [];
    for (const c of sameNoTone) {
      addCandidate(c, viDistance(lower, c));
    }

    // 6. Same ASCII base skeleton (missing/wrong vowel diacritics or d/đ, e.g., "quyet" -> "quyết")
    const base = stripBase(lower);
    const sameBase = byBase.get(base) || [];
    for (const c of sameBase) {
      addCandidate(c, viDistance(lower, c));
    }

    // 7. Nearby length candidates (edit distance <= 1.75)
    //    Also scan when context words exist and no compound-bigram match has been found yet
    const needNearby = results.length < maxSuggestions || ((prevLower || nextLower) && !hasContextHit);
    if (needNearby && base.length >= 2 && base.length <= 9) {
      for (let len = Math.max(1, base.length - 1); len <= base.length + 1; len++) {
        const list = byBaseLen.get(len) || [];
        for (let i = 0; i < list.length; i++) {
          const cand = list[i];
          if (seen.has(cand)) continue;
          const cb = stripBase(cand);
          if (cb[0] !== base[0] && cb[cb.length - 1] !== base[base.length - 1]) {
            const c0 = cb[0], b0 = base[0];
            const okPair = (c0 === 's' && b0 === 'x') || (c0 === 'x' && b0 === 's') ||
                           (c0 === 'l' && b0 === 'n') || (c0 === 'n' && b0 === 'l') ||
                           (c0 === 'c' && b0 === 'k') || (c0 === 'k' && b0 === 'c') ||
                           (c0 === 'c' && b0 === 't') || (c0 === 't' && b0 === 'c') ||
                           (c0 === 'd' && (b0 === 'r' || b0 === 'g')) || (b0 === 'd' && (c0 === 'r' || c0 === 'g'));
            if (!okPair) continue;
          }
          const d = viDistance(lower, cand);
          if (d <= 1.75) {
            addCandidate(cand, d);
          }
        }
      }
    }

    results.sort((x, y) => x.score - y.score);
    return results.slice(0, maxSuggestions);
  }

  function getSuggestions(originalWord, maxSuggestions = 4, prevWord = '', nextWord = '') {
    return getSuggestionsScored(originalWord, maxSuggestions, prevWord, nextWord).map((r) => r.word);
  }

  function diagnoseWord(originalWord, prevWord = '', nextWord = '') {
    const origNfc = String(originalWord || '').normalize('NFC');
    const lower = origNfc.toLowerCase();
    const prevLower = prevWord ? String(prevWord).normalize('NFC').toLowerCase() : '';
    const nextLower = nextWord ? String(nextWord).normalize('NFC').toLowerCase() : '';
    const isAllCaps = origNfc === origNfc.toUpperCase() && origNfc !== origNfc.toLowerCase();
    const isTitleCase = !isAllCaps && origNfc[0] === origNfc[0].toUpperCase() && origNfc[0] !== origNfc[0].toLowerCase();
    const hasDiacritic = /[^\x00-\x7F]/.test(lower);

    // 1. Definite Vietnamese orthographic & mechanical typos (ALWAYS flagged with suggestions)
    const onset = diagnoseOnsetRule(lower);
    if (onset) {
      return {
        kind: 'onset',
        reason: onset.reason,
        suggestions: getSuggestions(origNfc, 4, prevWord, nextWord),
      };
    }

    const dup = diagnoseDuplicateChar(lower);
    if (dup) {
      return {
        kind: 'duplicate',
        reason: dup.reason,
        suggestions: getSuggestions(origNfc, 4, prevWord, nextWord),
      };
    }

    // Joined two-word split (e.g. "đốcphụ" -> "đốc phụ", "thựchiện" -> "thực hiện")
    const split = trySplitJoinedWord(origNfc);
    if (split) {
      return {
        kind: 'split',
        reason: 'Lỗi gõ dính hai chữ (thiếu khoảng trắng giữa hai tiếng).',
        suggestions: [split],
      };
    }

    // Telex & adjacent-character transposition typos (e.g. "đnagr" -> "đảng", "cóa" -> "cáo", "quyeets" -> "quyết")
    if (!isAllCaps || lower.length <= 7) {
      const telex = diagnoseTelexOrTranspose(lower, prevLower, nextLower);
      if (telex) {
        return {
          kind: 'telex_transpose',
          reason: telex.reason,
          suggestions: getSuggestions(origNfc, 4, prevWord, nextWord),
        };
      }
    }

    // Vietnamese word with diacritics missing/wrong tone mark (e.g. "đươc" -> "được", "quyêt" -> "quyết")
    const noTone = stripTone(lower);
    if (hasDiacritic && byNoTone.has(noTone)) {
      return {
        kind: 'missing_tone',
        reason: 'Thiếu hoặc nhầm dấu thanh tiếng Việt.',
        suggestions: getSuggestions(origNfc, 4, prevWord, nextWord),
      };
    }

    // 2. Unknown ALL-CAPS acronyms (e.g. "CSDLĐV", "TCCSĐ", "BCĐTW") -> calm review notice ONLY
    if (isAllCaps && origNfc.length >= 2) {
      return {
        kind: 'acronym_review',
        reason: 'Từ viết tắt chưa xác định rõ — vui lòng kiểm tra lại (bấm "+ Từ điển" nếu là viết tắt chuẩn của đơn vị).',
        suggestions: [],
      };
    }

    // 3. Unknown Title-Case proper nouns / brands / organizations (e.g. "Thabico", "Zylophant") -> calm review notice ONLY
    if (isTitleCase && !hasDiacritic) {
      return {
        kind: 'unknown_review',
        reason: 'Tên riêng / từ nước ngoài chưa có trong từ điển — vui lòng xem lại (bấm "+ Từ điển" nếu viết đúng).',
        suggestions: [],
      };
    }

    // 4. Lowercase pure-ASCII missing Vietnamese diacritics (e.g. "quyet" -> "quyết")
    if (/^[a-z]+$/.test(lower) && byBase.has(lower)) {
      return {
        kind: 'ascii_missing_diacritics',
        reason: 'Từ tiếng Việt bị gõ thiếu dấu thanh hoặc dấu mũ (Telex/VNI).',
        suggestions: getSuggestions(origNfc, 4, prevWord, nextWord),
      };
    }

    // 5. Close Vietnamese typo (contains Vietnamese diacritics OR very close single-edit typo on lowercase word)
    if (!isTitleCase && (hasDiacritic || lower.length <= 7)) {
      const scored = getSuggestionsScored(origNfc, 4, prevWord, nextWord);
      if (scored.length > 0 && (hasDiacritic ? scored[0].rawDist <= 1.5 : scored[0].rawDist <= 1.0)) {
        return {
          kind: 'close_typo',
          reason: 'Từ sai chính tả hoặc gõ nhầm phím.',
          suggestions: scored.map((r) => r.word),
        };
      }
    }

    // 6. Anything else unrecognized (proper names, foreign terms, specialized jargon) -> calm review notice ONLY
    return {
      kind: 'unknown_review',
      reason: 'Từ / cụm từ chưa xác định rõ trong từ điển — vui lòng xem lại (bấm "+ Từ điển" nếu viết đúng).',
      suggestions: [],
    };
  }

  const api = {
    stripBase,
    stripTone,
    matchCase,
    viDistance,
    isValidSyllable,
    isRomanNumeral,
    getSuggestions,
    diagnoseWord,
  };

  if (typeof module !== 'undefined' && module.exports) {
    module.exports = api;
  } else {
    root.ViPhonotactics = api;
  }
})(typeof window !== 'undefined' ? window : globalThis);
