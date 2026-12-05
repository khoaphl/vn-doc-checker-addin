window.PCDT = window.PCDT || {};

(function (PCDT) {
  const SHIELD_SETTINGS_KEY = "pcdt_privacy_shield_v30";

  const MASK_CATEGORIES = [
    { id: "DOI_TUONG", label: "Đối tượng / Họ tên cá nhân", example: "[DOI_TUONG_01]" },
    { id: "THOI_GIAN", label: "Thời gian / Mốc nhạy cảm", example: "[THOI_GIAN_01]" },
    { id: "DIA_DIEM", label: "Địa điểm / Địa chỉ / Thửa đất", example: "[DIA_DIEM_01]" },
    { id: "THONG_TIN_CA_NHAN", label: "SĐT / CCCD / Email / Cá nhân", example: "[THONG_TIN_CA_NHAN_01]" },
    { id: "TO_CHUC", label: "Tổ chức / Nhà thầu / Gói thầu", example: "[TO_CHUC_01]" },
    { id: "CHUYEN_AN", label: "Chuyên án / Vụ việc nhạy cảm", example: "[CHUYEN_AN_01]" },
    { id: "HO_SO_MAT", label: "Hồ sơ / Số hiệu nội bộ", example: "[HO_SO_MAT_01]" },
    { id: "PHUONG_TIEN", label: "Phương tiện / Biển kiểm soát", example: "[PHUONG_TIEN_01]" },
    { id: "TAI_CHINH", label: "Tài khoản / Số tiền nhạy cảm", example: "[TAI_CHINH_01]" },
    { id: "DU_LIEU_MAT", label: "Dữ liệu nhạy cảm đặc thù khác", example: "[DU_LIEU_MAT_01]" }
  ];

  const DEFAULT_SHIELD_SETTINGS = {
    enabled: true, // Mặc định BẬT cho Cloud AI
    forceOnLocalLan: false, // Khi dùng Ollama/vLLM LAN nội bộ thì tự tắt để tối ưu tốc độ
    layer1_aliases: true, // Tên tắt & nhân xưng liên quan (ông Nam -> cùng mã Nguyễn Văn Nam)
    layer2_secret_cases: true, // Chuyên án, vụ việc, hồ sơ mật
    layer3_persons: true, // Họ tên người Việt & danh bạ nhân sự
    layer4_orgs_tenders: true, // Công ty đối tác, nhà thầu, gói thầu, ngân hàng
    layer5_addresses: true, // Địa chỉ số nhà, đường, thửa đất, tọa độ
    layer6_identifiers: true, // SĐT, CCCD, CMND, STK, Biển số, MST, Email, API Key
    layer7_block_raw_media: true, // Chặn gửi ảnh/PDF thô lên Cloud (ép trích xuất/OCR cục bộ)
    customRules: [] // [{ phrase: "...", category: "DU_LIEU_MAT" }]
  };

  // Các cụm cơ quan hành chính / ngành điện phổ quát KHÔNG mã hóa để giữ đúng ngữ cảnh thể thức
  const SAFE_ORG_WHITELIST_RE =
    /^(cộng hòa xã hội|độc lập|tập đoàn điện lực việt nam|tổng công ty điện lực miền nam|công ty điện lực đồng tháp|đảng cộng sản việt nam|đoàn tncs hồ chí minh|công đoàn điện lực|ủy ban nhân dân|sở công thương|bộ công thương|chính phủ|quốc hội)/i;

  const NON_NAME_WORDS = new Set([
    "giám", "đốc", "phó", "trưởng", "phòng", "ban", "chánh", "chủ", "tịch", "bí", "thư",
    "kế", "toán", "tổ", "thẩm", "định", "chuyên", "công", "ty", "điện", "lực",
    "tháp", "miền", "tổng", "tập", "đoàn", "ủy", "nhân", "dân", "tỉnh",
    "huyện", "xã", "phường", "tháng", "năm", "ngày", "quý", "cộng", "hòa",
    "điều", "khoản", "mục", "chương", "phần", "lưu", "như", "trên", "kính", "gửi", "báo", "cáo"
  ]);
  const INST_PHRASE_RE = /\b(?:công\s+ty|văn\s+phòng|phòng\s+ban|ủy\s+ban|điện\s+lực|tập\s+đoàn|tổng\s+công\s+ty|giám\s+đốc|chủ\s+tịch|bí\s+thư|kế\s+toán)\b/i;

  function normKey(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function escapeRegExp(str) {
    return String(str || "").replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function getShieldSettings() {
    try {
      const raw = JSON.parse(localStorage.getItem(SHIELD_SETTINGS_KEY) || "null");
      if (raw && typeof raw === "object") {
        return {
          ...DEFAULT_SHIELD_SETTINGS,
          ...raw,
          customRules: Array.isArray(raw.customRules) ? raw.customRules : []
        };
      }
    } catch (_e) {}
    return { ...DEFAULT_SHIELD_SETTINGS, customRules: [] };
  }

  function saveShieldSettings(partial) {
    const next = { ...getShieldSettings(), ...partial };
    localStorage.setItem(SHIELD_SETTINGS_KEY, JSON.stringify(next));
    return next;
  }

  function isPrivateLanUrl(urlStr) {
    try {
      const u = new URL(String(urlStr || "").trim());
      const h = u.hostname.toLowerCase();
      return (
        h === "localhost" ||
        h === "127.0.0.1" ||
        h === "::1" ||
        h.startsWith("192.168.") ||
        h.startsWith("10.") ||
        /^172\.(1[6-9]|2\d|3[0-1])\./.test(h)
      );
    } catch (_e) {
      return false;
    }
  }

  function isShieldActiveForAiConfig(aiCfg) {
    const shield = getShieldSettings();
    if (!shield.enabled) return false;
    const cfg = aiCfg || (PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" });
    if (cfg.provider === "offline") return false;
    if (cfg.provider === "ollama") return Boolean(shield.forceOnLocalLan);
    if (cfg.provider === "openai_compat" && isPrivateLanUrl(cfg.openaiUrl)) {
      return Boolean(shield.forceOnLocalLan);
    }
    return true;
  }

  function createSession(existingSession = null) {
    if (existingSession && existingSession.tokenToOrig && existingSession.normToToken) {
      return existingSession;
    }
    return {
      counters: {},
      tokenToOrig: new Map(), // "[DOI_TUONG_01]" -> "Nguyễn Văn A"
      normToToken: new Map(), // "nguyễn văn a" -> "[DOI_TUONG_01]"
      shortAliasMap: new Map(), // "nam" -> "[DOI_TUONG_01]"
      entries: [] // [{ token, original, category }]
    };
  }

  function getOrAssignToken(session, category, originalValue) {
    const cleanOrig = String(originalValue || "").replace(/\s+/g, " ").trim();
    if (!cleanOrig) return originalValue;
    // Nếu bản thân chuỗi đã là thẻ [CAT_01] -> giữ nguyên
    if (/^\[[A-Z_]+_\d{2,3}\]$/.test(cleanOrig)) return cleanOrig;

    const key = `${category}::${normKey(cleanOrig)}`;
    const anyKey = normKey(cleanOrig);
    if (session.normToToken.has(key)) return session.normToToken.get(key);
    if (session.normToToken.has(anyKey)) return session.normToToken.get(anyKey);

    const nextNum = (session.counters[category] || 0) + 1;
    session.counters[category] = nextNum;
    const token = `[${category}_${String(nextNum).padStart(2, "0")}]`;

    session.tokenToOrig.set(token, cleanOrig);
    session.normToToken.set(key, token);
    session.normToToken.set(anyKey, token);
    session.entries.push({ token, original: cleanOrig, category });

    // Nếu là đối tượng (họ tên 2-4 từ) -> ghi nhận tên gọi tắt cuối (VD: Nguyễn Văn Nam -> Nam) cho Lớp 1
    if (category === "DOI_TUONG") {
      const parts = cleanOrig.split(/\s+/);
      if (parts.length >= 2) {
        const givenName = parts[parts.length - 1];
        if (givenName.length >= 2 && !session.shortAliasMap.has(normKey(givenName))) {
          session.shortAliasMap.set(normKey(givenName), token);
        }
      }
    }
    return token;
  }

  // Chỉ thay thế bên ngoài các thẻ [CATEGORY_NN] đã tạo để không bao giờ lồng thẻ
  function replaceOutsideTokens(text, regex, replacerFn) {
    const tokenSplitRe = /(\[[A-Z_]+_\d{2,3}\])/g;
    return String(text || "")
      .split(tokenSplitRe)
      .map((seg) => {
        if (/^\[[A-Z_]+_\d{2,3}\]$/.test(seg)) return seg;
        return seg.replace(regex, replacerFn);
      })
      .join("");
  }

  function looksLikeValidPersonName(candidate) {
    const clean = String(candidate || "").trim();
    if (INST_PHRASE_RE.test(clean)) return false;
    const words = clean.split(/\s+/);
    if (words.length < 2 || words.length > 5) return false;
    let nonCommonCount = 0;
    for (const w of words) {
      const firstChar = w.charAt(0);
      if (firstChar !== firstChar.toUpperCase() || firstChar === firstChar.toLowerCase()) return false;
      if (!NON_NAME_WORDS.has(normKey(w))) nonCommonCount++;
    }
    return nonCommonCount >= 2;
  }

  function maskText(rawText, sessionObj = null, overrideSettings = null) {
    const session = createSession(sessionObj);
    const cfg = overrideSettings || getShieldSettings();
    let out = String(rawText || "");
    if (!out.trim()) return { maskedText: out, session };

    // 0. Quy tắc đánh dấu thủ công của người dùng (ưu tiên cao nhất)
    const customRules = Array.isArray(cfg.customRules) ? cfg.customRules.slice() : [];
    customRules
      .filter((r) => r && String(r.phrase || "").trim().length >= 2)
      .sort((a, b) => b.phrase.length - a.phrase.length)
      .forEach((rule) => {
        const cat = rule.category || "DU_LIEU_MAT";
        const re = new RegExp(escapeRegExp(rule.phrase.trim()), "gi");
        out = replaceOutsideTokens(out, re, (m) => getOrAssignToken(session, cat, m));
      });

    // Lớp 6: SĐT, CCCD 12 số, CMND 9 số, STK, Biển số, Email, API Key, MST
    if (cfg.layer6_identifiers) {
      // API Keys (AIza..., sk-...)
      out = replaceOutsideTokens(out, /\b(AIza[0-9A-Za-z\-_]{25,}|sk-[0-9A-Za-z\-_]{20,})\b/g, (m) =>
        getOrAssignToken(session, "DU_LIEU_MAT", m)
      );
      // Email
      out = replaceOutsideTokens(out, /\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g, (m) =>
        getOrAssignToken(session, "THONG_TIN_CA_NHAN", m)
      );
      // CCCD 12 số / CMND 9 số đi sau từ khóa hoặc đứng độc lập 12 số bắt đầu bằng 0
      out = replaceOutsideTokens(out, /\b(?:CCCD|CMND|căn cước(?:\s+công dân)?)[:\s#]*(0\d{11}|\d{9})\b/gi, (full, num) => {
        const tk = getOrAssignToken(session, "THONG_TIN_CA_NHAN", num);
        return full.replace(num, tk);
      });
      out = replaceOutsideTokens(out, /\b0\d{11}\b/g, (m) => getOrAssignToken(session, "THONG_TIN_CA_NHAN", m));
      // Số điện thoại Việt Nam (03/05/07/08/09, +84, máy bàn 02xx)
      out = replaceOutsideTokens(out, /(?:\+84|0)(?:[35789]\d{8}|2\d{8,9})\b/g, (m) =>
        getOrAssignToken(session, "THONG_TIN_CA_NHAN", m)
      );
      out = replaceOutsideTokens(out, /\b0[35789]\d[\s.-]\d{3}[\s.-]\d{3,4}\b/g, (m) =>
        getOrAssignToken(session, "THONG_TIN_CA_NHAN", m)
      );
      // Số tài khoản ngân hàng (đi sau STK / số tài khoản / tài khoản số)
      out = replaceOutsideTokens(out, /\b(số\s+tài\s+khoản|tài\s+khoản(?:\s+số)?|STK)\s*[:#-]?\s*([0-9]{8,19})\b/gi, (full, lbl, acc) => {
        const tk = getOrAssignToken(session, "TAI_CHINH", acc);
        return `${lbl}: ${tk}`;
      });
      // Biển kiểm soát xe Việt Nam (VD: 66A-123.45, 66B1-45678)
      out = replaceOutsideTokens(out, /\b\d{2}[A-Z]{1,2}\d?-\d{3}(?:\.\d{2}|\d{1,2})\b/g, (m) =>
        getOrAssignToken(session, "PHUONG_TIEN", m)
      );
      // Mã số thuế
      out = replaceOutsideTokens(out, /\b(mã\s+số\s+thuế|MST)\s*[:#-]?\s*(\d{10}(?:-\d{3})?)\b/gi, (full, lbl, mst) => {
        const tk = getOrAssignToken(session, "THONG_TIN_CA_NHAN", mst);
        return `${lbl}: ${tk}`;
      });
    }

    // Lớp 2: Chuyên án, vụ án, mật danh, bản án / hồ sơ nội bộ nhạy cảm
    if (cfg.layer2_secret_cases) {
      out = replaceOutsideTokens(out, /\b(Chuyên\s+án|Mật\s+danh|Bí\s+số|Vụ\s+án)\s+([A-Z0-9Đ][A-Za-z0-9À-ỹ\-/.]{1,25})/g, (full, pfx, code) => {
        return `${pfx} ${getOrAssignToken(session, "CHUYEN_AN", code)}`;
      });
      out = replaceOutsideTokens(out, /\b(Bản\s+án\s+số|Kết\s+luận\s+giám\s+định\s+số|Hồ\s+sơ\s+mật\s+số)\s*[:#]?\s*([0-9]{1,6}\/[0-9A-Za-zÀ-ỹ\-/]+)/gi, (full, pfx, code) => {
        return `${pfx} ${getOrAssignToken(session, "HO_SO_MAT", code)}`;
      });
    }

    // Lớp 4: Doanh nghiệp, nhà thầu, gói thầu, ngân hàng (trừ whitelist cơ quan nhà nước/EVN)
    if (cfg.layer4_orgs_tenders) {
      out = replaceOutsideTokens(
        out,
        /\b(Công\s+ty\s+(?:TNHH|Cổ\s+phần|CP|Liên\s+doanh|Hợp\s+danh)\s+[A-ZÀ-Ỹ0-9][A-Za-zÀ-ỹ0-9\s,&\-]{2,55}?)(?=[,.;:()\n]|$|\s+(?:địa\s+chỉ|có\s+trụ\s+sở|mã\s+số|do\s+ông|do\s+bà|là\s+nhà\s+thầu))/gi,
        (m) => (SAFE_ORG_WHITELIST_RE.test(m.trim()) ? m : getOrAssignToken(session, "TO_CHUC", m.trim()))
      );
      out = replaceOutsideTokens(
        out,
        /\b(Gói\s+thầu(?:\s+số)?\s*[:#]?\s*[^\n.;:]{4,70}?)(?=[,.;:\n]|$)/gi,
        (m) => getOrAssignToken(session, "TO_CHUC", m.trim())
      );
    }

    // Lớp 5: Địa chỉ số nhà, đường/phố, thửa đất, tọa độ GPS
    if (cfg.layer5_addresses) {
      out = replaceOutsideTokens(
        out,
        /\b(Số\s+\d+[A-Za-z0-9/]*\s*,?\s*(?:đường|phố|ấp|khóm|tổ)\s+[A-ZÀ-Ỹ0-9][A-Za-zÀ-ỹ0-9\s,/\-]{3,55}?)(?=[.;:\n)]|$)/gi,
        (m) => getOrAssignToken(session, "DIA_DIEM", m.trim())
      );
      out = replaceOutsideTokens(
        out,
        /\b(thửa\s+đất\s+số\s+\d+\s*,?\s*tờ\s+bản\s+đồ\s+số\s+\d+)/gi,
        (m) => getOrAssignToken(session, "DIA_DIEM", m.trim())
      );
    }

    // Lớp 3: Họ tên cá nhân (ưu tiên danh bạ người ký đã khai báo + mẫu nhân xưng Ông/Bà/Đồng chí/Anh/Chị)
    const VN_BOUND_PRE = "(^|[^A-Za-z0-9_À-ỹĐđ])";
    const VN_BOUND_POST = "(?=$|[^A-Za-z0-9_À-ỹĐđ])";
    if (cfg.layer3_persons) {
      const dirSigners = PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : [];
      const knownNames = [];
      dirSigners.forEach((s) => {
        const nm = String(s.name || "").trim();
        if (nm && nm.split(/\s+/).length >= 2) knownNames.push(nm);
      });
      knownNames
        .sort((a, b) => b.length - a.length)
        .forEach((nm) => {
          const re = new RegExp(`${VN_BOUND_PRE}(${escapeRegExp(nm)})${VN_BOUND_POST}`, "gi");
          out = replaceOutsideTokens(out, re, (_f, pre, m) => `${pre}${getOrAssignToken(session, "DOI_TUONG", m)}`);
        });

      // Nhận diện họ tên sau danh xưng Ông / Bà / Đồng chí / Anh / Chị / Bị can / Đối tượng
      const honorificRe = new RegExp(
        `${VN_BOUND_PRE}(Ông|Bà|ông|bà|Đồng\\s+chí|đồng\\s+chí|đ\\/c|Anh|Chị|anh|chị|Đối\\s+tượng|đối\\s+tượng)\\s+([A-ZÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÈÉẺẼẸÊẾỀỂỄỆÌÍỈĨỊÒÓỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÙÚỦŨỤƯỨỪỬỮỰỲÝỶỸỴ][A-Za-zÀ-ỹĐđ]+(?:\\s+[A-ZÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÈÉẺẼẸÊẾỀỂỄỆÌÍỈĨỊÒÓỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÙÚỦŨỤƯỨỪỬỮỰỲÝỶỸỴ][A-Za-zÀ-ỹĐđ]+){1,3})${VN_BOUND_POST}`,
        "g"
      );
      out = replaceOutsideTokens(out, honorificRe, (full, pre, hon, namePart) => {
        if (!looksLikeValidPersonName(namePart)) return full;
        const tk = getOrAssignToken(session, "DOI_TUONG", namePart);
        return `${pre}${hon} ${tk}`;
      });
    }

    // Lớp 1: Tên gọi tắt đi kèm danh xưng (VD: "ông Nam", "anh Khoa" -> dùng đúng mã thẻ của "Nguyễn Văn Nam")
    if (cfg.layer1_aliases && session.shortAliasMap.size > 0) {
      session.shortAliasMap.forEach((token, aliasLow) => {
        const aliasCap = aliasLow.charAt(0).toUpperCase() + aliasLow.slice(1);
        const re = new RegExp(`${VN_BOUND_PRE}(Ông|Bà|ông|bà|Anh|Chị|anh|chị|đồng\\s+chí)\\s+(${escapeRegExp(aliasCap)})${VN_BOUND_POST}`, "g");
        out = replaceOutsideTokens(out, re, (_f, pre, hon) => `${pre}${hon} ${token}`);
      });
    }

    return { maskedText: out, session };
  }

  // Kiểm toán tiền truyền ngay trước khi gửi dữ liệu ra mạng
  function auditAndSanitizeOutbound(maskedText, sessionObj = null) {
    const session = createSession(sessionObj);
    const warnings = [];
    let safeText = String(maskedText || "");

    const leakChecks = [
      { label: "CCCD 12 số", re: /\b0\d{11}\b/g, cat: "THONG_TIN_CA_NHAN" },
      { label: "Số điện thoại", re: /(?:\+84|0)[35789]\d{8}\b/g, cat: "THONG_TIN_CA_NHAN" },
      { label: "Khóa API", re: /\b(?:AIza[0-9A-Za-z\-_]{25,}|sk-[0-9A-Za-z\-_]{20,})\b/g, cat: "DU_LIEU_MAT" }
    ];

    leakChecks.forEach((chk) => {
      const hits = safeText.match(chk.re);
      if (hits && hits.length > 0) {
        warnings.push(`Phát hiện & tự khóa thêm ${hits.length} ${chk.label} còn sót.`);
        safeText = replaceOutsideTokens(safeText, chk.re, (m) => getOrAssignToken(session, chk.cat, m));
      }
    });

    return {
      clean: warnings.length === 0,
      warnings,
      sanitizedText: safeText,
      maskedCount: session.entries.length
    };
  }

  // Giải mã thông minh theo ngữ cảnh chữ IN HOA / chữ thường tiếng Việt
  function isUppercaseContext(fullText, matchIndex, tokenLength) {
    const lineStart = fullText.lastIndexOf("\n", matchIndex) + 1;
    const lineEndIdx = fullText.indexOf("\n", matchIndex + tokenLength);
    const line = fullText.slice(lineStart, lineEndIdx < 0 ? fullText.length : lineEndIdx);
    const stripped = line.replace(/\[[A-Z_]+_\d{2,3}\]/g, "").replace(/[^A-Za-zÀ-ỹ]/g, "");
    if (stripped.length < 4) return false;
    const upperCount = (stripped.match(/[A-ZÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬĐÈÉẺẼẸÊẾỀỂỄỆÌÍỈĨỊÒÓỎÕỌÔỐỒỔỖỘƠỚỜỞỠỢÙÚỦŨỤƯỨỪỬỮỰỲÝỶỸỴ]/g) || []).length;
    return upperCount / stripped.length >= 0.8;
  }

  function unmaskTextSmart(text, session) {
    if (!text || !session || !session.tokenToOrig || session.tokenToOrig.size === 0) {
      return String(text || "");
    }
    const str = String(text);
    return str.replace(/\[([A-Z_]+_\d{2,3})\]/g, (fullToken, _inner, offset) => {
      const orig = session.tokenToOrig.get(fullToken);
      if (!orig) return fullToken;
      if (isUppercaseContext(str, offset, fullToken.length)) {
        return orig.toUpperCase();
      }
      return orig;
    });
  }

  function unmaskIssuesArray(issues, session) {
    if (!Array.isArray(issues) || !session || !session.tokenToOrig || session.tokenToOrig.size === 0) {
      return issues || [];
    }
    return issues.map((it) => ({
      ...it,
      quote: unmaskTextSmart(it.quote || "", session),
      issue: unmaskTextSmart(it.issue || "", session),
      suggestion: unmaskTextSmart(it.suggestion || "", session),
      replacement: unmaskTextSmart(it.replacement || "", session)
    }));
  }

  function buildMaskingSystemInstruction(session) {
    if (!session || !session.entries || session.entries.length === 0) return "";
    return (
      "\n[QUY TẮC THẺ BẢO MẬT BẮT BUỘC]: Văn bản có chứa các thẻ bảo mật dạng [DOI_TUONG_01], [TO_CHUC_01], [DIA_DIEM_01], [THONG_TIN_CA_NHAN_01], [TAI_CHINH_01]... " +
      "Đây là tên người, tổ chức, địa điểm và số liệu hợp lệ đã được mã hóa. TUYỆT ĐỐI giữ nguyên chính xác từng ký tự thẻ (kể cả dấu ngoặc vuông và chữ số), KHÔNG báo lỗi chính tả lên thẻ và KHÔNG tự ý dịch hay biến đổi thẻ.\n"
    );
  }

  PCDT.PrivacyShield = {
    MASK_CATEGORIES,
    DEFAULT_SHIELD_SETTINGS,
    getShieldSettings,
    saveShieldSettings,
    isShieldActiveForAiConfig,
    createSession,
    maskText,
    auditAndSanitizeOutbound,
    unmaskTextSmart,
    unmaskIssuesArray,
    buildMaskingSystemInstruction
  };
})(window.PCDT);
