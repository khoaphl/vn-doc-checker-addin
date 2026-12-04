window.PCDT = window.PCDT || {};

(function (PCDT) {
  const OVERRIDE_UNITS_CSV_KEY = "pcdt_override_units_csv_v23";
  const OVERRIDE_DOCTYPES_CSV_KEY = "pcdt_override_doctypes_csv_v23";
  const OVERRIDE_HIERARCHY_CSV_KEY = "pcdt_override_hierarchy_csv_v26";
  const OVERRIDE_SIGNERS_CSV_KEY = "pcdt_override_signers_csv_v26";

  PCDT.CATALOG_UNITS = [];
  PCDT.CATALOG_DOC_TYPES = [];
  PCDT.CATALOG_HIERARCHY = [];
  PCDT.CATALOG_SIGNERS = [];
  PCDT.CATALOG_META = { loaded: false, source: "builtin", unitCount: 0, docTypeCount: 0, hierarchyCount: 0, signerCount: 0 };

  /**
   * Trình phân tích CSV chuẩn RFC-4180 (hỗ trợ UTF-8 BOM, dấu ngoặc kép, dấu phẩy trong ô, CRLF/LF)
   */
  function parseCsvText(rawText) {
    if (!rawText) return [];
    const text = String(rawText).replace(/^\uFEFF/, "");
    const rows = [];
    let row = [];
    let cell = "";
    let inQuotes = false;

    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (text[i + 1] === '"') {
            cell += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === ",") {
          row.push(cell);
          cell = "";
        } else if (ch === "\r") {
          if (text[i + 1] === "\n") i++;
          row.push(cell);
          rows.push(row);
          row = [];
          cell = "";
        } else if (ch === "\n") {
          row.push(cell);
          rows.push(row);
          row = [];
          cell = "";
        } else {
          cell += ch;
        }
      }
    }
    if (cell.length > 0 || row.length > 0) {
      row.push(cell);
      rows.push(row);
    }

    const nonEmpty = rows.filter((r) => r.some((c) => c.trim() !== "") && !r[0].trim().startsWith("#"));
    if (nonEmpty.length < 2) return [];

    const headers = nonEmpty[0].map((h) => h.trim().toLowerCase());
    const records = [];
    for (let r = 1; r < nonEmpty.length; r++) {
      const rec = {};
      for (let c = 0; c < headers.length; c++) {
        rec[headers[c]] = (nonEmpty[r][c] || "").trim();
      }
      records.push(rec);
    }
    return records;
  }

  function normalizeUnitRow(rec) {
    const khoi = (rec.khoi || "").toLowerCase().trim();
    if (!khoi) return null;
    const sepRaw = (rec.dau_phan_cach || "line").trim();
    return {
      khoi,
      cap: (rec.cap || "company").toLowerCase().trim(),
      ma_don_vi: (rec.ma_don_vi || "").trim(),
      co_quan_cap_tren: (rec.co_quan_cap_tren || "").trim(),
      don_vi_ban_hanh: (rec.don_vi_ban_hanh || "").trim(),
      dia_danh: (rec.dia_danh || "Đồng Tháp").trim(),
      dau_phan_cach: sepRaw || "line", // "line" | "*" | "***"
      ky_hieu_cong_van: (rec.ky_hieu_cong_van || "").trim(),
      ky_hieu_co_ten_loai: (rec.ky_hieu_co_ten_loai || "").trim(),
      tham_quyen_ban_hanh: (rec.tham_quyen_ban_hanh || "").replace(/\|/g, "\n").trim(),
      chuc_vu_ky_mac_dinh: (rec.chuc_vu_ky_mac_dinh || "").replace(/\|/g, "\n").trim(),
      quyen_han_ky_hop_le: (rec.quyen_han_ky_hop_le || "")
        .split("|")
        .map((s) => s.trim())
        .filter(Boolean),
      noi_nhan_mac_dinh: (rec.noi_nhan_mac_dinh || "").replace(/\|/g, "\n").trim(),
      ghi_chu: (rec.ghi_chu || "").trim()
    };
  }

  function normalizeDocTypeRow(rec) {
    const ten = (rec.ten_loai || "").trim();
    if (!ten) return null;
    return {
      ten_loai: ten,
      ma_viet_tat: (rec.ma_viet_tat || "")
        .split("|")
        .map((s) => s.trim())
        .filter(Boolean),
      khoi_ap_dung: (rec.khoi_ap_dung || "pcdt|dang|doan|congdoan")
        .split("|")
        .map((s) => s.trim().toLowerCase())
        .filter(Boolean),
      co_ten_loai_tren_vb: rec.co_ten_loai_tren_vb === "1" || /^true$/i.test(rec.co_ten_loai_tren_vb || ""),
      tu_khoa_nhan_dien: (rec.tu_khoa_nhan_dien || "")
        .split("|")
        .map((s) => s.trim())
        .filter(Boolean),
      ghi_chu: (rec.ghi_chu || "").trim()
    };
  }

  async function fetchTextNoCache(relPath) {
    if (typeof fetch !== "function") return null;
    try {
      const resp = await fetch(`${relPath}?t=${Date.now()}`, { cache: "no-store" });
      if (!resp.ok) return null;
      return await resp.text();
    } catch (_e) {
      return null;
    }
  }

  function normalizeHierarchyRow(raw) {
    const khoi = (raw.khoi || "").trim().toLowerCase();
    const capSo = Number(raw.cap_so) || 0;
    if (!khoi || !capSo) return null;
    return {
      khoi,
      cap_so: capSo,
      ten_cap: (raw.ten_cap || `Cấp ${capSo}`).trim(),
      ten_co_quan: (raw.ten_co_quan || "").trim(),
      ghi_chu: (raw.ghi_chu || "").trim()
    };
  }

  function normalizeSignerRow(raw) {
    const title = (raw.chuc_vu_ky || "").trim().replace(/\|/g, "\n");
    if (!title) return null;
    const name = (raw.ho_ten || "").trim();
    const rawGrp = (raw.nhom || "").trim().toLowerCase();
    const group = rawGrp === "approver" ? "approver" : (rawGrp === "team" ? "team" : "dept");
    const singleLineTitle = title.replace(/\r?\n/g, " / ");
    const deptNote = (raw.ghi_chu || "").trim();
    const baseLabel = name ? `${singleLineTitle} — ${name}` : singleLineTitle;
    const label = !name && deptNote && group === "dept" ? `${singleLineTitle} (${deptNote})` : baseLabel;
    return {
      id: (raw.id || ("sig_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5))).trim(),
      group,
      khoi: (raw.khoi || "pcdt").trim().toLowerCase(),
      deptCode: (raw.ma_phong || "").trim().toLowerCase(),
      title,
      approvalTitle: (raw.chuc_danh_duyet || singleLineTitle).trim(),
      name,
      note: deptNote,
      label
    };
  }

  async function loadOrgCatalog(forceReload = false) {
    if (PCDT.CATALOG_META.loaded && !forceReload) {
      return PCDT.CATALOG_META;
    }

    let unitsCsv = null;
    let docTypesCsv = null;
    let hierarchyCsv = null;
    let signersCsv = null;
    let source = "csv";

    const overrideUnits = localStorage.getItem(OVERRIDE_UNITS_CSV_KEY);
    const overrideTypes = localStorage.getItem(OVERRIDE_DOCTYPES_CSV_KEY);
    const overrideHier = localStorage.getItem(OVERRIDE_HIERARCHY_CSV_KEY);
    const overrideSigners = localStorage.getItem(OVERRIDE_SIGNERS_CSV_KEY);

    if (overrideUnits) {
      unitsCsv = overrideUnits;
      source = "local-override";
    } else {
      unitsCsv = await fetchTextNoCache("config/danh-muc-don-vi.csv");
    }

    docTypesCsv = overrideTypes || (await fetchTextNoCache("config/danh-muc-loai-van-ban.csv"));
    hierarchyCsv = overrideHier || (await fetchTextNoCache("config/phan-cap-co-quan.csv"));
    signersCsv = overrideSigners || (await fetchTextNoCache("config/danh-ba-nguoi-ky.csv"));

    const parsedUnits = unitsCsv ? parseCsvText(unitsCsv).map(normalizeUnitRow).filter(Boolean) : [];
    const parsedTypes = docTypesCsv ? parseCsvText(docTypesCsv).map(normalizeDocTypeRow).filter(Boolean) : [];
    const parsedHier = hierarchyCsv ? parseCsvText(hierarchyCsv).map(normalizeHierarchyRow).filter(Boolean) : [];
    const parsedSigners = signersCsv ? parseCsvText(signersCsv).map(normalizeSignerRow).filter(Boolean) : [];

    if (parsedUnits.length > 0) PCDT.CATALOG_UNITS = parsedUnits;
    if (parsedTypes.length > 0) PCDT.CATALOG_DOC_TYPES = parsedTypes;
    if (parsedHier.length > 0) PCDT.CATALOG_HIERARCHY = parsedHier;
    if (parsedSigners.length > 0) PCDT.CATALOG_SIGNERS = parsedSigners;

    PCDT.CATALOG_META = {
      loaded: true,
      source: parsedUnits.length > 0 ? source : "builtin",
      unitCount: PCDT.CATALOG_UNITS.length,
      docTypeCount: PCDT.CATALOG_DOC_TYPES.length,
      hierarchyCount: PCDT.CATALOG_HIERARCHY.length,
      signerCount: PCDT.CATALOG_SIGNERS.length
    };

    if (typeof PCDT.syncProfilesFromCatalog === "function") {
      PCDT.syncProfilesFromCatalog();
    }

    return PCDT.CATALOG_META;
  }

  function saveCsvOverride(kind, csvText) {
    const rows = parseCsvText(csvText);
    if (rows.length === 0) {
      throw new Error("Tệp CSV trống hoặc sai định dạng cột.");
    }
    if (kind === "units") {
      if (!("khoi" in rows[0]) || !("don_vi_ban_hanh" in rows[0])) {
        throw new Error("Tệp CSV đơn vị cần có tối thiểu cột 'khoi' và 'don_vi_ban_hanh'.");
      }
      localStorage.setItem(OVERRIDE_UNITS_CSV_KEY, csvText);
    } else if (kind === "doctypes") {
      if (!("ten_loai" in rows[0])) {
        throw new Error("Tệp CSV loại văn bản cần có cột 'ten_loai'.");
      }
      localStorage.setItem(OVERRIDE_DOCTYPES_CSV_KEY, csvText);
    }
  }

  function clearCsvOverrides() {
    localStorage.removeItem(OVERRIDE_UNITS_CSV_KEY);
    localStorage.removeItem(OVERRIDE_DOCTYPES_CSV_KEY);
    localStorage.removeItem(OVERRIDE_HIERARCHY_CSV_KEY);
    localStorage.removeItem(OVERRIDE_SIGNERS_CSV_KEY);
  }

  function normCmp(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/[\s\u00A0]+/g, " ")
      .trim()
      .toUpperCase();
  }

  /**
   * Tự động nhận diện Hệ thống / Khối văn bản (pcdt | doan | dang | congdoan)
   * dựa trên phần đầu văn bản (tiêu đề góc phải, cơ quan ban hành, số ký hiệu)
   */
  function detectProfileFromDocument(fullText) {
    const allLines = String(fullText || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    const topLines = allLines.slice(0, 18);
    const topFlat = normCmp(topLines.join(" "));
    const soLine = topLines.find((l) => /^Số\b/i.test(l)) || "";

    // 1. Khối Đoàn TNCS Hồ Chí Minh (ưu tiên cao nhất khi thấy tiêu đề Đoàn hoặc BCH Đoàn)
    if (
      /ĐOÀN\s+TNCS\s+HỒ\s+CHÍ\s+MINH|ĐOÀN\s+THANH\s+NIÊN\s+CỘNG\s+SẢN\s+HỒ\s+CHÍ\s+MINH/i.test(topFlat) ||
      /\bBCH\s+ĐOÀN\b|\bĐOÀN\s+CƠ\s+SỞ\b|\bCHI\s+ĐOÀN\b|\bĐOÀN\s+PHƯỜNG\b|\bĐOÀN\s+XÃ\b/i.test(topFlat) ||
      /\/ĐTN\b|\/ĐCS\b/i.test(soLine)
    ) {
      return { profileId: "doan", reason: "Phát hiện tiêu đề/cơ quan hệ thống Đoàn TNCS Hồ Chí Minh" };
    }

    // 2. Khối Đảng Cộng sản Việt Nam
    if (
      /ĐẢNG\s+CỘNG\s+SẢN\s+VIỆT\s+NAM/i.test(topFlat) ||
      /\bĐẢNG\s+ỦY\b|\bBAN\s+CHẤP\s+HÀNH\s+ĐẢNG\s+BỘ\b|\bCHI\s+ỦY\b|\bCHI\s+BỘ\b/i.test(topFlat) ||
      /\/ĐU\b|\/CB\b/i.test(soLine)
    ) {
      return { profileId: "dang", reason: "Phát hiện tiêu đề/cơ quan hệ thống Đảng Cộng sản Việt Nam" };
    }

    // 3. Khối Công đoàn
    if (
      /\bCÔNG\s+ĐOÀN\b|\bLIÊN\s+ĐOÀN\s+LAO\s+ĐỘNG\b|\bCĐBP\b/i.test(topFlat) ||
      /CĐPCĐT|CĐBP/i.test(soLine)
    ) {
      return { profileId: "congdoan", reason: "Phát hiện cơ quan/ký hiệu hệ thống Công đoàn" };
    }

    // 4. Mặc định: Chuyên môn PC Đồng Tháp (NĐ 30 & EVN)
    return { profileId: "pcdt", reason: "Văn bản hành chính chuyên môn PC Đồng Tháp (NĐ 30)" };
  }

  /**
   * Đối khớp dòng cơ quan ban hành trong tài liệu với 1 hàng trong danh-muc-don-vi.csv
   * Hỗ trợ tên chính xác và tên mẫu có đuôi "..." (VD: "CHI BỘ ...", "BCH CHI ĐOÀN ...")
   */
  function matchCatalogUnitFromHeader(profileId, headerLines, headerFlat, soSuffix = "") {
    const units = (PCDT.CATALOG_UNITS || []).filter((u) => u.khoi === profileId);
    if (units.length === 0) return null;

    const flatNorm = normCmp(headerFlat);
    const normLines = headerLines.map(normCmp);
    const suffixUp = normCmp(soSuffix);

    // 1. Sắp xếp ưu tiên đơn vị có tên cụ thể (không có "...") và dài hơn trước (tránh "VĂN PHÒNG" khớp nhầm)
    const exactCandidates = units
      .filter((u) => u.don_vi_ban_hanh && !u.don_vi_ban_hanh.includes("..."))
      .sort((a, b) => b.don_vi_ban_hanh.length - a.don_vi_ban_hanh.length);

    const matchedExact = [];
    for (const u of exactCandidates) {
      const agencyUp = normCmp(u.don_vi_ban_hanh);
      const isShortGeneric = agencyUp === "VĂN PHÒNG";
      const matched = isShortGeneric
        ? normLines.some((l) => l === "VĂN PHÒNG")
        : flatNorm.includes(agencyUp);
      if (matched) matchedExact.push(u);
    }

    if (matchedExact.length > 0) {
      // Ưu tiên tên Phòng/Đơn vị trực thuộc/Chi bộ cụ thể khi có mặt ở phần đầu văn bản
      // (tránh nhầm dòng cơ quan cấp trên "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP" thành văn bản cấp Công ty)
      const nonCompanyMatches = matchedExact.filter((u) => u.cap !== "company");
      const pool = nonCompanyMatches.length > 0 ? nonCompanyMatches : matchedExact;

      if (suffixUp) {
        const bySuffix = pool.find((u) => {
          const cvUp = normCmp(u.ky_hieu_cong_van);
          const tlUp = normCmp(u.ky_hieu_co_ten_loai);
          return (cvUp && suffixUp === cvUp) || (tlUp && (suffixUp === tlUp || suffixUp.endsWith("-" + tlUp) || suffixUp.endsWith("/" + tlUp)));
        });
        if (bySuffix) return bySuffix;
      }
      return pool[0];
    }

    // 2. Khớp các dòng mẫu có tiền tố "..." (VD: "CHI BỘ ..." khớp "CHI BỘ PHÒNG ĐẦU TƯ")
    const wildcardCandidates = units
      .filter((u) => u.don_vi_ban_hanh && u.don_vi_ban_hanh.includes("..."))
      .sort((a, b) => b.don_vi_ban_hanh.length - a.don_vi_ban_hanh.length);

    for (const u of wildcardCandidates) {
      const prefix = normCmp(u.don_vi_ban_hanh.replace(/\.{2,}/g, ""));
      if (prefix && flatNorm.includes(prefix)) {
        return u;
      }
    }

    return null;
  }

  /**
   * Tự động nhận diện Loại văn bản từ danh-muc-loai-van-ban.csv
   */
  function detectDocTypeFromCatalog(fullText) {
    const headerLines = String(fullText || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean)
      .slice(0, 22);

    const docTypes = PCDT.CATALOG_DOC_TYPES || [];
    for (const dt of docTypes) {
      if (!dt.co_ten_loai_tren_vb || !dt.tu_khoa_nhan_dien.length) continue;
      for (const kw of dt.tu_khoa_nhan_dien) {
        const escaped = kw.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const re = new RegExp(`^${escaped}\\s*:?$`, "i");
        if (headerLines.some((l) => re.test(l))) {
          return dt.ten_loai;
        }
      }
    }
    if (headerLines.some((l) => /^V\/v\b/i.test(l))) {
      return "Công văn";
    }
    return null;
  }

  function getDocTypeSpec(docTypeName) {
    const target = normCmp(docTypeName);
    return (PCDT.CATALOG_DOC_TYPES || []).find((d) => normCmp(d.ten_loai) === target) || null;
  }

  function csvEscapeCell(val) {
    const s = String(val === undefined || val === null ? "" : val).replace(/\r?\n/g, "|");
    if (s.includes(",") || s.includes('"')) {
      return '"' + s.replace(/"/g, '""') + '"';
    }
    return s;
  }

  function serializeUnitsToCsv(unitsList) {
    const cols = [
      "khoi",
      "cap",
      "ma_don_vi",
      "co_quan_cap_tren",
      "don_vi_ban_hanh",
      "dia_danh",
      "dau_phan_cach",
      "ky_hieu_cong_van",
      "ky_hieu_co_ten_loai",
      "tham_quyen_ban_hanh",
      "chuc_vu_ky_mac_dinh",
      "quyen_han_ky_hop_le",
      "noi_nhan_mac_dinh",
      "ghi_chu"
    ];
    const lines = [cols.join(",")];
    (unitsList || []).forEach((u) => {
      const row = [
        u.khoi || "pcdt",
        u.cap || "company",
        u.ma_don_vi || "",
        u.co_quan_cap_tren || "",
        u.don_vi_ban_hanh || "",
        u.dia_danh || "Đồng Tháp",
        u.dau_phan_cach || "line",
        u.ky_hieu_cong_van || "",
        u.ky_hieu_co_ten_loai || "",
        u.tham_quyen_ban_hanh || "",
        u.chuc_vu_ky_mac_dinh || "",
        Array.isArray(u.quyen_han_ky_hop_le) ? u.quyen_han_ky_hop_le.join("|") : u.quyen_han_ky_hop_le || "",
        u.noi_nhan_mac_dinh || "",
        u.ghi_chu || ""
      ];
      lines.push(row.map(csvEscapeCell).join(","));
    });
    return lines.join("\r\n") + "\r\n";
  }

  function serializeDocTypesToCsv(docTypesList) {
    const cols = ["ten_loai", "ma_viet_tat", "khoi_ap_dung", "co_ten_loai_tren_vb", "tu_khoa_nhan_dien", "ghi_chu"];
    const lines = [cols.join(",")];
    (docTypesList || []).forEach((d) => {
      const row = [
        d.ten_loai || "",
        Array.isArray(d.ma_viet_tat) ? d.ma_viet_tat.join("|") : d.ma_viet_tat || "",
        Array.isArray(d.khoi_ap_dung) ? d.khoi_ap_dung.join("|") : d.khoi_ap_dung || "pcdt|dang|doan|congdoan",
        d.co_ten_loai_tren_vb ? "1" : "0",
        Array.isArray(d.tu_khoa_nhan_dien) ? d.tu_khoa_nhan_dien.join("|") : d.tu_khoa_nhan_dien || "",
        d.ghi_chu || ""
      ];
      lines.push(row.map(csvEscapeCell).join(","));
    });
    return lines.join("\r\n") + "\r\n";
  }

  function serializeHierarchyToCsv(hierList) {
    const cols = ["khoi", "cap_so", "ten_cap", "ten_co_quan", "ghi_chu"];
    const lines = [cols.join(",")];
    (hierList || []).forEach((h) => {
      const row = [
        h.khoi || "pcdt",
        String(h.cap_so || 1),
        h.ten_cap || `Cấp ${h.cap_so || 1}`,
        h.ten_co_quan || "",
        h.ghi_chu || ""
      ];
      lines.push(row.map(csvEscapeCell).join(","));
    });
    return lines.join("\r\n") + "\r\n";
  }

  function serializeSignersToCsv(signersList) {
    const cols = ["id", "nhom", "khoi", "ma_phong", "chuc_vu_ky", "chuc_danh_duyet", "ho_ten", "ghi_chu"];
    const lines = [cols.join(",")];
    (signersList || []).forEach((s) => {
      const row = [
        s.id || "",
        s.group || "dept",
        s.khoi || "pcdt",
        s.deptCode || "",
        s.title || "",
        s.approvalTitle || "",
        s.name || "",
        s.note || ""
      ];
      lines.push(row.map(csvEscapeCell).join(","));
    });
    return lines.join("\r\n") + "\r\n";
  }

  function resolveCompanyLevelIndex(levels) {
    if (!Array.isArray(levels) || levels.length === 0) return -1;
    // Nhận diện đúng cấp Công ty / Đảng ủy Công ty / CĐCS / Đoàn Công ty (dù người dùng để 3 cấp, 4 cấp hay 5 cấp)
    const idxBySemantic = levels.findIndex((l) => {
      const capTxt = normCmp(l.ten_cap || "");
      const agTxt = normCmp(l.ten_co_quan || "");
      const isLeafDesc = /(phòng|ban|đơn vị trực thuộc|chi bộ|chi đoàn|bộ phận|đội|tổ)/i.test(capTxt) || /^(các\s+|phòng\/ban)/i.test(agTxt);
      if (isLeafDesc) return false;
      const isHigher = /(tập đoàn|tổng công ty|tỉnh ủy|tỉnh đoàn|cấp trên trực tiếp)/i.test(capTxt) || /^(tập đoàn|tổng công ty|tỉnh ủy|tỉnh đoàn|công đoàn tổng|công đoàn điện lực việt nam)/i.test(agTxt);
      if (isHigher) return false;
      return /(công ty|đảng ủy công ty|cđcs|đoàn cơ sở|đoàn công ty)/i.test(capTxt) || /(công ty điện lực|đảng ủy công ty|cđcs công ty|đoàn công ty)/i.test(agTxt);
    });
    if (idxBySemantic >= 0) return idxBySemantic;
    return levels.length >= 2 ? levels.length - 2 : 0;
  }

  function getParentAgencyFromHierarchy(khoi, cap) {
    const levels = getHierarchyLevelsForBloc(khoi);
    if (levels.length === 0) return "";
    const compIdx = resolveCompanyLevelIndex(levels);
    if (cap === "company") {
      return compIdx > 0 ? levels[compIdx - 1].ten_co_quan : "";
    }
    return compIdx >= 0 ? levels[compIdx].ten_co_quan : "";
  }

  function getAgencyNameByLevelFromHierarchy(khoi, capSo) {
    const levels = getHierarchyLevelsForBloc(khoi);
    if (levels.length === 0) return "";
    const exact = levels.find((h) => h.cap_so === Number(capSo));
    if (exact && !/^(phòng\/ban|các\s+)/i.test(exact.ten_co_quan || "")) return exact.ten_co_quan;
    if (Number(capSo) === 3) {
      const compIdx = resolveCompanyLevelIndex(levels);
      return compIdx >= 0 ? levels[compIdx].ten_co_quan : "";
    }
    return exact ? exact.ten_co_quan : "";
  }

  /**
   * Ghi danh mục CSV xuống ổ đĩa qua offline-server (localhost:8443) và đồng bộ localStorage dự phòng
   * kind: "units" | "doctypes" | "hierarchy" | "signers"
   */
  async function persistCatalogCsv(kind, listData) {
    let csvText = "";
    let overrideKey = OVERRIDE_UNITS_CSV_KEY;
    if (kind === "units") {
      csvText = serializeUnitsToCsv(listData);
      overrideKey = OVERRIDE_UNITS_CSV_KEY;
      PCDT.CATALOG_UNITS = parseCsvText(csvText).map(normalizeUnitRow).filter(Boolean);
    } else if (kind === "doctypes") {
      csvText = serializeDocTypesToCsv(listData);
      overrideKey = OVERRIDE_DOCTYPES_CSV_KEY;
      PCDT.CATALOG_DOC_TYPES = parseCsvText(csvText).map(normalizeDocTypeRow).filter(Boolean);
    } else if (kind === "hierarchy") {
      csvText = serializeHierarchyToCsv(listData);
      overrideKey = OVERRIDE_HIERARCHY_CSV_KEY;
      PCDT.CATALOG_HIERARCHY = parseCsvText(csvText).map(normalizeHierarchyRow).filter(Boolean);
    } else if (kind === "signers") {
      csvText = serializeSignersToCsv(listData);
      overrideKey = OVERRIDE_SIGNERS_CSV_KEY;
      PCDT.CATALOG_SIGNERS = parseCsvText(csvText).map(normalizeSignerRow).filter(Boolean);
    }

    let savedToDisk = false;
    if (typeof fetch === "function") {
      try {
        const resp = await fetch("/api/config/save-csv", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind, content: csvText })
        });
        if (resp.ok) {
          savedToDisk = true;
          localStorage.removeItem(overrideKey);
        }
      } catch (_e) {}
    }

    if (!savedToDisk) {
      localStorage.setItem(overrideKey, csvText);
    }

    if (typeof PCDT.syncProfilesFromCatalog === "function") {
      PCDT.syncProfilesFromCatalog();
    }
    return { savedToDisk, csvText };
  }

  function getHierarchyLevelsForBloc(khoi) {
    return (PCDT.CATALOG_HIERARCHY || [])
      .filter((h) => h.khoi === khoi)
      .slice()
      .sort((a, b) => Number(a.cap_so) - Number(b.cap_so));
  }

  /**
   * Lưu sơ đồ phân cấp động (N cấp tùy người dùng cập nhật) và tự động đồng bộ ngược
   * tên Cơ quan cấp trên (Cấp N-1) sang toàn bộ đơn vị con trong config/danh-muc-don-vi.csv
   */
  async function applyHierarchyToUnitsAndPersist(hierarchyList) {
    const rHier = await persistCatalogCsv("hierarchy", hierarchyList);
    const updatedUnits = (PCDT.CATALOG_UNITS || []).map((u) => {
      const levels = getHierarchyLevelsForBloc(u.khoi);
      if (levels.length === 0) return u;

      const byNum = new Map(levels.map((l) => [Number(l.cap_so), l.ten_co_quan]));
      const levelTag = String(u.ghi_chu || "").match(/level:(\d+)/i);
      if (levelTag) {
        const myLevel = Number(levelTag[1]);
        const parentName = byNum.get(myLevel - 1) || "";
        return parentName ? { ...u, co_quan_cap_tren: parentName } : u;
      }

      const compIdx = resolveCompanyLevelIndex(levels);
      const companyAgency = compIdx >= 0 ? levels[compIdx].ten_co_quan : "";
      const parentOfCompany = compIdx > 0 ? levels[compIdx - 1].ten_co_quan : "";
      if (u.cap === "company") {
        return {
          ...u,
          co_quan_cap_tren: parentOfCompany || u.co_quan_cap_tren,
          don_vi_ban_hanh: companyAgency || u.don_vi_ban_hanh
        };
      }
      // Đơn vị trực thuộc (dept, unit, branch, team): kế thừa Cấp Công ty (hoặc cấp kế cuối)
      const fallbackParent = companyAgency || (levels.length >= 2 ? levels[levels.length - 2].ten_co_quan : levels[0].ten_co_quan);
      return {
        ...u,
        co_quan_cap_tren: fallbackParent || u.co_quan_cap_tren
      };
    });
    const rUnits = await persistCatalogCsv("units", updatedUnits);
    return {
      savedToDisk: rHier.savedToDisk && rUnits.savedToDisk,
      updatedUnitCount: updatedUnits.length
    };
  }

  PCDT.getHierarchyLevelsForBloc = getHierarchyLevelsForBloc;

  PCDT.parseCsvText = parseCsvText;
  PCDT.serializeUnitsToCsv = serializeUnitsToCsv;
  PCDT.serializeDocTypesToCsv = serializeDocTypesToCsv;
  PCDT.serializeHierarchyToCsv = serializeHierarchyToCsv;
  PCDT.serializeSignersToCsv = serializeSignersToCsv;
  PCDT.getParentAgencyFromHierarchy = getParentAgencyFromHierarchy;
  PCDT.getAgencyNameByLevelFromHierarchy = getAgencyNameByLevelFromHierarchy;
  PCDT.applyHierarchyToUnitsAndPersist = applyHierarchyToUnitsAndPersist;
  PCDT.persistCatalogCsv = persistCatalogCsv;
  PCDT.loadOrgCatalog = loadOrgCatalog;
  PCDT.saveCsvOverride = saveCsvOverride;
  PCDT.clearCsvOverrides = clearCsvOverrides;
  PCDT.detectProfileFromDocument = detectProfileFromDocument;
  PCDT.matchCatalogUnitFromHeader = matchCatalogUnitFromHeader;
  PCDT.detectDocTypeFromCatalog = detectDocTypeFromCatalog;
  PCDT.getDocTypeSpec = getDocTypeSpec;
})(window.PCDT);
