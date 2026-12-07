window.PCDT = window.PCDT || {};

(function (PCDT) {
  const DEFAULT_USABLE_TWIPS = 9354; // Khổ A4 (210mm) - lề trái 30mm - lề phải 15mm = 165mm ≈ 9354 twips

  function xmlEscape(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  function wrapFlatOpcOoxml(bodyInnerXml) {
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
      "<pkg:xmlData>" +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      "</Relationships>" +
      "</pkg:xmlData>" +
      "</pkg:part>" +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
      "<pkg:xmlData>" +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      "<w:body>" +
      bodyInnerXml +
      "</w:body>" +
      "</w:document>" +
      "</pkg:xmlData>" +
      "</pkg:part>" +
      "</pkg:package>"
    );
  }

  function buildParagraphXml(text, opts = {}) {
    const jc = opts.align || "left"; // left | center | right | both
    const before = opts.spaceBeforePt !== undefined ? Math.round(opts.spaceBeforePt * 20) : 0;
    const after = opts.spaceAfterPt !== undefined ? Math.round(opts.spaceAfterPt * 20) : 0;
    const lineMult = opts.lineMultiple ? Math.round(opts.lineMultiple * 240) : 240; // 240 = 1.0 line, 276 = 1.15
    const firstLine = opts.firstLineCm ? Math.round(opts.firstLineCm * 566.929) : 0;
    const leftInd = opts.leftIndTwips ? Math.round(opts.leftIndTwips) : 0;
    const rightInd = opts.rightIndTwips ? Math.round(opts.rightIndTwips) : 0;
    const sizeHalfPt = Math.round((opts.size || 13) * 2);
    const colorHex = (opts.color || "000000").replace(/^#/, "");
    const boldTag = opts.bold ? "<w:b/><w:bCs/>" : "";
    const italicTag = opts.italic ? "<w:i/><w:iCs/>" : "";
    const underlineTag = opts.underline ? '<w:u w:val="single"/>' : "";
    const keepNextTag = opts.keepNext ? "<w:keepNext/>" : "";

    let indXml = "";
    if (firstLine > 0 || leftInd > 0 || rightInd > 0) {
      const attrs = [];
      if (leftInd > 0) attrs.push(`w:left="${leftInd}"`);
      if (rightInd > 0) attrs.push(`w:right="${rightInd}"`);
      if (firstLine > 0) attrs.push(`w:firstLine="${firstLine}"`);
      indXml = `<w:ind ${attrs.join(" ")}/>`;
    }

    const buildRPr = (hex) =>
      `<w:rPr>` +
      `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>` +
      boldTag +
      italicTag +
      underlineTag +
      `<w:color w:val="${hex}"/>` +
      `<w:sz w:val="${sizeHalfPt}"/><w:szCs w:val="${sizeHalfPt}"/>` +
      `</w:rPr>`;

    const rPr = buildRPr(colorHex);

    let runXml = "";
    if (text === "") {
      runXml = `<w:r>${rPr}<w:t></w:t></w:r>`;
    } else if (opts.highlightPlaceholders !== false && /\[[^\[\]]+\]/.test(text)) {
      const placeholderRPr = buildRPr("DC2626");
      const parts = String(text).split(/(\[[^\[\]]+\])/g).filter(Boolean);
      runXml = parts
        .map((part) => {
          const isPlaceholder = part.startsWith("[") && part.endsWith("]");
          return `<w:r>${isPlaceholder ? placeholderRPr : rPr}<w:t xml:space="preserve">${xmlEscape(part)}</w:t></w:r>`;
        })
        .join("");
    } else {
      runXml = `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
    }

    return (
      `<w:p>` +
      `<w:pPr>` +
      keepNextTag +
      `<w:spacing w:before="${before}" w:after="${after}" w:line="${lineMult}" w:lineRule="auto"/>` +
      indXml +
      `<w:jc w:val="${jc}"/>` +
      rPr +
      `</w:pPr>` +
      runXml +
      `</w:p>`
    );
  }

  /**
   * Tạo đường kẻ ngang nét liền chuẩn NĐ 30 căn giữa tuyệt đối bên trong 1 ô hoặc trang
   */
  function buildCenteredRuleXml(containerTwips, ruleRatio = 0.46, spaceBeforePt = 2, spaceAfterPt = 4) {
    const clampedRatio = Math.max(0.2, Math.min(0.92, ruleRatio));
    const sideIndent = Math.max(0, Math.round((containerTwips * (1 - clampedRatio)) / 2));
    const before = Math.round(spaceBeforePt * 20);
    const after = Math.round(spaceAfterPt * 20);
    return (
      `<w:p>` +
      `<w:pPr>` +
      `<w:pBdr><w:top w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>` +
      `<w:spacing w:before="${before}" w:after="${after}" w:line="20" w:lineRule="exact"/>` +
      `<w:ind w:left="${sideIndent}" w:right="${sideIndent}"/>` +
      `<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>` +
      `</w:pPr>` +
      `<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:t></w:t></w:r>` +
      `</w:p>`
    );
  }

  function buildFixedTableXml(colWidthsTwips, rowsXml, opts = {}) {
    const totalW = colWidthsTwips.reduce((a, b) => a + b, 0);
    const borderType = opts.bordered ? "single" : "none";
    const borderSz = opts.bordered ? (opts.borderSz || 12) : 0;
    const borderColor = opts.bordered ? (opts.borderColor || "DC2626").replace(/^#/, "") : "auto";
    const padLR = opts.cellPadLRTwips !== undefined ? opts.cellPadLRTwips : 40;
    const padTB = opts.cellPadTBTwips !== undefined ? opts.cellPadTBTwips : 20;
    const jc = opts.align || "center";

    const gridCols = colWidthsTwips.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    const bordersXml =
      `<w:tblBorders>` +
      `<w:top w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `<w:left w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `<w:bottom w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `<w:right w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `<w:insideH w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `<w:insideV w:val="${borderType}" w:sz="${borderSz}" w:space="0" w:color="${borderColor}"/>` +
      `</w:tblBorders>`;

    return (
      `<w:tbl>` +
      `<w:tblPr>` +
      `<w:tblW w:w="${totalW}" w:type="dxa"/>` +
      `<w:jc w:val="${jc}"/>` +
      bordersXml +
      `<w:tblLayout w:type="fixed"/>` +
      `<w:tblCellMar>` +
      `<w:top w:w="${padTB}" w:type="dxa"/>` +
      `<w:left w:w="${padLR}" w:type="dxa"/>` +
      `<w:bottom w:w="${padTB}" w:type="dxa"/>` +
      `<w:right w:w="${padLR}" w:type="dxa"/>` +
      `</w:tblCellMar>` +
      `</w:tblPr>` +
      `<w:tblGrid>${gridCols}</w:tblGrid>` +
      rowsXml +
      `</w:tbl>`
    );
  }

  function buildCellXml(widthTwips, innerXml, vAlign = "top") {
    return (
      `<w:tc>` +
      `<w:tcPr>` +
      `<w:tcW w:w="${widthTwips}" w:type="dxa"/>` +
      `<w:vAlign w:val="${vAlign}"/>` +
      `</w:tcPr>` +
      innerXml +
      `</w:tc>`
    );
  }

  /**
   * Ngắt dòng thông minh theo cụm danh từ hành chính Việt Nam (chuẩn PCĐT / EVN):
   * VD: "ĐƠN VỊ MẪU"     -> ["CÔNG TY", "ĐƠN VỊ MẪU"]
   *     "CƠ QUAN CẤP TRÊN" -> ["TỔNG CÔNG TY", "ĐIỆN LỰC MIỀN NAM"]
   *     "CƠ QUAN CHỦ QUẢN"     -> ["TẬP ĐOÀN", "ĐIỆN LỰC VIỆT NAM"]
   */
  function splitBalancedAgencyLines(rawText, maxSingleLineChars = 27) {
    const clean = String(rawText || "").trim();
    if (!clean) return [];
    if (clean.includes("\n")) {
      return clean
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
    }
    const upper = clean.toUpperCase();

    // Ưu tiên tách theo cụm danh từ tổ chức chuẩn (trước cả ngưỡng ký tự để không bao giờ ngắt giữa "ĐIỆN / LỰC")
    const mandatorySplits = [
      /^(TẬP ĐOÀN)\s+(ĐIỆN LỰC .+)$/,
      /^(TỔNG CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(CÔNG ĐOÀN TẬP ĐOÀN)\s+(ĐIỆN LỰC .+)$/,
      /^(CÔNG ĐOÀN TỔNG CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(CÔNG ĐOÀN CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(CÔNG ĐOÀN)\s+(ĐIỆN LỰC .+)$/,
      /^(ĐẢNG ỦY TỔNG CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(ĐẢNG ỦY CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(ĐOÀN TỔNG CÔNG TY)\s+(ĐIỆN LỰC .+)$/,
      /^(BCH ĐOÀN CƠ SỞ)\s+(CÔNG TY .+)$/
    ];
    for (const re of mandatorySplits) {
      const m = upper.match(re);
      if (m) return [m[1].trim(), m[2].trim()];
    }

    if (upper.length <= maxSingleLineChars) return [upper];

    const preferredSplits = [
      /^(ĐOÀN TNCS HỒ CHÍ MINH)\s+(.+)$/,
      /^(BAN CHẤP HÀNH [^ ]+ [^ ]+)\s+(.+)$/,
      /^(PHÒNG [^,]+,)\s+(.+)$/,
      /^(PHÒNG KHOA HỌC CÔNG NGHỆ)\s+(VÀ .+)$/,
      /^(XÍ NGHIỆP [^ ]+ [^ ]+)\s+(.+)$/
    ];
    for (const re of preferredSplits) {
      const m = upper.match(re);
      if (m) return [m[1].trim(), m[2].trim()];
    }

    // Fallback: tách tại khoảng trắng gần chính giữa nhất, tránh cắt giữa các cụm 2 tiếng ghép
    const words = upper.split(/\s+/);
    if (words.length <= 2) return [upper];
    const unbreakablePairs = new Set(["ĐIỆN LỰC", "CÔNG TY", "ĐỒNG THÁP", "MIỀN NAM", "VIỆT NAM", "ĐẢNG ỦY", "CÔNG ĐOÀN", "CHI BỘ", "CHI ĐOÀN"]);
    let bestIdx = Math.floor(words.length / 2);
    let bestScore = Infinity;
    for (let i = 1; i < words.length; i++) {
      const l1 = words.slice(0, i).join(" ").length;
      const l2 = words.slice(i).join(" ").length;
      const pair = `${words[i - 1]} ${words[i]}`;
      const penalty = unbreakablePairs.has(pair) ? 100 : 0;
      const score = Math.abs(l1 - l2) + penalty;
      if (score < bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return [words.slice(0, bestIdx).join(" "), words.slice(bestIdx).join(" ")];
  }

  /**
   * Tên cơ quan ban hành (dòng đậm bên dưới): LUÔN viết liền 1 dòng (trừ khi chủ động có \n).
   * Chỉ cơ quan cấp trên (parentAgency) mới tách dòng theo cụm qua splitBalancedAgencyLines.
   */
  function formatAgencyNameLines(rawText) {
    const clean = String(rawText || "").trim();
    if (!clean) return [];
    if (clean.includes("\n")) {
      return clean
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
    }
    return [clean];
  }

  function getTodayFormattedParts() {
    const now = new Date();
    const day = String(now.getDate()).padStart(2, "0");
    const monthNum = now.getMonth() + 1;
    const month = monthNum <= 2 ? String(monthNum).padStart(2, "0") : String(monthNum);
    const year = String(now.getFullYear());
    return { day, month, year };
  }

  function getDocCodeByType(profileId, info, docType) {
    const suffix = (info.codeSuffix || "PCĐT-VP").trim();
    const decSuffix = (info.decisionSuffix || "QĐ-PCĐT").trim();
    const FALLBACK_DOC_ABBR = {
      "Kế hoạch": "KH", "Thông báo": "TB", "Quyết định": "QĐ", "Tờ trình": "TTr",
      "Báo cáo": "BC", "Biên bản": "BB", "Giấy mời": "GM", "Chương trình": "CTr",
      "Hướng dẫn": "HD", "Nghị quyết": "NQ", "Quy chế": "QC", "Quy định": "QyĐ"
    };
    const typeSpec = PCDT.getDocTypeSpec ? PCDT.getDocTypeSpec(docType) : null;
    const typeAbbr = (typeSpec && typeSpec.ma_viet_tat && typeSpec.ma_viet_tat[0]) || FALLBACK_DOC_ABBR[docType] || "";

    if (profileId === "dang") {
      const org = (info.typeOrgCode || (suffix.includes("/") ? suffix.split("/").pop() : "ĐU")).trim();
      const code = typeAbbr || (docType === "Công văn" ? "CV" : "VB");
      return `Số ...-${code}/${org}`;
    }

    if (profileId === "doan") {
      const org = (info.typeOrgCode || (suffix.includes("/") ? suffix.split("/").pop() : "ĐTN")).trim();
      const code = typeAbbr || (docType === "Công văn" ? "CV" : "VB");
      return `Số: ...-${code}/${org}`;
    }

    // PCĐT & Công đoàn (chuẩn NĐ 30)
    // Văn bản nội bộ cấp Phòng/Ban/Tổ (PCĐT): mọi loại văn bản (kể cả Tờ trình, Báo cáo, Kế hoạch...) đều dùng ký hiệu Số: .../<Mã phòng/tổ> (VD: .../ĐT, .../TH)
    if (profileId === "pcdt" && (info.issueLevel === "dept" || info.issueLevel === "team" || info.scope === "internal")) {
      const internalCode = (info.deptCode || (suffix.includes("-") ? suffix.split("-").pop() : suffix) || "VP").trim();
      return `Số: .../${internalCode}`;
    }
    if (docType === "Công văn") {
      return `Số: .../${suffix}`;
    }
    const baseOrg = (info.typeOrgCode || (decSuffix.includes("-") ? decSuffix.split("-").slice(1).join("-") : suffix)).trim();
    if (typeAbbr) {
      return `Số: .../${typeAbbr}-${baseOrg}`;
    }
    return `Số: .../${suffix}`;
  }

  async function measureUsableWidthTwips(context) {
    try {
      const sec = context.document.sections.getFirst();
      sec.pageSetup.load("pageWidth, leftMargin, rightMargin");
      await context.sync();
      const usablePt = (sec.pageSetup.pageWidth || 595.3) - (sec.pageSetup.leftMargin || 85.04) - (sec.pageSetup.rightMargin || 42.52);
      const twips = Math.round(usablePt * 20);
      if (twips >= 7200 && twips <= 12000) return twips;
    } catch (_e) {}
    return DEFAULT_USABLE_TWIPS;
  }

  function getEffectiveTemplateOptions() {
    if (PCDT.getTemplateOptions) return PCDT.getTemplateOptions();
    return { dateMode: "today", headerFontSize: 12, headerLeftRatio: 41.5, signatureBlankLines: 4 };
  }

  function formatHeaderDateLine(location, dateMode) {
    const loc = location || "Địa danh";
    const { day, month, year } = getTodayFormattedParts();
    if (dateMode === "blank") {
      return `${loc}, ngày     tháng     năm ${year}`;
    }
    return `${loc}, ngày ${day} tháng ${month} năm ${year}`;
  }

  // =========================================================================
  // 1. BUILDER OOXML: KHỐI QUỐC HIỆU & CƠ QUAN (ĐỌC FULL CẤU HÌNH QUY CHUẨN v2.4)
  // =========================================================================
  function buildHeaderTableXml(profileId, docType = "Công văn", usableTwips = DEFAULT_USABLE_TWIPS, infoOverride = null) {
    const id = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const def = PCDT.getProfileDefinition(id);
    const info = infoOverride ? { ...PCDT.getProfileUserInfo(id), ...infoOverride } : PCDT.getProfileUserInfo(id);
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
    const tOpts = getEffectiveTemplateOptions();
    const soText = getDocCodeByType(id, info, docType);
    const dateLine = formatHeaderDateLine(info.location, tOpts.dateMode);
    const isDangOrDoan = (std && (std.baseType === "dang" || std.baseType === "doan")) || id === "dang" || id === "doan";

    const ratioPct = Math.max(36, Math.min(48, Number((std && std.headerLeftRatio) || tOpts.headerLeftRatio) || 41.5));
    const leftW = Math.round(usableTwips * (ratioPct / 100));
    const rightW = usableTwips - leftW;

    const parentSize = Number(std?.parentSize || tOpts.headerFontSize || 12);
    const parentBold = Boolean(std?.parentBold);
    const parentItalic = Boolean(std?.parentItalic);
    const parentUpper = std ? std.parentUpper !== false : true;

    const agencySize = Number(std?.agencySize || tOpts.headerFontSize || 12);
    const agencyBold = std ? std.agencyBold !== false : true;
    const agencyItalic = Boolean(std?.agencyItalic);
    const agencyUpper = std ? std.agencyUpper !== false : true;

    // Ô [0,0]: Cơ quan chủ quản (tách dòng theo cụm) + Cơ quan ban hành (viết liền 1 dòng) + Đường kẻ nét liền / * / ***
    const rawParent = parentUpper ? String(info.parentAgency || "").toUpperCase() : String(info.parentAgency || "");
    const rawAgency = agencyUpper ? String(info.agencyName || "").toUpperCase() : String(info.agencyName || "");
    const parentLines = splitBalancedAgencyLines(rawParent, 24);
    const agencyLines = formatAgencyNameLines(rawAgency);
    let c00Inner = "";
    parentLines.forEach((line) => {
      c00Inner += buildParagraphXml(line, { size: parentSize, bold: parentBold, italic: parentItalic, align: "center", spaceAfterPt: 1 });
    });
    agencyLines.forEach((line, idx) => {
      c00Inner += buildParagraphXml(line, {
        size: agencySize,
        bold: agencyBold,
        italic: agencyItalic,
        align: "center",
        spaceAfterPt: idx === agencyLines.length - 1 ? 2 : 1
      });
    });
    const sepType = (std && std.separatorType) || info.separatorType || (def.hasStarSeparator ? "*" : id === "doan" ? "***" : "line");
    if (sepType === "***" || sepType === "*") {
      c00Inner += buildParagraphXml(sepType, { size: 13, bold: true, align: "center", spaceBeforePt: 0, spaceAfterPt: 4 });
    } else if (sepType !== "none") {
      c00Inner += buildCenteredRuleXml(leftW, 0.45, 2, 4);
    }

    // Ô [0,1]: Quốc hiệu / Tiêu đề tổ chức & Tiêu ngữ
    const mottoTopText = (std && std.mottoTop) || def.mottoTop;
    const mottoTopSize = Number(std?.mottoTopSize || (isDangOrDoan ? 15 : 12));
    const mottoTopBold = std ? std.mottoTopBold !== false : true;
    const mottoTopItalic = Boolean(std?.mottoTopItalic);
    const mottoTopUnderline = std ? Boolean(std.mottoTopUnderline || std.mottoRuleStyle === "underline") : id === "doan";
    const showSub = std ? Boolean(std.showMottoSub && std.mottoSub) : Boolean(def.mottoSub);
    const mottoSubText = (std && std.mottoSub) || def.mottoSub || "";

    let c01Inner = buildParagraphXml(mottoTopText, {
      size: mottoTopSize,
      bold: mottoTopBold,
      italic: mottoTopItalic,
      underline: mottoTopUnderline,
      align: "center",
      spaceAfterPt: showSub ? 2 : 4
    });
    if (showSub) {
      c01Inner += buildParagraphXml(mottoSubText, {
        size: Number(std?.mottoSubSize || 13),
        bold: std ? std.mottoSubBold !== false : true,
        italic: Boolean(std?.mottoSubItalic),
        align: "center",
        spaceAfterPt: 2
      });
      if (!std || std.mottoRuleStyle !== "none") {
        c01Inner += buildCenteredRuleXml(rightW, 0.6, 2, 4);
      }
    } else if (std && std.mottoRuleStyle === "line") {
      c01Inner += buildCenteredRuleXml(rightW, 0.62, 2, 4);
    }

    // Ô [1,0]: Số, ký hiệu (+ V/v riêng đoạn nếu là Công văn)
    const soSize = Number(std?.soSize || 13);
    const finalSoText = std && std.soHasColon === false ? soText.replace(/^Số\s*:\s*/i, "Số ") : soText;
    let c10Inner = buildParagraphXml(finalSoText, {
      size: soSize,
      bold: false,
      align: "center",
      spaceBeforePt: 4,
      spaceAfterPt: docType === "Công văn" ? 3 : 2
    });
    if (docType === "Công văn") {
      c10Inner += buildParagraphXml("V/v [Trích yếu nội dung Công văn]", {
        size: 12,
        italic: isDangOrDoan,
        align: "left",
        spaceBeforePt: 1,
        spaceAfterPt: 2
      });
    }

    // Ô [1,1]: Địa danh, ngày tháng năm
    const c11Inner = buildParagraphXml(dateLine, {
      size: Number(std?.dateSize || 13),
      italic: std ? std.dateItalic !== false : true,
      align: "center",
      spaceBeforePt: 4,
      spaceAfterPt: 2
    });

    const row1 = `<w:tr>${buildCellXml(leftW, c00Inner)}${buildCellXml(rightW, c01Inner)}</w:tr>`;
    const row2 = `<w:tr>${buildCellXml(leftW, c10Inner)}${buildCellXml(rightW, c11Inner)}</w:tr>`;
    return buildFixedTableXml([leftW, rightW], row1 + row2, { bordered: false, cellPadLRTwips: 20, cellPadTBTwips: 10 });
  }

  async function insertHeaderBlock(profileId, docType = "Công văn", infoOverride = null) {
    try {
      await Word.run(async (context) => {
        const id = profileId || PCDT.getActiveProfileId();
        const def = PCDT.getProfileDefinition(id);
        const usableTwips = await measureUsableWidthTwips(context);
        const tblXml = buildHeaderTableXml(id, docType, usableTwips, infoOverride);
        const ooxml = wrapFlatOpcOoxml(tblXml + buildParagraphXml("", { size: 13, spaceAfterPt: 4 }));
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn khối Quốc hiệu & Cơ quan chuẩn OOXML (${def.shortName}).`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn khối Quốc hiệu & Cơ quan: " + err.message);
    }
  }

  // =========================================================================
  // 2. BUILDER OOXML: CĂN CỨ NỀN TẢNG (TÙY CHỈNH THEO ĐƠN VỊ)
  // =========================================================================
  function buildThreeCanCuXml(defaults) {
    const bodySize = defaults.fontSize || 13;
    const indentCm = defaults.indent || 1.27;
    const sp = defaults.spaceBeforeAfter || 6;
    const lineMult = defaults.lineSpacing || 1.15;
    const lines = PCDT.getFoundationalCanCuLines ? PCDT.getFoundationalCanCuLines() : (PCDT.STANDARD_THREE_CAN_CU_PCDT || []);
    return lines.map((line) =>
      buildParagraphXml(line, {
        size: bodySize,
        italic: true,
        align: "both",
        firstLineCm: indentCm,
        spaceBeforePt: sp,
        spaceAfterPt: sp,
        lineMultiple: lineMult
      })
    ).join("");
  }

  async function insertThreeFoundationalCanCu() {
    try {
      await Word.run(async (context) => {
        const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13, indent: 1.27, spaceBeforeAfter: 6, lineSpacing: 1.15 };
        const lines = PCDT.getFoundationalCanCuLines ? PCDT.getFoundationalCanCuLines() : [];
        if (lines.length === 0) {
          PCDT.setStatus("⚠️ Chưa thiết lập Căn cứ nền tảng. Vào Cài đặt Hệ thống → Quy định & Từ điển để thêm.");
          return;
        }
        const ooxml = wrapFlatOpcOoxml(buildThreeCanCuXml(defaults));
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        PCDT.setStatus("✅ Đã chèn Căn cứ nền tảng (có thể tùy chỉnh trong Cài đặt Hệ thống)!");
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn Căn cứ nền tảng: " + err.message);
    }
  }

  // =========================================================================
  // 3. BUILDER OOXML: KHỐI NƠI NHẬN & CHỮ KÝ (ĐỌC CẤU HÌNH QUY CHUẨN v2.4)
  // =========================================================================
  function buildSignatureTableXml(profileId, docType = "Công văn", signerOverride = null, usableTwips = DEFAULT_USABLE_TWIPS, recipientsOverride = null, teamSigners = null) {
    const id = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const info = PCDT.getProfileUserInfo(id);
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
    const tOpts = getEffectiveTemplateOptions();

    const recTitleSize = Number(std?.recipientsTitleSize || 12);
    const recTitleBold = std ? std.recipientsTitleBold !== false : true;
    const recTitleItalic = std ? Boolean(std.recipientsTitleItalic) : true;
    const recItemSize = Number(std?.recipientsItemSize || 11);
    const signerTitleSize = Number(std?.signerTitleSize || std?.bodySize || 13);
    const signerNameSize = Number(std?.signerNameSize || std?.bodySize || 13);
    const blankLinesCount = Math.max(2, Math.min(6, Number(std?.signatureBlankLines || tOpts.signatureBlankLines) || 4));

    const rawRec =
      Array.isArray(recipientsOverride)
        ? recipientsOverride.join("\n")
        : typeof recipientsOverride === "string" && recipientsOverride.trim()
        ? recipientsOverride
        : info.recipients || "- Như trên;\n- Lưu: VT.";
    const recLines = rawRec
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);
    if (docType === "Quyết định" && !recipientsOverride && !recLines.some((l) => /Như\s+Điều/i.test(l))) {
      recLines.unshift("- Như Điều 3;");
    }

    // Trường hợp Tổ trực thuộc ký theo cấu hình bố cục v2.9 (grid2 = Lưới 2 cột Tổ Thẩm định; split2 = Trái Thành viên / Phải Tổ trưởng Tổ Chuyên gia)
    if (teamSigners && !Array.isArray(teamSigners) && typeof teamSigners === "object" && Array.isArray(teamSigners.members) && teamSigners.members.length > 0) {
      const layout = teamSigners.layout === "split2" ? "split2" : "grid2";
      const members = teamSigners.members;
      const teamNameUpper = String(teamSigners.teamName || "TỔ CHUYÊN GIA").trim().toUpperCase();
      const showRec = teamSigners.includeRecipients !== false && recLines.length > 0;

      const makeSigCell = (sig) => {
        const rawTitle = String(sig.title || sig.wordTitle || "THÀNH VIÊN").replace(/\s*\/\s*/g, "\n");
        const tLines = rawTitle.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
        let c = "";
        tLines.forEach((l) => {
          c += buildParagraphXml(l.toUpperCase(), { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 2, keepNext: true });
        });
        for (let k = 0; k < blankLinesCount; k++) {
          c += buildParagraphXml("", { size: signerTitleSize, align: "center", spaceAfterPt: 2, keepNext: true });
        }
        if (sig.name && String(sig.name).trim()) {
          c += buildParagraphXml(String(sig.name).trim(), { size: signerNameSize, bold: true, align: "center", spaceAfterPt: 4 });
        }
        return c;
      };

      let outXml = "";
      let recHandled = false;

      if (layout === "split2") {
        // Kiểu 2 (Ảnh 3 - Tổ Chuyên gia): Cột trái liệt kê Thành viên (- Ông/Bà ...), Cột phải Tổ trưởng ký
        let leaderIdx = members.findIndex((m) => /tổ\s+trưởng|chủ\s+tịch/i.test(String(m.teamRole || "")));
        if (leaderIdx < 0) leaderIdx = members.length - 1;
        const leader = members[leaderIdx];
        const others = members.filter((_, i) => i !== leaderIdx);

        const colLeft = Math.round(usableTwips * 0.54);
        const colRight = usableTwips - colLeft;
        const leftTitle = String(teamSigners.leftHeading || `THÀNH VIÊN ${teamNameUpper}`).trim().toUpperCase();
        let cL = buildParagraphXml(leftTitle, { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 6, keepNext: true });
        others.forEach((m) => {
          const sal = String(m.honorific || "Ông").trim();
          const nm = String(m.name || "").trim();
          if (!nm) return;
          const prefix = sal ? `${sal} ` : "";
          cL += buildParagraphXml(`- ${prefix}${nm}`, { size: signerNameSize, bold: false, align: "left", spaceBeforePt: 14, spaceAfterPt: 4 });
        });
        if (others.length === 0) {
          cL += buildParagraphXml("- [Họ và tên thành viên]", { size: signerNameSize, align: "left", spaceBeforePt: 12, spaceAfterPt: 4 });
        }

        const rightRawTitle = String(teamSigners.rightHeading || (leader && leader.rightTitle) || `TỔ TRƯỞNG\n${teamNameUpper}`).replace(/\s*\/\s*/g, "\n");
        const rLines = rightRawTitle.split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
        let cR = "";
        rLines.forEach((l) => {
          cR += buildParagraphXml(l.toUpperCase(), { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 2, keepNext: true });
        });
        const rBlanks = Math.max(blankLinesCount + 1, others.length + 1);
        for (let k = 0; k < Math.min(8, rBlanks); k++) {
          cR += buildParagraphXml("", { size: signerTitleSize, align: "center", spaceAfterPt: 2, keepNext: true });
        }
        if (leader && leader.name && String(leader.name).trim()) {
          cR += buildParagraphXml(String(leader.name).trim(), { size: signerNameSize, bold: true, align: "center", spaceAfterPt: 0 });
        }

        outXml += buildFixedTableXml([colLeft, colRight], `<w:tr>${buildCellXml(colLeft, cL)}${buildCellXml(colRight, cR)}</w:tr>`, {
          bordered: false,
          cellPadLRTwips: 30,
          cellPadTBTwips: 20
        });
      } else {
        // Kiểu 1 (Tổ Thẩm định): Tiêu đề căn giữa đậm (tùy chọn) + Lưới 1..4 cột + tùy chọn Tổ trưởng ở cuối (bên phải Nơi nhận)
        if (teamSigners.showHeading && String(teamSigners.headingText || "").trim()) {
          outXml += buildParagraphXml(String(teamSigners.headingText).trim().toUpperCase(), {
            size: signerTitleSize,
            bold: true,
            align: "center",
            spaceBeforePt: 4,
            spaceAfterPt: 8,
            keepNext: true
          });
        }
        const colsPerRow = Math.min(4, Math.max(1, Number(teamSigners.colsPerRow) || 2));
        const leaderAtBottom = Boolean(teamSigners.leaderAtBottom);
        const leaderIdx = leaderAtBottom && members.length >= 2
          ? members.findIndex((m) => /tổ\s*trưởng|chủ\s*tịch/i.test(String(m.teamRole || m.title || "")))
          : -1;
        const leaderMember = leaderIdx >= 0 ? members[leaderIdx] : null;
        const gridMembers = leaderMember ? members.filter((_, idx) => idx !== leaderIdx) : members;

        if (gridMembers.length > 0) {
          const colWidths = [];
          const baseW = Math.floor(usableTwips / colsPerRow);
          for (let c = 0; c < colsPerRow; c++) {
            colWidths.push(c === colsPerRow - 1 ? usableTwips - baseW * (colsPerRow - 1) : baseW);
          }
          let rowsXml = "";
          for (let i = 0; i < gridMembers.length; i += colsPerRow) {
            let cells = "";
            for (let c = 0; c < colsPerRow; c++) {
              const m = gridMembers[i + c];
              cells += buildCellXml(colWidths[c], m ? makeSigCell(m) : buildParagraphXml("", { size: 6 }));
            }
            rowsXml += `<w:tr>${cells}</w:tr>`;
          }
          outXml += buildFixedTableXml(colWidths, rowsXml, {
            bordered: false,
            cellPadLRTwips: 20,
            cellPadTBTwips: 22
          });
        }

        if (leaderMember) {
          const wRec = Math.round(usableTwips * 0.45);
          const wLead = usableTwips - wRec;
          let recCellXml = "";
          if (showRec) {
            recCellXml += buildParagraphXml("Nơi nhận:", { size: recTitleSize, bold: recTitleBold, italic: recTitleItalic, align: "left", spaceAfterPt: 2 });
            recLines.forEach((line) => {
              recCellXml += buildParagraphXml(line, { size: recItemSize, align: "left", spaceAfterPt: 1 });
            });
            recHandled = true;
          } else {
            recCellXml = buildParagraphXml("", { size: 6 });
          }
          outXml += buildFixedTableXml([wRec, wLead], `<w:tr>${buildCellXml(wRec, recCellXml)}${buildCellXml(wLead, makeSigCell(leaderMember))}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 20,
            cellPadTBTwips: 20
          });
        }
      }

      if (showRec && !recHandled) {
        outXml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
        outXml += buildParagraphXml("Nơi nhận:", { size: recTitleSize, bold: recTitleBold, italic: recTitleItalic, align: "left", spaceAfterPt: 2 });
        recLines.forEach((line) => {
          outXml += buildParagraphXml(line, { size: recItemSize, align: "left", spaceAfterPt: 1 });
        });
      }
      return outXml;
    }

    // Trường hợp Tổ trực thuộc ký nhiều thành viên (tương thích mảng legacy v2.7/v2.8):
    // Xếp thành viên chính (Tổ trưởng) bên phải, các thành viên khác sang trái (tối đa 3/hàng; 4 -> 2+2), Nơi nhận ở dưới cùng bên trái
    if (Array.isArray(teamSigners) && teamSigners.length >= 2) {
      const rows = arrangeCoSigningRows(teamSigners);
      let outXml = "";
      rows.forEach((chunk, rIdx) => {
        const makeCol = (sig) => {
          const tLines = String(sig.title || "THÀNH VIÊN").split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
          let c = "";
          tLines.forEach((l) => {
            c += buildParagraphXml(l.toUpperCase(), { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 2 });
          });
          for (let k = 0; k < blankLinesCount; k++) {
            c += buildParagraphXml("", { size: signerTitleSize, align: "center", spaceAfterPt: 2 });
          }
          if (sig.name && String(sig.name).trim()) {
            c += buildParagraphXml(String(sig.name).trim(), { size: signerNameSize, bold: true, align: "center", spaceAfterPt: 0 });
          }
          return c;
        };
        if (chunk.length === 1) {
          const wL = Math.round(usableTwips * 0.5);
          const wR = usableTwips - wL;
          outXml += buildFixedTableXml([wL, wR], `<w:tr>${buildCellXml(wL, buildParagraphXml("", { size: 6 }))}${buildCellXml(wR, makeCol(chunk[0]))}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 20,
            cellPadTBTwips: 15
          });
        } else if (chunk.length === 2) {
          const w0 = Math.round(usableTwips * 0.5);
          const w1 = usableTwips - w0;
          outXml += buildFixedTableXml([w0, w1], `<w:tr>${buildCellXml(w0, makeCol(chunk[0]))}${buildCellXml(w1, makeCol(chunk[1]))}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 20,
            cellPadTBTwips: 15
          });
        } else {
          const w0 = Math.round(usableTwips / 3);
          const w1 = Math.round(usableTwips / 3);
          const w2 = usableTwips - w0 - w1;
          outXml += buildFixedTableXml([w0, w1, w2], `<w:tr>${buildCellXml(w0, makeCol(chunk[0]))}${buildCellXml(w1, makeCol(chunk[1]))}${buildCellXml(w2, makeCol(chunk[2]))}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 16,
            cellPadTBTwips: 15
          });
        }
        if (rIdx < rows.length - 1) outXml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      });
      outXml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      outXml += buildParagraphXml("Nơi nhận:", { size: recTitleSize, bold: recTitleBold, italic: recTitleItalic, align: "left", spaceAfterPt: 2 });
      recLines.forEach((line) => {
        outXml += buildParagraphXml(line, { size: recItemSize, align: "left", spaceAfterPt: 1 });
      });
      return outXml;
    }

    const leftW = Math.round(usableTwips * 0.48);
    const rightW = usableTwips - leftW;

    // Cột trái: Nơi nhận
    let cLeft = buildParagraphXml("Nơi nhận:", {
      size: recTitleSize,
      bold: recTitleBold,
      italic: recTitleItalic,
      align: "left",
      spaceAfterPt: 2
    });
    recLines.forEach((line) => {
      cLeft += buildParagraphXml(line, { size: recItemSize, align: "left", spaceAfterPt: 1 });
    });

    // Cột phải: Quyền hạn, Chức vụ & Họ tên người ký
    let effectiveTitle = info.signerTitle || "GIÁM ĐỐC";
    let effectiveName = info.signerName || "";
    let explicitNoName = false;

    if (signerOverride && typeof signerOverride === "object") {
      if (signerOverride.title && signerOverride.title.trim()) effectiveTitle = signerOverride.title.trim();
      if (Object.prototype.hasOwnProperty.call(signerOverride, "name")) {
        effectiveName = String(signerOverride.name || "").trim();
        explicitNoName = effectiveName === "";
      }
    } else if (typeof signerOverride === "string" && signerOverride.trim()) {
      effectiveTitle = signerOverride.trim();
    }

    const titleLines = effectiveTitle
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean);

    let cRight = "";
    titleLines.forEach((line) => {
      cRight += buildParagraphXml(line.toUpperCase(), { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 2 });
    });
    for (let k = 0; k < blankLinesCount; k++) {
      cRight += buildParagraphXml("", { size: signerTitleSize, align: "center", spaceAfterPt: 2 });
    }
    if (!explicitNoName) {
      cRight += buildParagraphXml(effectiveName || "[Họ và tên người ký]", {
        size: signerNameSize,
        bold: true,
        align: "center",
        spaceAfterPt: 0
      });
    }

    const row = `<w:tr>${buildCellXml(leftW, cLeft)}${buildCellXml(rightW, cRight)}</w:tr>`;
    return buildFixedTableXml([leftW, rightW], row, { bordered: false, cellPadLRTwips: 30, cellPadTBTwips: 20 });
  }

  function buildLeadershipApprovalXml(profileId, leaderRole = "Phó Giám đốc", leaderName = "", blankLines = 11) {
    const id = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
    const textSize = Number(std?.signerNameSize || std?.bodySize || 13);
    const role = String(leaderRole || "Giám đốc").trim();
    const name = String(leaderName || "").trim();
    const heading = name ? `Ý kiến phê duyệt của ${role} ${name}` : `Ý kiến phê duyệt của ${role}`;
    const linesCount = Math.max(3, Math.min(15, Number(blankLines) || 11));

    let xml = buildParagraphXml(heading, {
      size: textSize,
      bold: true,
      align: "center",
      spaceBeforePt: 8,
      spaceAfterPt: 4
    });
    for (let i = 0; i < linesCount; i++) {
      xml += buildParagraphXml("", { size: textSize, align: "center", spaceAfterPt: 0, lineMultiple: 1.0 });
    }
    return xml;
  }

  function buildMultiApprovalXml(profileId, approversList = [], blankLines = 11) {
    const list = Array.isArray(approversList) && approversList.length > 0
      ? approversList
      : [{ role: "Phó Giám đốc", name: "" }];
    return list.map((ap) => buildLeadershipApprovalXml(profileId, ap.role, ap.name, blankLines)).join("");
  }

  async function insertMultiLeadershipApprovalBlocks(profileId, approversList = [], blankLines = 11) {
    try {
      await Word.run(async (context) => {
        const id = profileId || PCDT.getActiveProfileId();
        const approvalXml = buildMultiApprovalXml(id, approversList, blankLines);
        const ooxml = wrapFlatOpcOoxml(approvalXml);
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        const summary = (approversList || []).map((a) => (a.name ? `${a.role} ${a.name}` : a.role)).join(" & ");
        PCDT.setStatus(`✅ Đã chèn mục Ý kiến phê duyệt (${summary || "Lãnh đạo"}, ${blankLines} dòng đơn D-Office).`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn mục Ý kiến phê duyệt: " + err.message);
    }
  }

  async function insertLeadershipApprovalBlock(profileId, leaderRole = "Phó Giám đốc", leaderName = "", blankLines = 11) {
    await insertMultiLeadershipApprovalBlocks(profileId, [{ role: leaderRole, name: leaderName }], blankLines);
  }

  async function insertSignatureAndRecipientBlock(profileId, docType = "Công văn", recipientsOverride = null, signerOverride = null, approvalOpts = null, teamSigners = null) {
    try {
      await Word.run(async (context) => {
        const id = profileId || PCDT.getActiveProfileId();
        const def = PCDT.getProfileDefinition(id);
        const usableTwips = await measureUsableWidthTwips(context);
        let bodyXml = buildParagraphXml("", { size: 6, spaceAfterPt: 2 }) + buildSignatureTableXml(id, docType, signerOverride, usableTwips, recipientsOverride, teamSigners);
        if (approvalOpts && approvalOpts.enabled) {
          bodyXml += buildLeadershipApprovalXml(id, approvalOpts.role, approvalOpts.name);
        }
        const ooxml = wrapFlatOpcOoxml(bodyXml);
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        PCDT.setStatus(
          approvalOpts && approvalOpts.enabled
            ? `✅ Đã chèn khối Chữ ký + Ý kiến phê duyệt Lãnh đạo (${def.shortName}).`
            : `✅ Đã chèn bảng Nơi nhận & Khối chữ ký chuẩn OOXML (${def.shortName}).`
        );
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn bảng Nơi nhận & Chữ ký: " + err.message);
    }
  }

  // =========================================================================
  // 4. BUILDER OOXML: DẤU ĐỘ KHẨN / ĐỘ MẬT CHUẨN KHUNG ĐỎ NĐ 30 (HỖ TRỢ TÙY CHỈNH MÀU)
  // =========================================================================
  function buildUrgencyStampXml(markLabel = "KHẨN", colorHex = "DC2626") {
    const label = String(markLabel || "KHẨN").trim().toUpperCase();
    const cleanColor = String(colorHex || "DC2626").replace(/^#/, "");
    const boxWidthTwips = Math.max(2100, label.length * 220 + 600);
    const inner = buildParagraphXml(label, {
      size: 13,
      bold: true,
      color: cleanColor,
      align: "center",
      spaceBeforePt: 2,
      spaceAfterPt: 2
    });
    const row = `<w:tr>${buildCellXml(boxWidthTwips, inner, "center")}</w:tr>`;
    return buildFixedTableXml([boxWidthTwips], row, {
      bordered: true,
      borderSz: 12,
      borderColor: cleanColor,
      align: "left",
      cellPadLRTwips: 100,
      cellPadTBTwips: 40
    });
  }

  async function insertUrgencyOrSecurityMark(markLabel = "KHẨN", colorHex = null) {
    const label = String(markLabel || "KHẨN").trim().toUpperCase();
    let finalColor = colorHex;
    if (!finalColor && PCDT.getUrgencyMarks) {
      const found = PCDT.getUrgencyMarks().find((m) => (m.label || "").toUpperCase() === label);
      if (found && found.color) finalColor = found.color;
    }
    try {
      await Word.run(async (context) => {
        const ooxml = wrapFlatOpcOoxml(buildUrgencyStampXml(label, finalColor || "DC2626"));
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn dấu "${label}" khung chuẩn NĐ 30!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn dấu độ khẩn/độ mật: " + err.message);
    }
  }

  // =========================================================================
  // 6. THÊM TRANG NGANG (A4 LANDSCAPE) / TRANG DỌC (A4 PORTRAIT) TẠI VỊ TRÍ CON TRỎ
  // =========================================================================
  async function insertOrientationBreak(orientation = "landscape") {
    const isLand = orientation === "landscape";
    const id = PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
    try {
      await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.insertBreak(Word.BreakType.sectionNext, Word.InsertLocation.after);
        await context.sync();

        const sections = context.document.sections;
        sections.load("items");
        await context.sync();
        if (sections.items.length > 0) {
          const lastSec = sections.items[sections.items.length - 1];
          const ps = lastSec.pageSetup;
          const wMm = isLand ? 297 : 210;
          const hMm = isLand ? 210 : 297;
          ps.pageWidth = PCDT.mmToPt(wMm);
          ps.pageHeight = PCDT.mmToPt(hMm);
          ps.topMargin = PCDT.mmToPt(std?.marginTop || 20);
          ps.bottomMargin = PCDT.mmToPt(std?.marginBottom || 20);
          ps.leftMargin = PCDT.mmToPt(std?.marginLeft || 30);
          ps.rightMargin = PCDT.mmToPt(std?.marginRight || 15);
          try {
            if ("orientation" in ps) ps.orientation = isLand ? "Landscape" : "Portrait";
          } catch (_e) {}
          await context.sync();
        }
        PCDT.setStatus(isLand ? "✅ Đã thêm trang ngang (A4 Landscape) mới!" : "✅ Đã thêm trang dọc (A4 Portrait) mới!");
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi thêm trang ngang/dọc: " + err.message);
    }
  }

  // =========================================================================
  // 5. BUILDER OOXML: TÊN LOẠI & TRÍCH YẾU + SINH KHUNG MẪU ĐẦY ĐỦ (1 CTRL+Z)
  // =========================================================================
  function buildDocTypeTitleXml(docType, bodySize = 13, usableTwips = DEFAULT_USABLE_TWIPS) {
    if (docType === "Công văn") {
      return buildParagraphXml("V/v [Trích yếu nội dung Công văn]", { size: 12, align: "left", spaceBeforePt: 4, spaceAfterPt: 8 });
    }
    return (
      buildParagraphXml(docType.toUpperCase(), { size: 14, bold: true, align: "center", spaceBeforePt: 10, spaceAfterPt: 2 }) +
      buildParagraphXml("Về việc [Trích yếu nội dung văn bản]", { size: bodySize, bold: true, align: "center", spaceBeforePt: 0, spaceAfterPt: 2 }) +
      buildCenteredRuleXml(usableTwips, 0.34, 2, 8)
    );
  }

  async function insertDocTypeTitleBlock(docType = "Công văn") {
    try {
      await Word.run(async (context) => {
        const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13 };
        const usableTwips = await measureUsableWidthTwips(context);
        const ooxml = wrapFlatOpcOoxml(buildDocTypeTitleXml(docType, defaults.fontSize || 13, usableTwips));
        const sel = context.document.getSelection();
        sel.insertOoxml(ooxml, Word.InsertLocation.after);
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn khối Tên loại & Trích yếu (${docType}).`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn tên loại văn bản: " + err.message);
    }
  }

  function buildFullDocumentBodyXml(profileId, docType, defaults, usableTwips = DEFAULT_USABLE_TWIPS, approvalOpts = null, extraOpts = null) {
    const id = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const infoOverride = extraOpts && extraOpts.infoOverride ? extraOpts.infoOverride : null;
    const signerOverride = extraOpts && extraOpts.signerOverride ? extraOpts.signerOverride : null;
    const recipientsOverride = extraOpts && extraOpts.recipientsOverride !== undefined ? extraOpts.recipientsOverride : null;
    const teamSigners = extraOpts && Array.isArray(extraOpts.teamSigners) ? extraOpts.teamSigners : null;
    const info = infoOverride ? { ...PCDT.getProfileUserInfo(id), ...infoOverride } : PCDT.getProfileUserInfo(id);
    const bodySize = defaults.fontSize || 13;
    const indentCm = defaults.indent || 1.27;
    const sp = defaults.spaceBeforeAfter || 6;
    const lineMult = defaults.lineSpacing || 1.15;

    const pBody = (text, extra = {}) =>
      buildParagraphXml(text, {
        size: bodySize,
        align: "both",
        firstLineCm: indentCm,
        spaceBeforePt: sp,
        spaceAfterPt: sp,
        lineMultiple: lineMult,
        ...extra
      });

    let xml = buildHeaderTableXml(id, docType, usableTwips, infoOverride);

    if (docType === "Công văn") {
      xml += buildParagraphXml("Kính gửi: [Tên cơ quan / đơn vị nhận]", { size: bodySize, align: "center", spaceBeforePt: 10, spaceAfterPt: 10 });
      xml += pBody("[Nội dung công văn...]");
      xml += pBody("Trân trọng./.");
    } else {
      xml += buildDocTypeTitleXml(docType, bodySize, usableTwips);

      if (docType === "Quyết định") {
        const authLines = (info.authorityTitle || "GIÁM ĐỐC\nĐƠN VỊ MẪU").split(/\r?\n/);
        authLines.forEach((al) => {
          xml += buildParagraphXml(al.trim().toUpperCase(), { size: 14, bold: true, align: "center", spaceBeforePt: 2, spaceAfterPt: 2 });
        });
        if (id === "pcdt") {
          xml += buildThreeCanCuXml(defaults);
        } else {
          xml += pBody("Căn cứ Điều lệ và quy định hiện hành;", { italic: true });
        }
        xml += pBody("Căn cứ [Văn bản căn cứ trực tiếp];", { italic: true });
        xml += pBody("Theo đề nghị của [Trưởng phòng / đơn vị đề nghị],", { italic: true });
        xml += buildParagraphXml("QUYẾT ĐỊNH:", { size: 14, bold: true, align: "center", spaceBeforePt: 8, spaceAfterPt: 6 });
        xml += pBody("Điều 1. [Nội dung quyết định...]");
        xml += pBody("Điều 2. Quyết định này có hiệu lực kể từ ngày ký.");
        xml += pBody("Điều 3. Các Trưởng phòng, ban và đơn vị liên quan chịu trách nhiệm thi hành Quyết định này./.");
      } else if (docType === "Tờ trình") {
        xml += buildParagraphXml("Kính gửi: [Cấp có thẩm quyền]", { size: bodySize, align: "center", spaceBeforePt: 6, spaceAfterPt: 8 });
        xml += pBody("Căn cứ [Văn bản căn cứ];");
        xml += pBody("1. Sự cần thiết và cơ sở đề xuất: [Nội dung...]");
        xml += pBody("2. Nội dung đề xuất: [Nội dung...]");
        xml += pBody("Kính trình [Cấp có thẩm quyền] xem xét, phê duyệt./.");
      } else if (docType === "Báo cáo") {
        xml += buildParagraphXml("Kính gửi: [Cơ quan / Cấp trên]", { size: bodySize, align: "center", spaceBeforePt: 6, spaceAfterPt: 8 });
        xml += pBody("I. KẾT QUẢ THỰC HIỆN", { bold: true });
        xml += pBody("[Nội dung kết quả thực hiện...]");
        xml += pBody("II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN", { bold: true });
        xml += pBody("[Nội dung tồn tại, hạn chế...]");
        xml += pBody("III. PHƯƠNG HƯỚNG, NHIỆM VỤ VÀ KIẾN NGHỊ", { bold: true });
        xml += pBody("Trên đây là báo cáo của đơn vị, kính trình [Cấp trên] xem xét, chỉ đạo./.");
      } else if (docType === "Kế hoạch") {
        xml += pBody("I. MỤC ĐÍCH, YÊU CẦU", { bold: true });
        xml += pBody("[Nội dung mục đích, yêu cầu...]");
        xml += pBody("II. NỘI DUNG, NHIỆM VỤ TRỌNG TÂM", { bold: true });
        xml += pBody("[Nội dung nhiệm vụ trọng tâm...]");
        xml += pBody("III. TỔ CHỨC THỰC HIỆN", { bold: true });
        xml += pBody("Các đơn vị nghiêm túc triển khai thực hiện kế hoạch này./.");
      } else if (docType === "Nghị quyết") {
        xml += pBody("Căn cứ [Văn bản căn cứ];", { italic: true });
        xml += buildParagraphXml("QUYẾT NGHỊ:", { size: 14, bold: true, align: "center", spaceBeforePt: 8, spaceAfterPt: 6 });
        xml += pBody("1. [Nội dung quyết nghị...]");
        xml += pBody("2. Tổ chức thực hiện: [Phân công tổ chức thực hiện]/.");
      } else {
        xml += pBody("[Nội dung văn bản...]/.");
      }
    }

    xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
    xml += buildSignatureTableXml(id, docType, signerOverride, usableTwips, recipientsOverride, teamSigners);
    if (approvalOpts && approvalOpts.enabled) {
      xml += buildLeadershipApprovalXml(id, approvalOpts.role, approvalOpts.name);
    }
    return xml;
  }

  async function insertDocumentTemplate(profileId, docType = "Công văn", approvalOpts = null) {
    try {
      await Word.run(async (context) => {
        const id = profileId || PCDT.getActiveProfileId();
        const def = PCDT.getProfileDefinition(id);
        const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
        const defaults = {
          fontSize: (std && std.bodySize) || 13,
          indent: (std && std.indentCm) || 1.27,
          spaceBeforeAfter: (std && std.spaceBeforeAfter) || 6,
          lineSpacing: (std && std.lineSpacing) || 1.15,
          marginTop: (std && std.marginTop) || 20,
          marginBottom: (std && std.marginBottom) || 20,
          marginLeft: (std && std.marginLeft) || 30,
          marginRight: (std && std.marginRight) || 15,
          docTypeTitleSize: (std && std.docTypeTitleSize) || 14
        };

        // 1. Thiết lập lề A4 đúng theo Quy chuẩn của khối đang chọn
        if (PCDT.mmToPt) {
          const sec = context.document.sections.getFirst();
          sec.pageSetup.pageWidth = PCDT.mmToPt(210);
          sec.pageSetup.pageHeight = PCDT.mmToPt(297);
          sec.pageSetup.topMargin = PCDT.mmToPt(defaults.marginTop);
          sec.pageSetup.bottomMargin = PCDT.mmToPt(defaults.marginBottom);
          sec.pageSetup.leftMargin = PCDT.mmToPt(defaults.marginLeft);
          sec.pageSetup.rightMargin = PCDT.mmToPt(defaults.marginRight);
        }

        const usableMm = 210 - defaults.marginLeft - defaults.marginRight;
        const usableTwips = Math.round(usableMm * 56.6929);

        // 2. Chèn toàn bộ khung văn bản chuẩn trong 1 gói OOXML duy nhất (1 lần Ctrl + Z!)
        const bodyXml = buildFullDocumentBodyXml(id, docType, defaults, usableTwips, approvalOpts);
        const ooxml = wrapFlatOpcOoxml(bodyXml);
        await insertOoxmlSmart(context, ooxml);
        await context.sync();
        PCDT.setStatus(`✅ Đã sinh khung mẫu "${docType}" (${def.shortName}) chuẩn OOXML!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi sinh khung mẫu văn bản: " + err.message);
    }
  }

  // =========================================================================
  // 8. THƯ VIỆN 22 BIỂU MẪU CHUẨN PHỤ LỤC VII - QĐ 739/QĐ-EVN (BM1 -> BM23)
  // =========================================================================
  const QD739_TEMPLATES = [
    // Nhóm 1: Hành chính & Điều hành
    { code: "BM2", group: "admin", title: "Công văn", desc: "Văn bản trao đổi, hướng dẫn, đôn đốc (Số: .../PCĐT-<Phòng>, V/v ...)" },
    { code: "BM1", group: "admin", title: "Quyết định", desc: "Quyết định ban hành (tự kèm 3 Căn cứ Quy định hiện hành đối với khối PCĐT)" },
    { code: "BM3", group: "admin", title: "Tờ trình", desc: "Tờ trình đề xuất cấp trên phê duyệt (có Kính gửi)" },
    { code: "BM4", group: "admin", title: "Báo cáo", desc: "Báo cáo định kỳ / chuyên đề (có Kính gửi)" },
    { code: "BM17", group: "admin", title: "Thông báo", desc: "Thông báo kết luận cuộc họp, chủ trương, lịch làm việc" },
    { code: "BM5", group: "admin", title: "Chỉ thị", desc: "Chỉ thị điều hành của Giám đốc Công ty / Lãnh đạo đơn vị" },
    { code: "BM6", group: "admin", title: "Văn bản có tên loại khác", desc: "Kế hoạch, Chương trình, Hướng dẫn, Quy định, Quy chế, Nghị quyết..." },
    // Nhóm 2: Giao dịch, Họp & Giấy tờ hành chính
    { code: "BM8", group: "ops", title: "Giấy mời", desc: "Giấy mời họp, hội nghị, hội thảo (Thời gian, Địa điểm)" },
    { code: "BM12", group: "ops", title: "Biên bản họp / hội nghị", desc: "Biên bản cuộc họp (không địa danh trên đầu; cuối trang Thư ký | Chủ tọa)" },
    { code: "BM9", group: "ops", title: "Công điện", desc: "Công điện khẩn chỉ đạo phòng chống thiên tai / điều hành lưới điện" },
    { code: "BM10", group: "ops", title: "Giấy giới thiệu", desc: "Giấy giới thiệu CBCNV liên hệ công tác (có hạn giá trị)" },
    { code: "BM11", group: "ops", title: "Giấy nghỉ phép", desc: "Giấy nghỉ phép năm (kèm khung xác nhận nơi nghỉ phép)" },
    { code: "BM13", group: "ops", title: "Giấy biên nhận hồ sơ", desc: "Biên nhận tiếp nhận hồ sơ, tài liệu (Người tiếp nhận ký)" },
    { code: "BM14", group: "ops", title: "Giấy chứng nhận", desc: "Giấy chứng nhận sự việc, cá nhân, đơn vị" },
    { code: "BM15", group: "ops", title: "Phiếu chuyển", desc: "Phiếu chuyển đơn thư, văn bản đến cơ quan/phòng giải quyết" },
    { code: "BM16", group: "ops", title: "Phiếu gửi", desc: "Phiếu gửi tài liệu kèm theo (có khung xác nhận Người nhận)" },
    { code: "BM18", group: "ops", title: "Thư công", desc: "Thư chúc mừng, Thư khen, Thư thăm hỏi, Thư chia buồn (không đóng dấu)" },
    // Nhóm 3: Nội bộ Phòng/Ban & Đồng trình phê duyệt D-Office
    { code: "BM19", group: "internal", title: "Văn bản nội bộ xin ý kiến", desc: "Phòng/Ban gửi nội bộ trong Công ty xin ý kiến (ký hiệu /<Mã phòng>, 7 dòng ký)" },
    { code: "BM20", group: "internal", title: "Tờ trình / Báo cáo nội bộ (1 Phòng - 1 Lãnh đạo)", desc: "01 Phòng trình 01 Lãnh đạo duyệt (7 dòng ký trình + 11 dòng phê duyệt D-Office)" },
    { code: "BM21", group: "internal", title: "Đồng trình nội bộ (2 Phòng - 1 Lãnh đạo)", desc: "02 Phòng đồng trình A+B (bảng 3 cột + 11 dòng phê duyệt D-Office)" },
    { code: "BM22", group: "internal", title: "Tờ trình / Báo cáo nội bộ (1 Phòng - 2 Lãnh đạo)", desc: "01 Phòng trình 02 Lãnh đạo duyệt (PGĐ 11 dòng + GĐ 11 dòng D-Office)" },
    { code: "BM23", group: "internal", title: "Đồng trình nội bộ (3 Phòng - 2 Lãnh đạo)", desc: "03 Phòng đồng trình A+B+C (3 cột ký + 2 vùng duyệt 11 dòng + Nơi nhận dưới)" }
  ];

  function buildCustomHeaderTableXml(profileId, customHeader = {}, usableTwips = DEFAULT_USABLE_TWIPS) {
    const id = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const def = PCDT.getProfileDefinition(id);
    const info = PCDT.getProfileUserInfo(id);
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
    const tOpts = getEffectiveTemplateOptions();

    const ratioPct = Math.max(36, Math.min(48, Number((std && std.headerLeftRatio) || tOpts.headerLeftRatio) || 41.5));
    const leftW = Math.round(usableTwips * (ratioPct / 100));
    const rightW = usableTwips - leftW;

    const parentSize = Number(std?.parentSize || tOpts.headerFontSize || 12);
    const agencySize = Number(std?.agencySize || tOpts.headerFontSize || 12);
    const soSize = Number(std?.soSize || 13);
    const dateSize = Number(std?.dateSize || 13);
    const dateItalic = std ? std.dateItalic !== false : true;

    const parentText = (customHeader.parentAgency !== undefined ? customHeader.parentAgency : info.parentAgency || "").toUpperCase();
    const agencyText = (customHeader.agencyName !== undefined ? customHeader.agencyName : info.agencyName || "").toUpperCase();
    const soText = customHeader.soText !== undefined ? customHeader.soText : `Số: .../${info.codeSuffix || ""}`;
    const showDate = customHeader.showDate !== false;
    const dateLine = showDate ? formatHeaderDateLine(info.location, tOpts.dateMode) : "";
    const vvLine = customHeader.vvLine || "";

    let c00 = "";
    splitBalancedAgencyLines(parentText, 24).forEach((l) => {
      c00 += buildParagraphXml(l, { size: parentSize, bold: Boolean(std?.parentBold), align: "center", spaceAfterPt: 1 });
    });
    formatAgencyNameLines(agencyText).forEach((l, i, arr) => {
      c00 += buildParagraphXml(l, { size: agencySize, bold: true, align: "center", spaceAfterPt: i === arr.length - 1 ? 2 : 1 });
    });
    const sepType = (std && std.separatorType) || "line";
    if (sepType === "***" || sepType === "*") {
      c00 += buildParagraphXml(sepType, { size: 13, bold: true, align: "center", spaceAfterPt: 4 });
    } else if (sepType !== "none") {
      c00 += buildCenteredRuleXml(leftW, 0.45, 2, 4);
    }

    const mottoTop = (std && std.mottoTop) || def.mottoTop || "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
    const showSub = std ? std.showMottoSub !== false : Boolean(def.mottoSub);
    const mottoSub = showSub ? ((std && std.mottoSub) || def.mottoSub || "Độc lập - Tự do - Hạnh phúc") : "";
    let c01 = buildParagraphXml(mottoTop, {
      size: Number(std?.mottoTopSize || 12),
      bold: true,
      underline: Boolean(std?.mottoTopUnderline),
      align: "center",
      spaceAfterPt: showSub ? 1 : 2
    });
    if (showSub && mottoSub) {
      c01 += buildParagraphXml(mottoSub, { size: Number(std?.mottoSubSize || 13), bold: true, align: "center", spaceAfterPt: 2 });
    }
    if (!std?.mottoTopUnderline && std?.mottoRuleStyle !== "none") {
      c01 += buildCenteredRuleXml(rightW, 0.52, 2, 4);
    }

    let c10 = soText ? buildParagraphXml(soText, { size: soSize, align: "center", spaceBeforePt: 4, spaceAfterPt: vvLine ? 4 : 2 }) : buildParagraphXml("", { size: 6 });
    if (vvLine) {
      c10 += buildParagraphXml(vvLine, { size: Math.max(12, soSize - 1), align: "left", spaceBeforePt: 2, spaceAfterPt: 2 });
    }
    const c11 = dateLine
      ? buildParagraphXml(dateLine, { size: dateSize, italic: dateItalic, align: "center", spaceBeforePt: 4, spaceAfterPt: 2 })
      : buildParagraphXml("", { size: 6 });

    const rows =
      `<w:tr>${buildCellXml(leftW, c00)}${buildCellXml(rightW, c01)}</w:tr>` +
      `<w:tr>${buildCellXml(leftW, c10)}${buildCellXml(rightW, c11)}</w:tr>`;
    return buildFixedTableXml([leftW, rightW], rows, { bordered: false, cellPadLRTwips: 25, cellPadTBTwips: 15 });
  }

  function buildSignerColumnXml(titleStr, nameStr, signerTitleSize, signerNameSize, blankLines) {
    let xml = "";
    String(titleStr || "TRƯỞNG PHÒNG")
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean)
      .forEach((line) => {
        xml += buildParagraphXml(line.toUpperCase(), { size: signerTitleSize, bold: true, align: "center", spaceAfterPt: 2 });
      });
    const blanks = Math.max(3, Math.min(10, Number(blankLines) || 7));
    for (let i = 0; i < blanks; i++) {
      xml += buildParagraphXml("", { size: signerTitleSize, align: "center", spaceAfterPt: 0, lineMultiple: 1.0 });
    }
    xml += buildParagraphXml(nameStr || "[Họ và tên]", { size: signerNameSize, bold: true, align: "center", spaceAfterPt: 0 });
    return xml;
  }

  function buildRecipientsColumnXml(recLines, recTitleSize, recItemSize, recTitleBold = true, recTitleItalic = true) {
    let xml = buildParagraphXml("Nơi nhận:", {
      size: recTitleSize,
      bold: recTitleBold,
      italic: recTitleItalic,
      align: "left",
      spaceAfterPt: 2
    });
    (recLines || ["- Như trên;", "- Lưu: VT."]).forEach((line) => {
      xml += buildParagraphXml(line, { size: recItemSize, align: "left", spaceAfterPt: 1, lineMultiple: 1.0 });
    });
    return xml;
  }

  function resolveDeptEntryForInternal(deptSlug) {
    const slug = String(deptSlug || "vp").trim().toLowerCase().replace(/^dept_/i, "");
    const resolved = PCDT.resolveIssuingInfo("pcdt", "dept", `dept_${slug}`);
    const deptSigners = PCDT.getDeptSigners ? PCDT.getDeptSigners(slug) : [];
    const primarySigner = deptSigners[0] || null;
    return {
      slug,
      code: resolved.codeSuffix || slug.toUpperCase(),
      name: resolved.agencyName || `PHÒNG ${slug.toUpperCase()}`,
      signerTitle: (primarySigner && primarySigner.title) || resolved.signerTitle || "TRƯỞNG PHÒNG",
      signerName: (primarySigner && primarySigner.name) || resolved.signerName || ""
    };
  }

  /**
   * Sắp xếp danh sách phòng ký theo hàng:
   * - Phòng ưu tiên đầu tiên (phòng soạn thảo) luôn nằm bên PHẢI.
   * - Tối đa 3 phòng/hàng; nếu có đúng 4 phòng thì chia 2 hàng × 2 phòng:
   *   Hàng 1: [Đồng trình 1 | Phòng soạn thảo], Hàng 2: [Đồng trình 3 | Đồng trình 2].
   */
  function arrangeCoSigningRows(deptList) {
    const list = Array.isArray(deptList) ? deptList : [];
    const rows = [];
    let idx = 0;
    while (idx < list.length) {
      const rem = list.length - idx;
      const take = rem === 4 ? 2 : Math.min(3, rem);
      const slice = list.slice(idx, idx + take);
      // Đảo thứ tự trong hàng để phần tử ưu tiên cao hơn (phòng soạn thảo) nằm bên PHẢI
      rows.push(slice.slice().reverse());
      idx += take;
    }
    return rows;
  }

  function buildQd739BodyXml(templateCode, customOpts = {}, defaults = {}, usableTwips = DEFAULT_USABLE_TWIPS) {
    const code = String(templateCode || "BM2").toUpperCase();
    const id = customOpts.profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const infoOverride = customOpts.infoOverride || null;
    const signerOverride = customOpts.signerOverride || null;
    const recipientsOverride = customOpts.recipientsOverride !== undefined ? customOpts.recipientsOverride : null;
    const info = infoOverride ? { ...PCDT.getProfileUserInfo(id), ...infoOverride } : PCDT.getProfileUserInfo(id);
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;

    const bodySize = defaults.fontSize || (std && std.bodySize) || 13;
    const indentCm = defaults.indent || (std && std.indentCm) || 1.27;
    const sp = defaults.spaceBeforeAfter || (std && std.spaceBeforeAfter) || 6;
    const lineMult = defaults.lineSpacing || (std && std.lineSpacing) || 1.15;
    const titleSize = defaults.docTypeTitleSize || (std && std.docTypeTitleSize) || 14;
    const recTitleSize = Number(std?.recipientsTitleSize || 12);
    const recItemSize = Number(std?.recipientsItemSize || 11);
    const signerTitleSize = Number(std?.signerTitleSize || bodySize);
    const signerNameSize = Number(std?.signerNameSize || bodySize);

    const pBody = (text, opts = {}) =>
      buildParagraphXml(text, {
        size: bodySize,
        align: "both",
        firstLineCm: indentCm,
        spaceBeforePt: sp,
        spaceAfterPt: sp,
        lineMultiple: lineMult,
        ...opts
      });

    const pTitleBlock = (heading, subtitle = "") => {
      let x = buildParagraphXml(heading.toUpperCase(), { size: titleSize, bold: true, align: "center", spaceBeforePt: 10, spaceAfterPt: 2, keepNext: true });
      if (subtitle) {
        x += buildParagraphXml(subtitle, { size: bodySize, bold: true, align: "center", spaceBeforePt: 0, spaceAfterPt: 4, keepNext: true });
      }
      x += buildCenteredRuleXml(usableTwips, 0.34, 2, 8);
      return x;
    };

    const teamSigners = Array.isArray(customOpts.teamSigners) ? customOpts.teamSigners : null;
    const extraFullOpts = { infoOverride, signerOverride, recipientsOverride, teamSigners };

    // Các mẫu cơ bản dùng trực tiếp buildFullDocumentBodyXml đã tối ưu
    if (code === "BM1") return buildFullDocumentBodyXml(id, "Quyết định", defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);
    if (code === "BM2") return buildFullDocumentBodyXml(id, "Công văn", defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);
    if (code === "BM3") return buildFullDocumentBodyXml(id, "Tờ trình", defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);
    if (code === "BM4") return buildFullDocumentBodyXml(id, "Báo cáo", defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);
    if (code === "BM17") return buildFullDocumentBodyXml(id, "Thông báo", defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);

    const baseOrg = (info.typeOrgCode || (info.decisionSuffix && info.decisionSuffix.includes("-") ? info.decisionSuffix.split("-").slice(1).join("-") : info.codeSuffix) || "PCĐT").trim();
    const isDeptLevel = id === "pcdt" && info.issueLevel === "dept";
    const mkCode = (abbr) => (isDeptLevel ? `Số: .../${info.codeSuffix || "VP"}` : `Số: .../${abbr}-${baseOrg}`);
    const customHdrBase = infoOverride
      ? { parentAgency: info.parentAgency, agencyName: info.agencyName }
      : {};

    if (code === "BM5") {
      // Chỉ thị
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("CT") }, usableTwips);
      xml += pTitleBlock("CHỈ THỊ", "Về việc [Trích yếu nội dung Chỉ thị]");
      xml += pBody("[Nội dung nhận định tình hình và mục tiêu chỉ đạo...]");
      xml += pBody("1. [Nhiệm vụ thứ nhất...]");
      xml += pBody("2. [Nhiệm vụ thứ hai...]");
      xml += pBody("Thủ trưởng các đơn vị trực thuộc và Trưởng các Phòng/Ban nghiêm túc triển khai thực hiện Chỉ thị này./.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Chỉ thị", signerOverride || { title: "GIÁM ĐỐC", name: info.signerName || "" }, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM6") {
      // Văn bản có tên loại khác (Kế hoạch, Chương trình, Hướng dẫn, Quy định, Quy chế, Nghị quyết...)
      const docName = String(customOpts.customDocType || "Kế hoạch").trim();
      return buildFullDocumentBodyXml(id, docName, defaults, usableTwips, customOpts.approvalOpts, extraFullOpts);
    }

    if (code === "BM8") {
      // Giấy mời
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("GM") }, usableTwips);
      xml += pTitleBlock("GIẤY MỜI", "[Trích yếu nội dung cuộc họp / hội nghị]");
      xml += pBody(`${info.agencyName || "Đơn vị"} trân trọng kính mời: [Ông/Bà hoặc Đơn vị được mời]`);
      xml += pBody("Tới dự: [Tên cuộc họp / hội nghị / hội thảo...]");
      xml += pBody("Thời gian: ... giờ ..., ngày ... tháng ... năm ...");
      xml += pBody("Địa điểm: [Phòng họp / Hội trường...]");
      xml += pBody("Đề nghị Quý đại biểu tham dự đúng thành phần và thời gian quy định./.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Giấy mời", signerOverride, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM9") {
      // Công điện
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("CĐ") }, usableTwips);
      xml += pTitleBlock("CÔNG ĐIỆN", "[Trích yếu nội dung Công điện]");
      xml += buildParagraphXml(`${info.authorityTitle ? info.authorityTitle.replace(/\r?\n/g, " ") : "GIÁM ĐỐC ĐƠN VỊ MẪU"} điện:`, {
        size: bodySize,
        bold: true,
        align: "center",
        spaceBeforePt: 4,
        spaceAfterPt: 4
      });
      xml += pBody("- [Tên cơ quan / đơn vị nhận điện 1];", { firstLineCm: 2.2, spaceBeforePt: 2, spaceAfterPt: 2 });
      xml += pBody("- [Tên cơ quan / đơn vị nhận điện 2].", { firstLineCm: 2.2, spaceBeforePt: 2, spaceAfterPt: 6 });
      xml += pBody("[Nội dung Công điện chỉ đạo khẩn...]/.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Công điện", signerOverride, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM10") {
      // Giấy giới thiệu
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("GGT") }, usableTwips);
      xml += pTitleBlock("GIẤY GIỚI THIỆU", "");
      xml += pBody(`${info.agencyName || "Đơn vị"} trân trọng giới thiệu:`);
      xml += pBody("Ông (Bà): [Họ và tên người được giới thiệu]");
      xml += pBody("Chức vụ: [Chức vụ, đơn vị công tác]");
      xml += pBody("Được cử đến: [Tên cơ quan, tổ chức liên hệ công tác]");
      xml += pBody("Về việc: [Nội dung công tác]");
      xml += pBody("Đề nghị Quý cơ quan tạo điều kiện để ông (bà) có tên ở trên hoàn thành nhiệm vụ.");
      xml += pBody("Giấy này có giá trị đến hết ngày ... tháng ... năm ..../.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Giấy giới thiệu", signerOverride, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM11") {
      // Giấy nghỉ phép (kèm khung xác nhận nơi nghỉ phép)
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("GNP") }, usableTwips);
      xml += pTitleBlock("GIẤY NGHỈ PHÉP", "");
      xml += pBody("Xét Đơn xin nghỉ phép ngày ... tháng ... năm ... của ông (bà) [Họ và tên];");
      xml += pBody(`${info.agencyName || "Đơn vị"} cấp cho:`);
      xml += pBody("Ông (Bà): [Họ và tên] — Chức vụ: [Chức vụ, đơn vị công tác]");
      xml += pBody("Được nghỉ phép năm ... trong thời gian: ... ngày, kể từ ngày .../.../... đến hết ngày .../.../... tại [Nơi nghỉ phép].");
      xml += pBody("Số ngày nghỉ phép nêu trên được tính vào thời gian nghỉ phép hàng năm hưởng nguyên lương theo quy định./.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Giấy nghỉ phép", signerOverride, usableTwips, recipientsOverride);
      xml += buildParagraphXml("Xác nhận của cơ quan (tổ chức) hoặc chính quyền địa phương nơi nghỉ phép (nếu cần):", {
        size: 12,
        bold: true,
        italic: true,
        align: "left",
        spaceBeforePt: 10,
        spaceAfterPt: 2
      });
      xml += buildParagraphXml("(Ký tên, đóng dấu)", { size: 11, italic: true, align: "left", spaceAfterPt: 12 });
      return xml;
    }

    if (code === "BM12") {
      // Biên bản họp, hội nghị, hội thảo (KHÔNG có dòng địa danh ngày tháng ở góc phải trên; cuối trang: THƯ KÝ | CHỦ TỌA + Nơi nhận dưới)
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("BB"), showDate: false }, usableTwips);
      xml += pTitleBlock("BIÊN BẢN", "[Tên cuộc họp / hội nghị / hội thảo]");
      xml += pBody("Thời gian bắt đầu: ... giờ ..., ngày ... tháng ... năm ...");
      xml += pBody("Địa điểm: [Địa điểm tổ chức]");
      xml += pBody("Thành phần tham dự: [Liệt kê thành phần]");
      xml += pBody("Chủ trì (Chủ tọa): [Họ và tên, chức vụ]");
      xml += pBody("Thư ký (Người ghi biên bản): [Họ và tên, chức vụ]");
      xml += pBody("Nội dung (theo diễn biến cuộc họp / hội nghị / hội thảo):", { bold: true });
      xml += pBody("[Ghi nhận các nội dung chính, ý kiến thảo luận và kết luận cuộc họp...]");
      xml += pBody("Cuộc họp kết thúc vào ... giờ ..., ngày ... tháng ... năm ..../.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });

      const halfW = Math.round(usableTwips * 0.5);
      const secName = String(customOpts.secretaryName || "").trim() || "[Họ và tên Thư ký]";
      const chairName = (signerOverride && signerOverride.name) ? signerOverride.name : "[Họ và tên Chủ tọa]";
      const colLeft = buildSignerColumnXml("THƯ KÝ", secName, signerTitleSize, signerNameSize, 4);
      const colRight = buildSignerColumnXml("CHỦ TỌA", chairName, signerTitleSize, signerNameSize, 4);
      xml += buildFixedTableXml([halfW, usableTwips - halfW], `<w:tr>${buildCellXml(halfW, colLeft)}${buildCellXml(usableTwips - halfW, colRight)}</w:tr>`, {
        bordered: false,
        cellPadLRTwips: 30,
        cellPadTBTwips: 20
      });
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      const bbRecLines = typeof recipientsOverride === "string" && recipientsOverride.trim()
        ? recipientsOverride.split(/\r?\n/).map((s) => s.trim()).filter(Boolean)
        : ["- Thành phần tham dự;", "- Lưu: VT, Hồ sơ."];
      xml += buildRecipientsColumnXml(bbRecLines, recTitleSize, recItemSize);
      return xml;
    }

    if (code === "BM13") {
      // Giấy biên nhận hồ sơ
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("GBN") }, usableTwips);
      xml += pTitleBlock("GIẤY BIÊN NHẬN", "Hồ sơ [Tên hồ sơ]");
      xml += pBody("Họ và tên: [Họ và tên người tiếp nhận]");
      xml += pBody("Chức vụ, đơn vị công tác: [Chức vụ, phòng/đơn vị]");
      xml += pBody("Đã tiếp nhận hồ sơ của Ông (Bà): [Họ và tên người nộp] bao gồm:");
      xml += pBody("1. [Tên văn bản / tài liệu thứ nhất];");
      xml += pBody("2. [Tên văn bản / tài liệu thứ hai]./.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Giấy biên nhận", signerOverride || { title: "NGƯỜI TIẾP NHẬN", name: "[Họ và tên]" }, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM14") {
      // Giấy chứng nhận
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("GCN") }, usableTwips);
      xml += pTitleBlock("GIẤY CHỨNG NHẬN", "[Nội dung vắn tắt chứng nhận]");
      xml += pBody(`${info.agencyName || "Đơn vị"} chứng nhận: [Xác định cụ thể người, sự việc, vấn đề được chứng nhận...]/.`);
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Giấy chứng nhận", signerOverride, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM15") {
      // Phiếu chuyển
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("PC") }, usableTwips);
      xml += pTitleBlock("PHIẾU CHUYỂN", "[Về việc chuyển đơn / tài liệu...]");
      xml += pBody(`${info.agencyName || "Đơn vị"} có nhận được [đơn/thư/văn bản số... ngày... của... về việc...].`);
      xml += pBody("[Lý do chuyển xử lý...]");
      xml += pBody("Kính chuyển [Cơ quan / Phòng / Đơn vị nhận] xem xét, giải quyết./.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Phiếu chuyển", signerOverride, usableTwips, recipientsOverride);
      return xml;
    }

    if (code === "BM16") {
      // Phiếu gửi (kèm phần xác nhận Người nhận)
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: mkCode("PG") }, usableTwips);
      xml += pTitleBlock("PHIẾU GỬI", "[Nội dung tài liệu gửi kèm]");
      xml += pBody(`${info.agencyName || "Đơn vị"} gửi kèm theo phiếu này các văn bản, tài liệu sau:`);
      xml += pBody("1. [Tài liệu thứ nhất];");
      xml += pBody("2. [Tài liệu thứ hai].");
      xml += pBody(`Sau khi nhận được, đề nghị [Đơn vị nhận] gửi lại phiếu này cho ${info.agencyName || "Đơn vị"}./.`);
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      xml += buildSignatureTableXml(id, "Phiếu gửi", signerOverride, usableTwips, recipientsOverride);
      xml += buildParagraphXml("..., ngày ... tháng ... năm ...", { size: 12, italic: true, align: "left", spaceBeforePt: 10, spaceAfterPt: 2 });
      xml += buildParagraphXml("NGƯỜI NHẬN", { size: 12, bold: true, align: "left", spaceAfterPt: 2 });
      xml += buildParagraphXml("(Ký, ghi rõ họ tên)", { size: 11, italic: true, align: "left", spaceAfterPt: 12 });
      return xml;
    }

    if (code === "BM18") {
      // Thư công (không số ký hiệu, không đóng dấu)
      const letterTitle = String(customOpts.letterType || "THƯ CHÚC MỪNG").trim().toUpperCase();
      let xml = buildCustomHeaderTableXml(id, { ...customHdrBase, soText: "" }, usableTwips);
      xml += pTitleBlock(letterTitle, "[Trích yếu nội dung Thư công]");
      xml += pBody("[Lời chào trân trọng và nội dung Thư công...]/.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      const leftW = Math.round(usableTwips * 0.45);
      const rightW = usableTwips - leftW;
      const effT = (signerOverride && signerOverride.title) || info.signerTitle || "GIÁM ĐỐC";
      const effN = signerOverride && Object.prototype.hasOwnProperty.call(signerOverride, "name") ? signerOverride.name : (info.signerName || "[Họ và tên]");
      const rightCol = buildSignerColumnXml(effT, effN, signerTitleSize, signerNameSize, 4);
      xml += buildFixedTableXml([leftW, rightW], `<w:tr>${buildCellXml(leftW, buildParagraphXml("", { size: 6 }))}${buildCellXml(rightW, rightCol)}</w:tr>`, {
        bordered: false,
        cellPadLRTwips: 30,
        cellPadTBTwips: 20
      });
      return xml;
    }

    // =========================================================================
    // NHÓM 3: VĂN BẢN NỘI BỘ CẤP PHÒNG & ĐỒNG TRÌNH PHÊ DUYỆT D-OFFICE (BM19 -> BM23)
    // =========================================================================
    const parentCompanyName =
      (PCDT.getAgencyNameByLevelFromHierarchy && PCDT.getAgencyNameByLevelFromHierarchy("pcdt", 3)) ||
      "ĐƠN VỊ MẪU";

    // Lấy danh sách Phòng trình (mặc định Phòng A = ⭐ Phòng của tôi)
    const userProf = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : { defaultUnitId: "vp" };
    const defaultSlug = String(userProf.defaultUnitId || "vp").replace(/^dept_/i, "");
    const rawDepts = Array.isArray(customOpts.depts) && customOpts.depts.length > 0
      ? customOpts.depts
      : code === "BM21"
      ? [resolveDeptEntryForInternal(defaultSlug), resolveDeptEntryForInternal(defaultSlug === "vp" ? "kt" : "vp")]
      : code === "BM23"
      ? [
          resolveDeptEntryForInternal(defaultSlug),
          resolveDeptEntryForInternal(defaultSlug === "vp" ? "kt" : "vp"),
          resolveDeptEntryForInternal("tckt")
        ]
      : [resolveDeptEntryForInternal(defaultSlug)];

    const signBlanks = Math.max(4, Math.min(10, Number(customOpts.signBlanks) || 7)); // Tối thiểu 7 dòng đơn theo QĐ 739!
    const approvalBlanks = Math.max(4, Math.min(15, Number(customOpts.approvalBlanks) || 11)); // Tối thiểu 11 dòng đơn theo QĐ 739!

    if (code === "BM19") {
      // Văn bản nội bộ cấp Phòng gửi xin ý kiến (Số: .../<Mã phòng>, V/v ..., 7 dòng ký)
      const d0 = rawDepts[0];
      let xml = buildCustomHeaderTableXml(
        "pcdt",
        {
          parentAgency: parentCompanyName,
          agencyName: d0.name,
          soText: `Số: .../${d0.code}`,
          vvLine: "V/v [Trích yếu nội dung xin ý kiến các Phòng/Ban]"
        },
        usableTwips
      );
      xml += pBody("Kính gửi: [Các Phòng/Ban liên quan]", { bold: true, align: "center", firstLineCm: 0, spaceBeforePt: 8, spaceAfterPt: 6 });
      xml += pBody("[Nội dung đề nghị góp ý kiến...].");
      xml += pBody("Đề nghị các Phòng/Ban cho ý kiến bằng văn bản trước ngày ... tháng ... năm ..../.");
      xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
      const leftW = Math.round(usableTwips * 0.46);
      const rightW = usableTwips - leftW;
      const cL = buildRecipientsColumnXml(["- Như trên;", `- Lưu: ${d0.code}.`], recTitleSize, recItemSize);
      const cR = buildSignerColumnXml(d0.signerTitle, d0.signerName, signerTitleSize, signerNameSize, signBlanks);
      xml += buildFixedTableXml([leftW, rightW], `<w:tr>${buildCellXml(leftW, cL)}${buildCellXml(rightW, cR)}</w:tr>`, {
        bordered: false,
        cellPadLRTwips: 30,
        cellPadTBTwips: 20
      });
      return xml;
    }

    // BM20..BM23: Văn bản nội bộ Phòng/Ban trình Lãnh đạo phê duyệt D-Office
    // Tiêu đề & Số ký hiệu: CHỈ ghi tên & mã của Phòng soạn thảo (rawDepts[0])
    const heading = String(customOpts.docHeading || "TỜ TRÌNH").toUpperCase();
    const primaryDept = rawDepts[0];
    const agencyLabel = primaryDept.name;
    const primarySoCode = primaryDept.code;

    const defaultApprovers =
      Array.isArray(customOpts.approvers) && customOpts.approvers.length > 0
        ? customOpts.approvers
        : code === "BM22" || code === "BM23"
        ? [
            { role: "Phó Giám đốc", name: userProf.defaultApprovalName || "" },
            { role: "Giám đốc", name: "" }
          ]
        : [{ role: userProf.defaultApprovalRole || "Phó Giám đốc", name: userProf.defaultApprovalName || "" }];

    let xml = buildCustomHeaderTableXml(
      "pcdt",
      {
        parentAgency: parentCompanyName,
        agencyName: agencyLabel,
        soText: `Số: .../${primarySoCode}`
      },
      usableTwips
    );
    xml += pTitleBlock(heading, "Về việc [Trích yếu nội dung trình / báo cáo]");
    xml += pBody("Kính gửi: Giám đốc Đơn vị", { bold: true, align: "center", firstLineCm: 0, spaceBeforePt: 4, spaceAfterPt: 6 });
    xml += pBody("[Nội dung trình bày căn cứ, hiện trạng và phương án đề xuất...]");
    xml += pBody("Kính trình Lãnh đạo Công ty xem xét, phê duyệt./.");
    xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });

    const recLines = typeof recipientsOverride === "string" && recipientsOverride.trim()
      ? recipientsOverride.split(/\r?\n/).map((s) => s.trim()).filter(Boolean)
      : ["- Như trên;", `- Lưu: ${rawDepts.map((d) => d.code).join(", ")}.`];
    const hasSpecialist = Boolean(customOpts.specialist && customOpts.specialist.enabled);
    const specialistTitle = String((customOpts.specialist && customOpts.specialist.title) || "CHUYÊN VIÊN").trim().toUpperCase();
    const specialistName = String((customOpts.specialist && customOpts.specialist.name) || "").trim();

    const formatCoSignerTitle = (dept, isMultiDept) => {
      const rawTitle = String(dept.signerTitle || "TRƯỞNG PHÒNG").trim();
      if (!isMultiDept) return rawTitle;
      const dCode = String(dept.code || "").trim().toUpperCase();
      if (!dCode) return rawTitle;
      const lines = rawTitle.split(/\r?\n/);
      const last = lines[lines.length - 1].trim().toUpperCase();
      if (
        (last === "TRƯỞNG PHÒNG" || last === "PHÓ TRƯỞNG PHÒNG" || last === "TRƯỞNG BAN" || last === "PHÓ TRƯỞNG BAN") &&
        !rawTitle.toUpperCase().includes(dCode)
      ) {
        lines[lines.length - 1] = `${lines[lines.length - 1].trim()} ${dCode}`;
      }
      return lines.join("\n");
    };

    const buildDeptRowsXml = (deptList, isMultiDept) => {
      const rows = arrangeCoSigningRows(deptList);
      let rowsXml = "";
      rows.forEach((chunk, rowIdx) => {
        if (chunk.length === 1) {
          const leftW = Math.round(usableTwips * 0.5);
          const rightW = usableTwips - leftW;
          const d = chunk[0];
          const cL = buildParagraphXml("", { size: 6, spaceAfterPt: 0 });
          const cR = buildSignerColumnXml(formatCoSignerTitle(d, isMultiDept), d.signerName, signerTitleSize, signerNameSize, signBlanks);
          rowsXml += buildFixedTableXml([leftW, rightW], `<w:tr>${buildCellXml(leftW, cL)}${buildCellXml(rightW, cR)}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 25,
            cellPadTBTwips: 15
          });
        } else if (chunk.length === 2) {
          const w0 = Math.round(usableTwips * 0.5);
          const w1 = usableTwips - w0;
          const c0 = buildSignerColumnXml(formatCoSignerTitle(chunk[0], isMultiDept), chunk[0].signerName, signerTitleSize, signerNameSize, signBlanks);
          const c1 = buildSignerColumnXml(formatCoSignerTitle(chunk[1], isMultiDept), chunk[1].signerName, signerTitleSize, signerNameSize, signBlanks);
          rowsXml += buildFixedTableXml([w0, w1], `<w:tr>${buildCellXml(w0, c0)}${buildCellXml(w1, c1)}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 20,
            cellPadTBTwips: 15
          });
        } else {
          const w0 = Math.round(usableTwips / 3);
          const w1 = Math.round(usableTwips / 3);
          const w2 = usableTwips - w0 - w1;
          const c0 = buildSignerColumnXml(formatCoSignerTitle(chunk[0], isMultiDept), chunk[0].signerName, signerTitleSize, signerNameSize, signBlanks);
          const c1 = buildSignerColumnXml(formatCoSignerTitle(chunk[1], isMultiDept), chunk[1].signerName, signerTitleSize, signerNameSize, signBlanks);
          const c2 = buildSignerColumnXml(formatCoSignerTitle(chunk[2], isMultiDept), chunk[2].signerName, signerTitleSize, signerNameSize, signBlanks);
          rowsXml += buildFixedTableXml([w0, w1, w2], `<w:tr>${buildCellXml(w0, c0)}${buildCellXml(w1, c1)}${buildCellXml(w2, c2)}</w:tr>`, {
            bordered: false,
            cellPadLRTwips: 18,
            cellPadTBTwips: 15
          });
        }
        if (rowIdx < rows.length - 1) {
          rowsXml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
        }
      });
      return rowsXml;
    };

    const isMultiDept = rawDepts.length > 1;

    if (!hasSpecialist && rawDepts.length === 1) {
      // Trường hợp 1: Chỉ có 1 Trưởng/Phó phòng (không Chuyên viên) -> Nơi nhận nằm bên trái phòng, Ý kiến phê duyệt bên dưới
      const leftW = Math.round(usableTwips * 0.45);
      const rightW = usableTwips - leftW;
      const cL = buildRecipientsColumnXml(recLines, recTitleSize, recItemSize);
      const cR = buildSignerColumnXml(rawDepts[0].signerTitle, rawDepts[0].signerName, signerTitleSize, signerNameSize, signBlanks);
      xml += buildFixedTableXml([leftW, rightW], `<w:tr>${buildCellXml(leftW, cL)}${buildCellXml(rightW, cR)}</w:tr>`, {
        bordered: false,
        cellPadLRTwips: 25,
        cellPadTBTwips: 15
      });
      xml += buildMultiApprovalXml("pcdt", defaultApprovers, approvalBlanks);
    } else if (hasSpecialist) {
      // Trường hợp 2: Có Chuyên viên phòng soạn thảo -> Hàng 1: [CHUYÊN VIÊN | Phòng soạn thảo (phải)];
      // các phòng đồng trình (nếu có) ký bên dưới (3 phòng/hàng; 4 phòng -> 2+2); Nơi nhận đưa xuống cuối cùng bên trái sau Ý kiến phê duyệt
      const leftW = Math.round(usableTwips * 0.5);
      const rightW = usableTwips - leftW;
      const cSpec = buildSignerColumnXml(specialistTitle, specialistName, signerTitleSize, signerNameSize, signBlanks);
      const cLead = buildSignerColumnXml(formatCoSignerTitle(rawDepts[0], isMultiDept), rawDepts[0].signerName, signerTitleSize, signerNameSize, signBlanks);
      xml += buildFixedTableXml([leftW, rightW], `<w:tr>${buildCellXml(leftW, cSpec)}${buildCellXml(rightW, cLead)}</w:tr>`, {
        bordered: false,
        cellPadLRTwips: 25,
        cellPadTBTwips: 15
      });
      if (rawDepts.length > 1) {
        xml += buildParagraphXml("", { size: 6, spaceAfterPt: 4 });
        xml += buildDeptRowsXml(rawDepts.slice(1), true);
      }
      xml += buildMultiApprovalXml("pcdt", defaultApprovers, approvalBlanks);
      xml += buildRecipientsColumnXml(recLines, recTitleSize, recItemSize);
    } else {
      // Trường hợp 3: Không Chuyên viên, có 2+ phòng -> Phòng soạn thảo luôn bên phải, đồng trình bên trái (3/hàng; 4 -> 2+2);
      // Nơi nhận đưa xuống cuối cùng bên trái sau Ý kiến phê duyệt
      xml += buildDeptRowsXml(rawDepts, true);
      xml += buildMultiApprovalXml("pcdt", defaultApprovers, approvalBlanks);
      xml += buildRecipientsColumnXml(recLines, recTitleSize, recItemSize);
    }

    return xml;
  }

  async function insertOoxmlSmart(context, ooxml) {
    const body = context.document.body;
    body.load("text");
    await context.sync();
    const isBlank = !String(body.text || "").trim();
    if (isBlank) {
      body.insertOoxml(ooxml, Word.InsertLocation.replace);
    } else {
      const sel = context.document.getSelection();
      sel.insertOoxml(ooxml, Word.InsertLocation.after);
    }
  }

  async function insertQd739Template(templateCode, customOpts = {}) {
    try {
      await Word.run(async (context) => {
        const id = customOpts.profileId || PCDT.getActiveProfileId();
        const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(id) : null;
        const defaults = {
          fontSize: (std && std.bodySize) || 13,
          indent: (std && std.indentCm) || 1.27,
          spaceBeforeAfter: (std && std.spaceBeforeAfter) || 6,
          lineSpacing: (std && std.lineSpacing) || 1.15,
          marginTop: (std && std.marginTop) || 20,
          marginBottom: (std && std.marginBottom) || 20,
          marginLeft: (std && std.marginLeft) || 30,
          marginRight: (std && std.marginRight) || 15,
          docTypeTitleSize: (std && std.docTypeTitleSize) || 14
        };

        if (PCDT.mmToPt) {
          const sec = context.document.sections.getFirst();
          sec.pageSetup.pageWidth = PCDT.mmToPt(210);
          sec.pageSetup.pageHeight = PCDT.mmToPt(297);
          sec.pageSetup.topMargin = PCDT.mmToPt(defaults.marginTop);
          sec.pageSetup.bottomMargin = PCDT.mmToPt(defaults.marginBottom);
          sec.pageSetup.leftMargin = PCDT.mmToPt(defaults.marginLeft);
          sec.pageSetup.rightMargin = PCDT.mmToPt(defaults.marginRight);
        }

        const usableMm = 210 - defaults.marginLeft - defaults.marginRight;
        const usableTwips = Math.round(usableMm * 56.6929);

        const bodyXml = buildQd739BodyXml(templateCode, customOpts, defaults, usableTwips);
        const ooxml = wrapFlatOpcOoxml(bodyXml);
        await insertOoxmlSmart(context, ooxml);
        await context.sync();
        const meta = QD739_TEMPLATES.find((t) => t.code === String(templateCode || "").toUpperCase());
        PCDT.setStatus(`✅ Đã chèn mẫu "${meta ? meta.title : templateCode}" chuẩn QĐ 739/EVN!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi chèn mẫu văn bản QĐ 739: " + err.message);
    }
  }

  PCDT.getDocCodeByType = getDocCodeByType;
  PCDT.buildParagraphXml = buildParagraphXml;
  PCDT.buildCenteredRuleXml = buildCenteredRuleXml;
  PCDT.buildFixedTableXml = buildFixedTableXml;
  PCDT.buildCellXml = buildCellXml;
  PCDT.insertOoxmlSmart = insertOoxmlSmart;
  PCDT.QD739_TEMPLATES = QD739_TEMPLATES;
  PCDT.arrangeCoSigningRows = arrangeCoSigningRows;
  PCDT.resolveDeptEntryForInternal = resolveDeptEntryForInternal;
  PCDT.buildQd739BodyXml = buildQd739BodyXml;
  PCDT.insertQd739Template = insertQd739Template;
  PCDT.splitBalancedAgencyLines = splitBalancedAgencyLines;
  PCDT.formatAgencyNameLines = formatAgencyNameLines;
  PCDT.buildHeaderTableXml = buildHeaderTableXml;
  PCDT.buildSignatureTableXml = buildSignatureTableXml;
  PCDT.buildLeadershipApprovalXml = buildLeadershipApprovalXml;
  PCDT.buildMultiApprovalXml = buildMultiApprovalXml;
  PCDT.buildUrgencyStampXml = buildUrgencyStampXml;
  PCDT.buildFullDocumentBodyXml = buildFullDocumentBodyXml;
  PCDT.wrapFlatOpcOoxml = wrapFlatOpcOoxml;
  PCDT.insertHeaderBlock = insertHeaderBlock;
  PCDT.insertThreeFoundationalCanCu = insertThreeFoundationalCanCu;
  PCDT.insertSignatureAndRecipientBlock = insertSignatureAndRecipientBlock;
  PCDT.insertLeadershipApprovalBlock = insertLeadershipApprovalBlock;
  PCDT.insertMultiLeadershipApprovalBlocks = insertMultiLeadershipApprovalBlocks;
  PCDT.insertDocumentTemplate = insertDocumentTemplate;
  PCDT.insertUrgencyOrSecurityMark = insertUrgencyOrSecurityMark;
  PCDT.insertDocTypeTitleBlock = insertDocTypeTitleBlock;
  PCDT.insertOrientationBreak = insertOrientationBreak;
})(window.PCDT);
