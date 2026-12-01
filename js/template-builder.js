window.PCDT = window.PCDT || {};

(function (PCDT) {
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

    if (profileId === "dang") {
      const map = {
        "Nghị quyết": "NQ/ĐU",
        "Quyết định": "QĐ/ĐU",
        "Kế hoạch": "KH/ĐU",
        "Báo cáo": "BC/ĐU",
        "Thông báo": "TB/ĐU",
        "Tờ trình": "TTr/ĐU",
        "Công văn": "CV/ĐU",
        "Biên bản": "BB/ĐU"
      };
      return `Số: ...-${map[docType] || suffix}`;
    }

    if (profileId === "doan") {
      const map = {
        "Nghị quyết": "NQ/ĐTN",
        "Quyết định": "QĐ/ĐTN",
        "Kế hoạch": "KH/ĐTN",
        "Báo cáo": "BC/ĐTN",
        "Thông báo": "TB/ĐTN",
        "Tờ trình": "TTr/ĐTN",
        "Công văn": "CV/ĐTN",
        "Biên bản": "BB/ĐTN"
      };
      return `Số: ...-${map[docType] || suffix}`;
    }

    // PCĐT & Công đoàn (chuẩn NĐ 30)
    const baseOrg = decSuffix.includes("-") ? decSuffix.split("-").slice(1).join("-") : suffix;
    const mapNd30 = {
      "Quyết định": decSuffix,
      "Công văn": suffix,
      "Tờ trình": `TTr-${baseOrg}`,
      "Báo cáo": `BC-${baseOrg}`,
      "Thông báo": `TB-${baseOrg}`,
      "Kế hoạch": `KH-${baseOrg}`,
      "Biên bản": `BB-${baseOrg}`,
      "Nghị quyết": `NQ-${baseOrg}`,
      "Quy định / Quy chế": `QĐ-${baseOrg}`
    };
    return `Số: .../${mapNd30[docType] || suffix}`;
  }

  function styleCellParagraphs(cell, opts) {
    const p = cell.body.paragraphs.getFirst();
    p.font.name = "Times New Roman";
    p.font.size = opts.size || 13;
    p.font.bold = Boolean(opts.bold);
    p.font.italic = Boolean(opts.italic);
    p.font.color = "#000000";
    p.alignment = opts.align || Word.Alignment.centered;
    p.spaceBefore = 0;
    p.spaceAfter = opts.spaceAfter !== undefined ? opts.spaceAfter : 3;
    p.leftIndent = 0;
    p.firstLineIndent = 0;
    return p;
  }

  function clearTableBorders(table) {
    try {
      const borderLocs = [
        Word.BorderLocation.top,
        Word.BorderLocation.bottom,
        Word.BorderLocation.left,
        Word.BorderLocation.right,
        Word.BorderLocation.insideHorizontal,
        Word.BorderLocation.insideVertical
      ];
      borderLocs.forEach((loc) => {
        const b = table.getBorder(loc);
        b.type = Word.BorderType.none;
      });
    } catch (_e) {}
  }

  async function insertHeaderBlock(profileId, docType = "Công văn", targetContext = null) {
    const run = async (context) => {
      const id = profileId || PCDT.getActiveProfileId();
      const def = PCDT.getProfileDefinition(id);
      const info = PCDT.getProfileUserInfo(id);
      const { day, month, year } = getTodayFormattedParts();
      const soText = getDocCodeByType(id, info, docType);
      const dateLine = `${info.location || "Đồng Tháp"}, ngày ${day} tháng ${month} năm ${year}`;
      const isDangOrDoan = id === "dang" || id === "doan";

      const range = targetContext ? context.document.body.getRange(Word.RangeLocation.end) : context.document.getSelection();
      const table = range.insertTable(2, 2, Word.InsertLocation.after, [
        ["", ""],
        ["", ""]
      ]);
      clearTableBorders(table);
      table.alignment = Word.Alignment.centered;

      // Ô [0,0]: Cơ quan chủ quản + Cơ quan ban hành + gạch/dấu *
      const c00 = table.getCell(0, 0);
      const pParent = styleCellParagraphs(c00, { size: isDangOrDoan ? 13 : 12, bold: false, align: Word.Alignment.centered, spaceAfter: 1 });
      pParent.insertText((info.parentAgency || "").toUpperCase(), Word.InsertLocation.replace);

      const pAgency = c00.body.insertParagraph((info.agencyName || "").toUpperCase(), Word.InsertLocation.end);
      pAgency.font.name = "Times New Roman";
      pAgency.font.size = isDangOrDoan ? 13 : 12;
      pAgency.font.bold = true;
      pAgency.font.color = "#000000";
      pAgency.alignment = Word.Alignment.centered;
      pAgency.spaceBefore = 0;
      pAgency.spaceAfter = 2;

      const sepText = def.hasStarSeparator ? "*" : "___________";
      const pSepL = c00.body.insertParagraph(sepText, Word.InsertLocation.end);
      pSepL.font.name = "Times New Roman";
      pSepL.font.size = def.hasStarSeparator ? 14 : 11;
      pSepL.font.bold = def.hasStarSeparator;
      pSepL.alignment = Word.Alignment.centered;
      pSepL.spaceBefore = 0;
      pSepL.spaceAfter = 2;

      // Ô [0,1]: Quốc hiệu / Tiêu ngữ hoặc Tiêu đề Đảng / Đoàn
      const c01 = table.getCell(0, 1);
      const pMotto = styleCellParagraphs(c01, { size: isDangOrDoan ? 14 : 12, bold: true, align: Word.Alignment.centered, spaceAfter: 2 });
      pMotto.insertText(def.mottoTop, Word.InsertLocation.replace);

      if (def.mottoSub) {
        const pSub = c01.body.insertParagraph(def.mottoSub, Word.InsertLocation.end);
        pSub.font.name = "Times New Roman";
        pSub.font.size = 13;
        pSub.font.bold = true;
        pSub.alignment = Word.Alignment.centered;
        pSub.spaceBefore = 0;
        pSub.spaceAfter = 1;

        const pSepR = c01.body.insertParagraph("__________________", Word.InsertLocation.end);
        pSepR.font.name = "Times New Roman";
        pSepR.font.size = 11;
        pSepR.alignment = Word.Alignment.centered;
        pSepR.spaceBefore = 0;
        pSepR.spaceAfter = 2;
      }

      // Ô [1,0]: Số, ký hiệu (+ V/v nếu là Công văn)
      const c10 = table.getCell(1, 0);
      const pSo = styleCellParagraphs(c10, { size: 13, bold: false, align: Word.Alignment.centered, spaceAfter: 2 });
      pSo.insertText(soText, Word.InsertLocation.replace);
      if (docType === "Công văn") {
        const pVv = c10.body.insertParagraph("V/v ...", Word.InsertLocation.end);
        pVv.font.name = "Times New Roman";
        pVv.font.size = 12;
        pVv.font.italic = isDangOrDoan;
        pVv.alignment = Word.Alignment.left;
        pVv.spaceBefore = 2;
        pVv.spaceAfter = 0;
      }

      // Ô [1,1]: Địa danh, ngày tháng năm
      const c11 = table.getCell(1, 1);
      const pDate = styleCellParagraphs(c11, { size: 13, italic: true, align: Word.Alignment.centered, spaceAfter: 2 });
      pDate.insertText(dateLine, Word.InsertLocation.replace);

      if (!targetContext) {
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn khối Quốc hiệu & Cơ quan (${def.shortName}).`);
      }
    };

    if (targetContext) {
      await run(targetContext);
    } else {
      try {
        await Word.run(run);
      } catch (err) {
        PCDT.setStatus("Lỗi khi chèn khối Quốc hiệu & Cơ quan: " + err.message);
      }
    }
  }

  async function insertThreeFoundationalCanCu(targetContext = null) {
    const run = async (context) => {
      const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13, indent: 1.0, spaceBeforeAfter: 6, lineSpacing: 1.15 };
      const indentPt = PCDT.cmToPt ? PCDT.cmToPt(defaults.indent || 1.0) : 28.35;
      const lineSpacingPt = Math.round(12 * (defaults.lineSpacing || 1.15) * 10) / 10;

      let anchor = targetContext ? context.document.body.getRange(Word.RangeLocation.end) : context.document.getSelection();
      for (const line of PCDT.STANDARD_THREE_CAN_CU_PCDT) {
        const p = anchor.insertParagraph(line, Word.InsertLocation.after);
        p.font.name = "Times New Roman";
        p.font.size = defaults.fontSize || 13;
        p.font.italic = true;
        p.font.bold = false;
        p.font.color = "#000000";
        p.alignment = Word.Alignment.justified;
        p.leftIndent = 0;
        p.firstLineIndent = indentPt;
        p.spaceBefore = defaults.spaceBeforeAfter || 6;
        p.spaceAfter = defaults.spaceBeforeAfter || 6;
        p.lineSpacing = lineSpacingPt;
        anchor = p.getRange();
      }
      if (!targetContext) {
        await context.sync();
        PCDT.setStatus("✅ Đã chèn đủ 3 căn cứ bắt buộc của Quyết định theo Công văn 9975/PCĐT-VP.");
      }
    };

    if (targetContext) {
      await run(targetContext);
    } else {
      try {
        await Word.run(run);
      } catch (err) {
        PCDT.setStatus("Lỗi khi chèn 3 căn cứ Quyết định: " + err.message);
      }
    }
  }

  async function insertSignatureAndRecipientBlock(profileId, docType = "Công văn", targetContext = null) {
    const run = async (context) => {
      const id = profileId || PCDT.getActiveProfileId();
      const def = PCDT.getProfileDefinition(id);
      const info = PCDT.getProfileUserInfo(id);
      const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13 };
      const bodySize = defaults.fontSize || 13;

      const range = targetContext ? context.document.body.getRange(Word.RangeLocation.end) : context.document.getSelection();
      const table = range.insertTable(1, 2, Word.InsertLocation.after, [["", ""]]);
      clearTableBorders(table);
      table.alignment = Word.Alignment.centered;

      // Cột trái: Nơi nhận
      const cLeft = table.getCell(0, 0);
      const pRecTitle = styleCellParagraphs(cLeft, { size: 12, bold: true, italic: true, align: Word.Alignment.left, spaceAfter: 2 });
      pRecTitle.insertText("Nơi nhận:", Word.InsertLocation.replace);

      const recLines = (info.recipients || "- Như trên;\n- Lưu: VT.")
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
      if (docType === "Quyết định" && !recLines.some((l) => /Như\s+Điều/i.test(l))) {
        recLines.unshift("- Như Điều 3;");
      }
      recLines.forEach((line) => {
        const pr = cLeft.body.insertParagraph(line, Word.InsertLocation.end);
        pr.font.name = "Times New Roman";
        pr.font.size = 11;
        pr.font.bold = false;
        pr.font.italic = false;
        pr.alignment = Word.Alignment.left;
        pr.spaceBefore = 0;
        pr.spaceAfter = 1;
      });

      // Cột phải: Quyền hạn, Chức vụ & Họ tên người ký
      const cRight = table.getCell(0, 1);
      const titleLines = (info.signerTitle || "GIÁM ĐỐC")
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
      const pFirstTitle = styleCellParagraphs(cRight, { size: bodySize, bold: true, align: Word.Alignment.centered, spaceAfter: 2 });
      pFirstTitle.insertText((titleLines[0] || "GIÁM ĐỐC").toUpperCase(), Word.InsertLocation.replace);

      for (let i = 1; i < titleLines.length; i++) {
        const pt = cRight.body.insertParagraph(titleLines[i].toUpperCase(), Word.InsertLocation.end);
        pt.font.name = "Times New Roman";
        pt.font.size = bodySize;
        pt.font.bold = true;
        pt.alignment = Word.Alignment.centered;
        pt.spaceBefore = 0;
        pt.spaceAfter = 2;
      }

      // Chừa 4 dòng trống cho chữ ký & dấu
      for (let k = 0; k < 4; k++) {
        const pBlank = cRight.body.insertParagraph("", Word.InsertLocation.end);
        pBlank.font.name = "Times New Roman";
        pBlank.font.size = bodySize;
        pBlank.spaceBefore = 0;
        pBlank.spaceAfter = 2;
      }

      const pName = cRight.body.insertParagraph(info.signerName || "[Họ và tên người ký]", Word.InsertLocation.end);
      pName.font.name = "Times New Roman";
      pName.font.size = bodySize;
      pName.font.bold = true;
      pName.alignment = Word.Alignment.centered;
      pName.spaceBefore = 0;
      pName.spaceAfter = 0;

      if (!targetContext) {
        await context.sync();
        PCDT.setStatus(`✅ Đã chèn bảng Nơi nhận & Khối chữ ký (${def.shortName}).`);
      }
    };

    if (targetContext) {
      await run(targetContext);
    } else {
      try {
        await Word.run(run);
      } catch (err) {
        PCDT.setStatus("Lỗi khi chèn bảng Nơi nhận & Chữ ký: " + err.message);
      }
    }
  }

  async function insertDocumentTemplate(profileId, docType = "Công văn") {
    try {
      await Word.run(async (context) => {
        const id = profileId || PCDT.getActiveProfileId();
        const def = PCDT.getProfileDefinition(id);
        const info = PCDT.getProfileUserInfo(id);
        const defaults = PCDT.getND30Defaults ? PCDT.getND30Defaults() : { fontSize: 13, indent: 1.0, spaceBeforeAfter: 6, lineSpacing: 1.15, marginTop: 20, marginBottom: 20, marginLeft: 30, marginRight: 15 };
        const bodySize = defaults.fontSize || 13;
        const indentPt = PCDT.cmToPt ? PCDT.cmToPt(defaults.indent || 1.0) : 28.35;
        const lineSpacingPt = Math.round(12 * (defaults.lineSpacing || 1.15) * 10) / 10;

        const body = context.document.body;
        const addPara = (text, opts = {}) => {
          const p = body.insertParagraph(text, Word.InsertLocation.end);
          p.font.name = "Times New Roman";
          p.font.size = opts.size || bodySize;
          p.font.bold = Boolean(opts.bold);
          p.font.italic = Boolean(opts.italic);
          p.font.color = "#000000";
          p.alignment = opts.align || Word.Alignment.justified;
          p.leftIndent = 0;
          p.firstLineIndent = opts.indent !== undefined ? opts.indent : indentPt;
          p.spaceBefore = opts.spaceBefore !== undefined ? opts.spaceBefore : (defaults.spaceBeforeAfter || 6);
          p.spaceAfter = opts.spaceAfter !== undefined ? opts.spaceAfter : (defaults.spaceBeforeAfter || 6);
          p.lineSpacing = lineSpacingPt;
          return p;
        };

        // 1. Thiết lập khổ giấy A4 & lề mặc định
        if (Office.context.requirements.isSetSupported("WordApi", "1.5")) {
          const sec = context.document.sections.getFirst();
          sec.pageSetup.pageWidth = PCDT.mmToPt(210);
          sec.pageSetup.pageHeight = PCDT.mmToPt(297);
          sec.pageSetup.topMargin = PCDT.mmToPt(defaults.marginTop || 20);
          sec.pageSetup.bottomMargin = PCDT.mmToPt(defaults.marginBottom || 20);
          sec.pageSetup.leftMargin = PCDT.mmToPt(defaults.marginLeft || 30);
          sec.pageSetup.rightMargin = PCDT.mmToPt(defaults.marginRight || 15);
        }

        // 2. Chèn khối Quốc hiệu & Cơ quan
        await insertHeaderBlock(id, docType, context);

        // 3. Tên loại & Trích yếu + nội dung khung theo từng loại văn bản
        if (docType === "Công văn") {
          addPara("Kính gửi: ...", { align: Word.Alignment.centered, indent: 0, spaceBefore: 10, spaceAfter: 10 });
          addPara("[Nội dung công văn...]");
          addPara("Trân trọng./.");
        } else {
          addPara(docType.toUpperCase(), { size: 14, bold: true, align: Word.Alignment.centered, indent: 0, spaceBefore: 10, spaceAfter: 2 });
          addPara("Về việc ...", { size: bodySize, bold: true, align: Word.Alignment.centered, indent: 0, spaceBefore: 0, spaceAfter: 2 });
          addPara("__________________", { size: 11, align: Word.Alignment.centered, indent: 0, spaceBefore: 0, spaceAfter: 8 });

          if (docType === "Quyết định") {
            const authLines = (info.authorityTitle || "GIÁM ĐỐC\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP").split(/\r?\n/);
            authLines.forEach((al) => {
              addPara(al.trim().toUpperCase(), { size: 14, bold: true, align: Word.Alignment.centered, indent: 0, spaceBefore: 2, spaceAfter: 2 });
            });
            if (id === "pcdt") {
              await insertThreeFoundationalCanCu(context);
            } else {
              addPara("Căn cứ Điều lệ và quy định hiện hành;", { italic: true });
            }
            addPara("Căn cứ ...;", { italic: true });
            addPara("Theo đề nghị của ...", { italic: true });
            addPara("QUYẾT ĐỊNH:", { size: 14, bold: true, align: Word.Alignment.centered, indent: 0, spaceBefore: 8, spaceAfter: 6 });
            addPara("Điều 1. [Nội dung quyết định...]");
            addPara("Điều 2. Quyết định này có hiệu lực kể từ ngày ký.");
            addPara("Điều 3. Các Trưởng phòng, ban và đơn vị liên quan chịu trách nhiệm thi hành Quyết định này./.");
          } else if (docType === "Tờ trình") {
            addPara("Kính gửi: ...", { align: Word.Alignment.centered, indent: 0, spaceBefore: 6, spaceAfter: 8 });
            addPara("Căn cứ ...;");
            addPara("1. Sự cần thiết và cơ sở đề xuất: ...");
            addPara("2. Nội dung đề xuất: ...");
            addPara("Kính trình [Cấp có thẩm quyền] xem xét, phê duyệt./.");
          } else if (docType === "Báo cáo") {
            addPara("Kính gửi: ...", { align: Word.Alignment.centered, indent: 0, spaceBefore: 6, spaceAfter: 8 });
            addPara("I. KẾT QUẢ THỰC HIỆN", { bold: true });
            addPara("...");
            addPara("II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN", { bold: true });
            addPara("...");
            addPara("III. PHƯƠNG HƯỚNG, NHIỆM VỤ VÀ KIẾN NGHỊ", { bold: true });
            addPara("Trên đây là báo cáo của đơn vị, kính trình [Cấp trên] xem xét, chỉ đạo./.");
          } else if (docType === "Kế hoạch") {
            addPara("I. MỤC ĐÍCH, YÊU CẦU", { bold: true });
            addPara("...");
            addPara("II. NỘI DUNG, NHIỆM VỤ TRỌNG TÂM", { bold: true });
            addPara("...");
            addPara("III. TỔ CHỨC THỰC HIỆN", { bold: true });
            addPara("Các đơn vị nghiêm túc triển khai thực hiện kế hoạch này./.");
          } else if (docType === "Nghị quyết") {
            addPara("Căn cứ ...;", { italic: true });
            addPara("QUYẾT NGHỊ:", { size: 14, bold: true, align: Word.Alignment.centered, indent: 0, spaceBefore: 8, spaceAfter: 6 });
            addPara("1. ...");
            addPara("2. Tổ chức thực hiện: .../.");
          } else {
            addPara("[Nội dung văn bản...]/.");
          }
        }

        // 4. Chèn bảng Nơi nhận & Chữ ký
        await insertSignatureAndRecipientBlock(id, docType, context);

        await context.sync();
        PCDT.setStatus(`✅ Đã sinh khung mẫu "${docType}" (${def.shortName}) chuẩn thể thức!`);
      });
    } catch (err) {
      PCDT.setStatus("Lỗi khi sinh khung mẫu văn bản: " + err.message);
    }
  }

  PCDT.insertHeaderBlock = insertHeaderBlock;
  PCDT.insertThreeFoundationalCanCu = insertThreeFoundationalCanCu;
  PCDT.insertSignatureAndRecipientBlock = insertSignatureAndRecipientBlock;
  PCDT.insertDocumentTemplate = insertDocumentTemplate;
})(window.PCDT);
