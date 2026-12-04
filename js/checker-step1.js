window.PCDT = window.PCDT || {};

(function (PCDT) {
  // BƯỚC 1: KIỂM TRA KỸ THUẬT & THỂ THỨC CỨNG (100% CỤC BỘ, KHÔNG GỌI AI)
  async function runStep1TechnicalAndHardRules(docType, profileId = "pcdt") {
    const activeProfile = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    return await Word.run(async (context) => {
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      const sections = context.document.sections;

      paragraphs.load("items/text, items/font/name, items/font/size");

      const supportsPageSetup = Office.context.requirements.isSetSupported("WordApi", "1.5");
      if (supportsPageSetup) {
        sections.load("items/pageSetup/topMargin, items/pageSetup/bottomMargin, items/pageSetup/leftMargin, items/pageSetup/rightMargin");
      }

      await context.sync();

      const fullText = paragraphs.items
        .map((p) => (p.text || "").replace(/[\v\u000b\r]/g, "\n").trim())
        .filter((l) => l.length > 0)
        .join("\n");

      const issues = [];

      const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(activeProfile) : null;
      const targetFont = (std && std.fontName) || "Times New Roman";
      const targetBodySize = (std && Number(std.bodySize)) || 13;
      const expRightMin = std && Number(std.marginRight) >= 20 ? 19.5 : 15;
      const expRightMax = std && Number(std.marginRight) >= 20 ? 25 : 20;
      const stdShort = (std && std.shortName) || "NĐ 30";

      // 1. Căn lề trang theo Quy chuẩn khối đang áp dụng
      if (supportsPageSetup) {
        sections.items.forEach((sec, idx) => {
          const ps = sec.pageSetup;
          const top = PCDT.ptToMm(ps.topMargin);
          const bottom = PCDT.ptToMm(ps.bottomMargin);
          const left = PCDT.ptToMm(ps.leftMargin);
          const right = PCDT.ptToMm(ps.rightMargin);

          const marginErrors = [];
          if (top < 19.5 || top > 25.5) marginErrors.push(`Lề trên ${top}mm (chuẩn ${std ? std.marginTop : 20}–25mm)`);
          if (bottom < 19.5 || bottom > 25.5) marginErrors.push(`Lề dưới ${bottom}mm (chuẩn ${std ? std.marginBottom : 20}–25mm)`);
          if (left < 29.5 || left > 35.5) marginErrors.push(`Lề trái ${left}mm (chuẩn ${std ? std.marginLeft : 30}–35mm)`);
          if (right < expRightMin || right > expRightMax) {
            marginErrors.push(`Lề phải ${right}mm (chuẩn ${std ? std.marginRight : 15}mm theo ${stdShort})`);
          }

          if (marginErrors.length > 0) {
            issues.push({
              category: "Kỹ thuật",
              checkType: "margin",
              sectionIndex: idx,
              quote: "",
              issue: `Phần (Section) ${idx + 1} sai căn lề (${stdShort}): ${marginErrors.join("; ")}.`,
              suggestion: `Bấm 'Căn lề A4' hoặc chuẩn hóa theo ${stdShort} (${std ? `${std.marginTop}-${std.marginBottom}-${std.marginLeft}-${std.marginRight}mm` : "20-20-30-15mm"}).`,
              replacement: ""
            });
          }
        });
      }

      // 2. Phông chữ, cỡ chữ & ký tự Markdown/Chatbot sót lại
      paragraphs.items.forEach((p, idx) => {
        const text = (p.text || "").replace(/[\v\u000b\r]/g, " ").trim();
        if (!text) return;

        if (p.font.name && p.font.name !== targetFont) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "font",
            quote: text.slice(0, 60),
            issue: `Đoạn ${idx + 1} đang dùng font "${p.font.name}" thay vì "${targetFont}".`,
            suggestion: `Chuyển sang font ${targetFont}.`,
            replacement: ""
          });
        }

        const minBody = activeProfile === "dang" || activeProfile === "doan" ? targetBodySize - 0.5 : 12.5;
        const maxBody = Math.max(14, targetBodySize);
        if (p.font.size && (p.font.size < minBody || p.font.size > maxBody) && text.length > 40) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "fontSize",
            quote: text.slice(0, 60),
            issue: `Đoạn nội dung ${idx + 1} có cỡ chữ ${p.font.size}pt (chuẩn ${stdShort} là ${targetBodySize}pt).`,
            suggestion: `Chỉnh cỡ chữ nội dung về ${targetBodySize}pt theo ${stdShort}.`,
            replacement: ""
          });
        }

        if (/^\s*•\s+/.test(text)) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: text.slice(0, 60),
            issue: "Dùng dấu chấm tròn (•) kiểu liệt kê chatbot/web thay cho ký hiệu liệt kê NĐ 30.",
            suggestion: "Thay bằng gạch đầu dòng (-), khoản (1., 2.) hoặc điểm (a), b)) theo NĐ 30.",
            replacement: ""
          });
        }

        if (/^-{3,}$/.test(text)) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: text,
            issue: "Còn sót đường kẻ ngang Markdown (---) trong văn bản Word.",
            suggestion: "Xóa ký tự '---' và dùng đường kẻ chuẩn của Word nếu cần phân cách.",
            replacement: ""
          });
        }
      });

      // 3. Quy tắc cứng D-Office EVN & 5 mục kiểm tra Thể thức từ danh mục CSV (4 khối)
      if (PCDT.loadOrgCatalog) {
        await PCDT.loadOrgCatalog(true);
      }

      if (activeProfile === "pcdt" && !fullText.includes("./.")) {
        issues.push({
          category: "Kỹ thuật",
          checkType: "missingEnd",
          quote: "",
          issue: "Thiếu ký hiệu kết thúc nội dung './.' (bắt buộc để hệ thống D-Office chèn chữ ký tắt).",
          suggestion: "Thêm ký hiệu './.' vào cuối dòng kết thúc phần nội dung văn bản.",
          replacement: ""
        });
      }

      // Chạy đủ 5 mục kiểm tra chuẩn từ danh-muc-don-vi.csv & danh-muc-loai-van-ban.csv
      const catalogIssues = runCatalogFormatChecks(fullText, docType, activeProfile);
      issues.push(...catalogIssues);

      // Bắt lỗi viết tắt viện dẫn văn bản (CV1041, TB134, VB294...)
      const badCitationMatches = fullText.match(/\b(CV|TB|VB)\s*\d+\b/g);
      if (badCitationMatches) {
        const uniqueMatches = [...new Set(badCitationMatches)];
        uniqueMatches.forEach((m) => {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: m,
            issue: `Viết tắt viện dẫn văn bản "${m}" sai quy định (CV 9975/PCĐT-VP).`,
            suggestion: "Ghi đầy đủ tên loại và số, ký hiệu (ví dụ: Công văn số 1041/EVNSPC-VTCNTT).",
            replacement: ""
          });
        });
      }

      // Bổ sung từ NĐ 30 (chỉ áp dụng cho khối hành chính PCĐT / Công đoàn): Trích yếu Công văn không lồng "thông báo"/"báo cáo"
      if (docType === "Công văn" && (activeProfile === "pcdt" || activeProfile === "congdoan")) {
        const badSubject = fullText.match(/V\/v\s+(thông báo|báo cáo)[^\r\n]{0,50}/i);
        if (badSubject) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: badSubject[0].slice(0, 80),
            issue: "Trích yếu Công văn có chứa từ 'thông báo' hoặc 'báo cáo' (sai theo CV 9975/PCĐT-VP).",
            suggestion: "Bỏ từ 'thông báo'/'báo cáo' trong trích yếu Công văn, hoặc chuyển sang mẫu văn bản có tên loại THÔNG BÁO / BÁO CÁO.",
            replacement: ""
          });
        }
      }

      // Bổ sung từ NĐ 30: Trong Quyết định, mẫu 1.2/1.3 dùng "Theo đề nghị của..." chứ không dùng "Xét đề nghị của..."
      if (docType === "Quyết định") {
        const xetDeNghi = fullText.match(/^Xét đề nghị của[^\r\n]{0,60}/im);
        if (xetDeNghi) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: xetDeNghi[0].slice(0, 70),
            issue: "Dùng 'Xét đề nghị của...' trong phần căn cứ Quyết định (theo mẫu 1.2/1.3 NĐ 30 chuẩn là 'Theo đề nghị của...').",
            suggestion: "Đổi thành 'Theo đề nghị của ...' và kết thúc bằng dấu chấm (.).",
            replacement: ""
          });
        }

        // Kiểm tra phần viện dẫn pháp lý theo Công văn 9975/PCĐT-VP (Mục II.2.b) — chỉ áp dụng cho khối PCĐT
        if (activeProfile === "pcdt") {
        const dieu1Boundary = fullText.search(/^[ \t]*Điều\s+1\b/im);
        const preambleText = dieu1Boundary > 0 ? fullText.slice(0, dieu1Boundary) : fullText.slice(0, 5000);
        const firstCanCuMatch = preambleText.match(/^[ \t]*Căn cứ[^\r\n]{0,65}/im);
        const fallbackQuote = firstCanCuMatch
          ? firstCanCuMatch[0].trim().slice(0, 70)
          : (preambleText.match(/^[ \t]*QUYẾT ĐỊNH[^\r\n]{0,55}/im)?.[0]?.trim().slice(0, 70) || "");

        const evnSpcSpaceMatch = preambleText.match(/[^\r\n]{0,25}EVN\s+SPC[^\r\n]{0,25}/i);
        if (evnSpcSpaceMatch) {
          const badSpc = evnSpcSpaceMatch[0].trim();
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: badSpc.slice(0, 70),
            issue: "Viết thừa khoảng trắng trong ký hiệu 'EVN SPC' ở phần căn cứ.",
            suggestion: "Viết liền 'EVNSPC' (ví dụ: 1677/QĐ-EVNSPC, 1824/QĐ-EVNSPC).",
            replacement: badSpc.replace(/EVN\s+SPC/gi, "EVNSPC")
          });
        }

        const foundationalBases = [
          {
            key: "235/QĐ-EVN",
            regex: /235\s*\/\s*Q[ĐÐ]-EVN\b/i,
            label: "Căn cứ 1: Quyết định số 235/QĐ-EVN ngày 14 tháng 4 năm 2010 của EVN"
          },
          {
            key: "201/QĐ-HĐTV",
            regex: /201\s*\/\s*Q[ĐÐ]-HĐTV\b/i,
            label: "Căn cứ 2: Quyết định số 201/QĐ-HĐTV ngày 05 tháng 8 năm 2025 của HĐTV EVNSPC"
          },
          {
            key: "1677/QĐ-EVNSPC",
            regex: /1677\s*\/\s*Q[ĐÐ]-EVN\s*SPC\b/i,
            label: "Căn cứ 3: Quyết định số 1677/QĐ-EVNSPC ngày 01 tháng 6 năm 2025 của EVNSPC"
          },
          {
            key: "1824/QĐ-EVNSPC",
            regex: /1824\s*\/\s*Q[ĐÐ]-EVN\s*SPC\b/i,
            label: "Căn cứ 3 (cùng dòng): Quyết định số 1824/QĐ-EVNSPC ngày 17 tháng 6 năm 2025 của EVNSPC"
          }
        ];

        const standardThreeCanCu = [
          "1) Căn cứ Quyết định số 235/QĐ-EVN ngày 14 tháng 4 năm 2010 của Tập đoàn Điện lực Việt Nam về việc đổi tên các Điện lực trực thuộc Tổng công ty Điện lực miền Nam;",
          "2) Căn cứ Quyết định số 201/QĐ-HĐTV ngày 05 tháng 8 năm 2025 của Hội đồng thành viên Tổng công ty Điện lực miền Nam về việc ban hành Quy chế tổ chức và hoạt động của Công ty Điện lực Đồng Tháp;",
          "3) Căn cứ Quyết định số 1677/QĐ-EVNSPC ngày 01 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc ban hành Quy chế phân cấp quản lý giữa Tổng Giám đốc và Giám đốc các đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam và Quyết định số 1824/QĐ-EVNSPC ngày 17 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc sửa đổi, bổ sung một số nội dung trong “Quy chế phân cấp thẩm quyền quản lý giữa Tổng Giám đốc và Giám đốc đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam” được ban hành theo Quyết định số 1677/QĐ-EVNSPC ngày 01/06/2025;"
        ].join(" ");

        const foundPositions = foundationalBases.map((b) => {
          const m = preambleText.match(b.regex);
          return { ...b, index: m ? m.index : -1 };
        });

        const missingBases = foundPositions.filter((b) => b.index === -1);
        if (missingBases.length > 0) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: fallbackQuote,
            issue: `Phần viện dẫn Quyết định thiếu căn cứ bắt buộc theo Công văn 9975/PCĐT-VP: ${missingBases.map((b) => b.key).join(", ")}.`,
            suggestion: `Bổ sung đầy đủ 3 căn cứ bắt buộc lên đầu phần viện dẫn theo đúng mẫu quy định: ${standardThreeCanCu}`,
            replacement: ""
          });
        }

        // Kiểm tra thứ tự: 235/QĐ-EVN phải đứng ở căn cứ đầu tiên, sau đó lần lượt 201/QĐ-HĐTV -> 1677/QĐ-EVNSPC -> 1824/QĐ-EVNSPC
        if (firstCanCuMatch && foundPositions[0].index !== -1) {
          const firstCanCuIdx = firstCanCuMatch.index;
          const nextCanCuRelIdx = preambleText
            .slice(firstCanCuIdx + firstCanCuMatch[0].length)
            .search(/^[ \t]*(Căn cứ|Theo đề nghị|Xét đề nghị|Xét\b)(?=\s|$)/im);
          const firstBlockEnd = nextCanCuRelIdx !== -1
            ? firstCanCuIdx + firstCanCuMatch[0].length + nextCanCuRelIdx
            : preambleText.length;

          if (foundPositions[0].index > firstBlockEnd) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: firstCanCuMatch[0].trim().slice(0, 70),
              issue: "Thứ tự viện dẫn chưa đúng Công văn 9975/PCĐT-VP: Đặt căn cứ pháp lý khác trước Quyết định thành lập (235/QĐ-EVN).",
              suggestion: "Đưa các căn cứ nền tảng lên đầu phần viện dẫn theo thứ tự: (1) QĐ 235/QĐ-EVN -> (2) QĐ 201/QĐ-HĐTV -> (3) QĐ 1677/QĐ-EVNSPC & 1824/QĐ-EVNSPC -> các căn cứ khác.",
              replacement: ""
            });
          }
        }

        const presentBases = foundPositions.filter((b) => b.index !== -1);
        let isOrderWrong = false;
        for (let i = 1; i < presentBases.length; i++) {
          if (presentBases[i].index < presentBases[i - 1].index) {
            isOrderWrong = true;
            break;
          }
        }
        if (isOrderWrong && fallbackQuote) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: fallbackQuote,
            issue: "Thứ tự các căn cứ nền tảng trong phần viện dẫn chưa đúng theo Công văn 9975/PCĐT-VP.",
            suggestion: "Sắp xếp lại đúng thứ tự: (1) QĐ 235/QĐ-EVN (Thành lập) -> (2) QĐ 201/QĐ-HĐTV (Quy chế TC&HĐ) -> (3) QĐ 1677/QĐ-EVNSPC & 1824/QĐ-EVNSPC (Quy chế phân cấp).",
            replacement: ""
          });
        }
        }
      }

      // Bổ sung từ NĐ 30: Kiểm tra quy chuẩn ghi ngày tháng (ngày 01-09, tháng 01-02 có số 0; tháng 3-9 không có số 0)
      const allDocLines = fullText.split(/\r?\n/);
      const seenDates = new Set();
      allDocLines.forEach((line) => {
        const dateRegex = /(ngày|Ngày)\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})/g;
        let mDate;
        while ((mDate = dateRegex.exec(line)) !== null) {
          const fullMatch = mDate[0];
          if (seenDates.has(fullMatch)) continue;
          const prefix = mDate[1];
          const dayStr = mDate[2];
          const monthStr = mDate[3];
          const yearStr = mDate[4];
          const dayNum = parseInt(dayStr, 10);
          const monthNum = parseInt(monthStr, 10);

          const fixedDay = dayNum < 10 ? String(dayNum).padStart(2, "0") : String(dayNum);
          const fixedMonth = monthNum <= 2 ? String(monthNum).padStart(2, "0") : String(monthNum);

          if (dayStr !== fixedDay || monthStr !== fixedMonth) {
            seenDates.add(fullMatch);
            const fixedFull = `${prefix} ${fixedDay} tháng ${fixedMonth} năm ${yearStr}`;
            const reasonDetail =
              monthNum >= 3 && monthNum <= 9 && monthStr.startsWith("0")
                ? "từ tháng 3 đến tháng 9 không ghi số 0 ở trước"
                : "ngày < 10 và tháng 1, 2 phải ghi thêm số 0 ở trước";
            issues.push({
              category: "Kỹ thuật",
              checkType: "text",
              quote: fullMatch,
              issue: `Ghi ngày/tháng "${fullMatch}" chưa đúng chuẩn NĐ 30 (${reasonDetail}).`,
              suggestion: `Đổi thành "${fixedFull}".`,
              replacement: fixedFull
            });
          }
        }
      });

      // 4. 15 dòng cuối: Chức vụ người ký bị viết tắt hoặc sai tên gọi
      const tailLines = fullText
        .split(/\r?\n/)
        .map((l) => l.trim())
        .filter(Boolean)
        .slice(-15);
      tailLines.forEach((line) => {
        if (/^(KT\.\s*)?PGĐ\b/.test(line) || /\bPHÓ ĐIỆN LỰC\b/i.test(line)) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: line.slice(0, 80),
            issue: `Chức vụ người ký "${line}" bị viết tắt hoặc sai tên gọi (CV 3156/PCĐT-VP).`,
            suggestion: "Viết đầy đủ chức vụ in hoa: PHÓ GIÁM ĐỐC hoặc PHÓ TRƯỞNG ĐIỆN LỰC.",
            replacement: ""
          });
        }
      });

      return { fullText, step1Issues: issues };
    });
  }

  // KIỂM TRA NHANH LẠI 1 LỖI CỤ THỂ (KHÔNG TỐN LƯỢT GỌI AI)
  async function recheckSingleIssue(item) {
    return await Word.run(async (context) => {
      if (item.checkType === "margin") {
        const supportsPageSetup = Office.context.requirements.isSetSupported("WordApi", "1.5");
        if (!supportsPageSetup) return { fixed: false, message: "Phiên bản Word không hỗ trợ đọc lề trang." };

        const sections = context.document.sections;
        sections.load("items/pageSetup/topMargin, items/pageSetup/bottomMargin, items/pageSetup/leftMargin, items/pageSetup/rightMargin");
        await context.sync();

        const sec = sections.items[item.sectionIndex || 0];
        if (!sec) return { fixed: true, message: "Đã đạt chuẩn căn lề." };

        const top = PCDT.ptToMm(sec.pageSetup.topMargin);
        const bottom = PCDT.ptToMm(sec.pageSetup.bottomMargin);
        const left = PCDT.ptToMm(sec.pageSetup.leftMargin);
        const right = PCDT.ptToMm(sec.pageSetup.rightMargin);

        const ok = top >= 20 && top <= 25 && bottom >= 20 && bottom <= 25 && left >= 30 && left <= 35 && right >= 15 && right <= 20;
        return ok
          ? { fixed: true, message: "Lề trang đã đúng chuẩn NĐ 30." }
          : { fixed: false, message: `Lề vẫn chưa đúng (Hiện tại: Trên ${top}, Dưới ${bottom}, Trái ${left}, Phải ${right}mm).` };
      }

      if (item.checkType === "font") {
        const target = await PCDT.findTargetInWord(context, item.quote);
        if (!target) return { fixed: true, message: "Đoạn văn bản lỗi không còn tồn tại." };
        const range = typeof target.getRange === "function" ? target.getRange() : target;
        range.font.load("name");
        await context.sync();
        return range.font.name === "Times New Roman"
          ? { fixed: true, message: "Font chữ đã chuyển về Times New Roman." }
          : { fixed: false, message: `Vẫn đang dùng font "${range.font.name}".` };
      }

      if (item.checkType === "fontSize") {
        const target = await PCDT.findTargetInWord(context, item.quote);
        if (!target) return { fixed: true, message: "Đoạn văn bản lỗi không còn tồn tại." };
        const range = typeof target.getRange === "function" ? target.getRange() : target;
        range.font.load("size");
        await context.sync();
        return range.font.size >= 12 && range.font.size <= 14
          ? { fixed: true, message: `Cỡ chữ đã đạt chuẩn (${range.font.size}pt).` }
          : { fixed: false, message: `Cỡ chữ hiện vẫn là ${range.font.size}pt.` };
      }

      if (item.checkType === "missingSo") {
        const cleanText = await PCDT.extractCleanDocumentText(context);
        return /\bSố\s*[:\s]\s*\S+\/\S+/i.test(cleanText) || /Số\s*:/i.test(cleanText)
          ? { fixed: true, message: "Đã bổ sung dòng Số, ký hiệu văn bản." }
          : { fixed: false, message: "Vẫn chưa tìm thấy dòng Số, ký hiệu trong văn bản." };
      }

      if (item.checkType === "missingEnd") {
        const cleanText = await PCDT.extractCleanDocumentText(context);
        return cleanText.includes("./.")
          ? { fixed: true, message: "Đã bổ sung ký hiệu kết thúc './.'." }
          : { fixed: false, message: "Vẫn chưa thấy ký hiệu './.' trong văn bản." };
      }

      if (item.quote) {
        const cleanText = await PCDT.extractCleanDocumentText(context);
        const bodyNorm = PCDT.normalizeText(cleanText);
        const quoteParts = item.quote
          .split(/[\r\n\t\v\f\u000b]+/)
          .map(PCDT.normalizeText)
          .filter((s) => s.length >= 2);

        const stillExists = quoteParts.length > 0 && quoteParts.every((part) => bodyNorm.includes(part));
        return !stillExists
          ? { fixed: true, message: "Đoạn văn bản lỗi cũ đã được chỉnh sửa." }
          : { fixed: false, message: "Đoạn văn bản lỗi cũ vẫn còn trong tài liệu." };
      }

      return { fixed: false, message: "Mục này không có trích dẫn cụ thể để kiểm tra tự động." };
    });
  }

  function normUpper(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/[\s\u00A0]+/g, " ")
      .trim()
      .toUpperCase();
  }

  /**
   * Bộ kiểm tra 5 mục Thể thức từ 2 file CSV (danh-muc-don-vi.csv & danh-muc-loai-van-ban.csv):
   * 1. Đúng cặp Cơ quan cấp trên – Đơn vị ban hành
   * 2. Đúng Tiêu đề góc phải & Dấu phân cách (*, ***, đường kẻ)
   * 3. Đúng cú pháp Số, ký hiệu từng khối & đúng mã loại văn bản
   * 4. Đúng Địa danh theo đơn vị/khối
   * 5. Đúng Quyền hạn ký tương ứng cấp ban hành
   */
  function runCatalogFormatChecks(fullText, docType, activeProfile = "pcdt") {
    const issues = [];
    const allLines = String(fullText || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    if (allLines.length === 0) return issues;

    const topLines = allLines.slice(0, 20);
    const headerEndIdx = topLines.findIndex((l) =>
      /^(Số\b|V\/v\b|Kính\s+gửi\b|Căn\s+cứ\b|QUYẾT\s+ĐỊNH\b|TỜ\s+TRÌNH\b|BÁO\s+CÁO\b|THÔNG\s+BÁO\b|KẾ\s+HOẠCH\b|BIÊN\s+BẢN\b|NGHỊ\s+QUYẾT\b|HƯỚNG\s+DẪN\b|CHƯƠNG\s+TRÌNH\b|GIẤY\s+MỜI\b|KẾT\s+LUẬN\b)/i.test(
        l
      )
    );
    const headerLines = topLines.slice(0, headerEndIdx > 0 ? Math.min(headerEndIdx, 14) : Math.min(10, topLines.length));
    const headerFlat = headerLines.join(" ").replace(/\s+/g, " ").trim();
    const headerFlatUp = normUpper(headerFlat);
    const topBlockUp = normUpper(topLines.slice(0, 14).join(" "));

    // Tìm dòng Số, ký hiệu
    const soLine = topLines.find((l) => /^Số\b/i.test(l)) || topLines.find((l) => /\bSố\s*[:\s]\s*[^\s]*\//i.test(l)) || "";
    const soFullMatch = soLine.match(/\bSố(\s*:)?\s*([^\s,;\t]*\/[A-ZĐÂÊÔƠƯĂa-zđ0-9+\-]+)/i);
    const hasColonInSo = /\bSố\s*:/i.test(soLine);
    const soCodeToken = soFullMatch ? soFullMatch[2].trim() : ""; // VD: "06-KH/ĐTN", "123/PCĐT-VP", "12-CV/ĐU"
    const slashParts = soCodeToken ? soCodeToken.split("/") : [];
    const beforeSlash = slashParts[0] || "";
    const afterSlash = slashParts[1] || "";

    // Đối khớp đơn vị từ danh-muc-don-vi.csv
    const matchedUnit = PCDT.matchCatalogUnitFromHeader
      ? PCDT.matchCatalogUnitFromHeader(activeProfile, headerLines, headerFlat, afterSlash)
      : null;

    // -----------------------------------------------------------------------
    // MỤC 2: TIÊU ĐỀ GÓC PHẢI & DẤU PHÂN CÁCH (*, ***, QUỐC HIỆU)
    // -----------------------------------------------------------------------
    if (activeProfile === "dang") {
      if (!/ĐẢNG\s+CỘNG\s+SẢN\s+VIỆT\s+NAM/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "",
          issue: "Văn bản khối Đảng (HD 05-HD/VPTW) thiếu tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' ở góc trên bên phải.",
          suggestion: "Bổ sung 'ĐẢNG CỘNG SẢN VIỆT NAM' (in hoa, đậm, 14–15pt) ở góc trên bên phải.",
          replacement: ""
        });
      }
      if (/CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
          issue: "Văn bản của Đảng không ghi Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'.",
          suggestion: "Thay bằng tiêu đề 'ĐẢNG CỘNG SẢN VIỆT NAM' theo HD 05-HD/VPTW.",
          replacement: ""
        });
      }
    } else if (activeProfile === "doan") {
      if (!/ĐOÀN\s+TNCS\s+HỒ\s+CHÍ\s+MINH|ĐOÀN\s+THANH\s+NIÊN\s+CỘNG\s+SẢN\s+HỒ\s+CHÍ\s+MINH/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "",
          issue: "Văn bản khối Đoàn (HD 29-HD/TWĐTN) thiếu tiêu đề 'ĐOÀN TNCS HỒ CHÍ MINH' ở góc trên bên phải.",
          suggestion: "Bổ sung tiêu đề 'ĐOÀN TNCS HỒ CHÍ MINH' (in hoa, đậm, có gạch chân) ở góc trên bên phải.",
          replacement: ""
        });
      }
      if (/CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
          issue: "Văn bản của Đoàn TNCS Hồ Chí Minh không ghi Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'.",
          suggestion: "Thay bằng tiêu đề 'ĐOÀN TNCS HỒ CHÍ MINH' theo HD 29-HD/TWĐTN.",
          replacement: ""
        });
      }
    } else {
      // pcdt & congdoan
      if (!/CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "",
          issue: "Thiếu Quốc hiệu 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM' ở góc trên bên phải.",
          suggestion: "Bổ sung Quốc hiệu và Tiêu ngữ 'Độc lập - Tự do - Hạnh phúc' chuẩn NĐ 30.",
          replacement: ""
        });
      }
      if (activeProfile === "congdoan" && !/CÔNG\s+ĐOÀN/i.test(topBlockUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: "",
          issue: "Văn bản khối Công đoàn (QĐ 933/QĐ-TLĐ) chưa ghi tên tổ chức 'CÔNG ĐOÀN...' ở đầu trang.",
          suggestion: "Bổ sung tên tổ chức Công đoàn ban hành ở góc trên bên trái.",
          replacement: ""
        });
      }
    }

    // Kiểm tra dấu phân cách (* cho Đảng, *** cho Đoàn) nếu có khai báo trong CSV
    const expectedSep = matchedUnit ? matchedUnit.dau_phan_cach : activeProfile === "dang" ? "*" : activeProfile === "doan" ? "***" : "line";
    const starLines = topLines.slice(0, 14).filter((l) => /^\*+$/.test(l.replace(/\s+/g, "")));
    if (expectedSep === "***") {
      const hasThreeStars = starLines.some((l) => l.replace(/\s+/g, "") === "***");
      if (!hasThreeStars) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: starLines[0] || "",
          issue: "Văn bản khối Đoàn thiếu dấu phân cách '***' (3 dấu sao) dưới tên cơ quan ban hành.",
          suggestion: "Đặt dấu '***' căn giữa phía dưới tên đơn vị ban hành theo danh mục Đoàn (HD 29-HD/TWĐTN).",
          replacement: ""
        });
      }
    } else if (expectedSep === "*") {
      const hasOneStar = starLines.some((l) => l.replace(/\s+/g, "") === "*");
      if (!hasOneStar) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: starLines[0] || "",
          issue: "Văn bản khối Đảng thiếu dấu '*' (1 dấu sao) chuẩn HD 05-HD/VPTW.",
          suggestion: "Đặt 1 dấu '*' căn giữa phía dưới tên cấp ủy/chi bộ (hoặc dưới tiêu đề Đảng).",
          replacement: ""
        });
      }
    }

    // -----------------------------------------------------------------------
    // MỤC 1: ĐÚNG CẶP CƠ QUAN CẤP TRÊN – ĐƠN VỊ BAN HÀNH (TỪ CSV)
    // -----------------------------------------------------------------------
    if (matchedUnit && matchedUnit.co_quan_cap_tren) {
      const expectedParentUp = normUpper(matchedUnit.co_quan_cap_tren);
      const quoteAgency =
        headerLines.find((l) => {
          const prefix = normUpper(matchedUnit.don_vi_ban_hanh.replace(/\.{2,}/g, ""));
          return prefix && normUpper(l).includes(prefix);
        }) ||
        headerLines[0] ||
        "";

      if (!headerFlatUp.includes(expectedParentUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: quoteAgency.slice(0, 70),
          issue: `Đơn vị '${matchedUnit.don_vi_ban_hanh}' chưa ghi đúng cơ quan cấp trên trực tiếp ('${matchedUnit.co_quan_cap_tren}') theo danh mục.`,
          suggestion: `Cập nhật dòng cơ quan cấp trên thành '${matchedUnit.co_quan_cap_tren}' (hoặc sửa lại trong file config/danh-muc-don-vi.csv nếu cơ cấu tổ chức thay đổi).`,
          replacement: ""
        });
      }

      // Chuyên môn PCĐT: cấp Phòng/Đơn vị trực thuộc tuyệt đối không ghi TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM
      if (activeProfile === "pcdt" && matchedUnit.cap !== "company" && /TỔNG\s+CÔNG\s+TY\s+ĐIỆN\s+LỰC\s+MIỀN\s+NAM/i.test(headerFlatUp)) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: quoteAgency.slice(0, 70),
          issue: `Văn bản cấp Phòng/Đơn vị trực thuộc (${matchedUnit.don_vi_ban_hanh}) không được ghi cơ quan chủ quản là 'TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM'.`,
          suggestion: `Đổi cơ quan cấp trên thành '${matchedUnit.co_quan_cap_tren}'.`,
          replacement: ""
        });
      }
    }

    // -----------------------------------------------------------------------
    // MỤC 3: ĐÚNG CÚ PHÁP SỐ, KÝ HIỆU TỪNG KHỐI & MÃ LOẠI VĂN BẢN (TỪ 2 CSV)
    // -----------------------------------------------------------------------
    const docTypeSpec = PCDT.getDocTypeSpec ? PCDT.getDocTypeSpec(docType) : null;
    const validTypeCodes = docTypeSpec && docTypeSpec.ma_viet_tat ? docTypeSpec.ma_viet_tat : [];
    const isTitledDoc = docTypeSpec ? docTypeSpec.co_ten_loai_tren_vb : docType !== "Công văn" && docType !== "Văn bản hành chính khác";

    if (!soLine) {
      issues.push({
        category: "Kỹ thuật",
        checkType: "missingSo",
        quote: "",
        issue: activeProfile === "dang" ? "Thiếu dòng 'Số ...-...' ở phần đầu văn bản Đảng." : "Thiếu dòng 'Số: .../...' ở phần đầu văn bản.",
        suggestion:
          activeProfile === "dang"
            ? "Bổ sung dòng số, ký hiệu (VD: Số 12-CV/ĐU — lưu ý không có dấu ':' sau chữ Số)."
            : "Bổ sung dòng 'Số: .../...' đúng thể thức.",
        replacement: ""
      });
    } else if (activeProfile === "dang") {
      // Văn bản Đảng: KHÔNG có dấu hai chấm sau chữ "Số"
      if (hasColonInSo) {
        const badSo = soLine.match(/Số\s*:\s*\S+/i)?.[0] || soLine.slice(0, 40);
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: badSo,
          issue: "Văn bản khối Đảng (HD 05-HD/VPTW) không dùng dấu hai chấm (:) sau chữ 'Số'.",
          suggestion: `Bỏ dấu hai chấm sau chữ 'Số' (VD: ${badSo.replace(/Số\s*:\s*/i, "Số ")}).`,
          replacement: badSo.replace(/Số\s*:\s*/i, "Số ")
        });
      }
      if (soCodeToken && matchedUnit && matchedUnit.ky_hieu_co_ten_loai) {
        const expOrg = normUpper(matchedUnit.ky_hieu_co_ten_loai);
        if (afterSlash && normUpper(afterSlash) !== expOrg) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: soLine.slice(0, 70),
            issue: `Ký hiệu cơ quan '/${afterSlash}' chưa khớp danh mục khối Đảng (chuẩn là '/${matchedUnit.ky_hieu_co_ten_loai}').`,
            suggestion: `Đổi phần sau dấu '/' thành '/${matchedUnit.ky_hieu_co_ten_loai}'.`,
            replacement: ""
          });
        }
      }
      if (soCodeToken && validTypeCodes.length > 0) {
        const typeMatch = beforeSlash.match(/-([A-ZĐÂÊÔƠƯĂa-zđ]+)$/i);
        const foundType = typeMatch ? normUpper(typeMatch[1]) : "";
        if (foundType && !validTypeCodes.some((c) => normUpper(c) === foundType)) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: soLine.slice(0, 70),
            issue: `Mã loại văn bản '-${foundType}' trong số ký hiệu chưa khớp loại '${docType}' (chuẩn: '${validTypeCodes.join("/")}') theo danh mục.`,
            suggestion: `Đổi mã loại thành '-${validTypeCodes[0]}/...' hoặc chọn lại đúng loại văn bản.`,
            replacement: ""
          });
        }
      }
    } else if (activeProfile === "doan") {
      // Văn bản Đoàn: Số: 06-KH/ĐTN (có dấu ":", mã loại trước dấu "/", ký hiệu tổ chức sau "/")
      if (!hasColonInSo) {
        issues.push({
          category: "Thể thức",
          checkType: "text",
          quote: soLine.slice(0, 50),
          issue: "Văn bản khối Đoàn (HD 29-HD/TWĐTN) cần có dấu hai chấm (:) sau chữ 'Số' (VD: Số: 06-KH/ĐTN).",
          suggestion: "Bổ sung dấu ':' sau chữ 'Số' (Số: ...).",
          replacement: ""
        });
      }
      if (soCodeToken && matchedUnit && matchedUnit.ky_hieu_co_ten_loai) {
        const expOrg = normUpper(matchedUnit.ky_hieu_co_ten_loai);
        if (afterSlash && normUpper(afterSlash) !== expOrg) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: soLine.slice(0, 70),
            issue: `Ký hiệu tổ chức '/${afterSlash}' chưa khớp danh mục khối Đoàn (chuẩn là '/${matchedUnit.ky_hieu_co_ten_loai}').`,
            suggestion: `Đổi phần ký hiệu sau dấu '/' thành '/${matchedUnit.ky_hieu_co_ten_loai}'.`,
            replacement: ""
          });
        }
      }
      if (soCodeToken && validTypeCodes.length > 0) {
        const typeMatch = beforeSlash.match(/-([A-ZĐÂÊÔƠƯĂa-zđ]+)$/i);
        const foundType = typeMatch ? normUpper(typeMatch[1]) : "";
        if (!foundType) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: soLine.slice(0, 70),
            issue: `Số, ký hiệu khối Đoàn thiếu mã loại văn bản '-${validTypeCodes[0]}/' (VD chuẩn: Số: 06-${validTypeCodes[0]}/${matchedUnit?.ky_hieu_co_ten_loai || "ĐTN"}).`,
            suggestion: `Ghi đúng cấu trúc Số: <số>-${validTypeCodes[0]}/${matchedUnit?.ky_hieu_co_ten_loai || "ĐTN"}.`,
            replacement: ""
          });
        } else if (!validTypeCodes.some((c) => normUpper(c) === foundType)) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: soLine.slice(0, 70),
            issue: `Mã loại '-${foundType}' trong số ký hiệu chưa khớp loại văn bản '${docType}' (chuẩn: '${validTypeCodes.join("/")}') theo danh mục.`,
            suggestion: `Đổi mã loại thành '-${validTypeCodes[0]}/' hoặc kiểm tra lại tên loại văn bản.`,
            replacement: ""
          });
        }
      }
    } else {
      // pcdt & congdoan (chuẩn NĐ 30)
      if (!hasColonInSo) {
        issues.push({
          category: "Kỹ thuật",
          checkType: "missingSo",
          quote: soLine.slice(0, 50),
          issue: "Thiếu dấu hai chấm ':' sau chữ 'Số' theo NĐ 30.",
          suggestion: "Sửa thành 'Số: .../...' đúng chuẩn NĐ 30.",
          replacement: ""
        });
      }
      if (docType === "Công văn") {
        if (/\/CV-/i.test(soLine)) {
          issues.push({
            category: "Kỹ thuật",
            checkType: "text",
            quote: soLine.slice(0, 65),
            issue: "Số, ký hiệu Công văn hành chính có chứa '/CV-' (sai theo Phụ lục I NĐ 30).",
            suggestion: "Công văn không ghi chữ 'CV' trong ký hiệu (VD đúng: Số: 3156/PCĐT-VP hoặc Số: 15/CĐPCĐT).",
            replacement: ""
          });
        }
        if (afterSlash && matchedUnit && matchedUnit.ky_hieu_cong_van) {
          const expCv = normUpper(matchedUnit.ky_hieu_cong_van);
          const curUp = normUpper(afterSlash);
          if (activeProfile === "pcdt" && matchedUnit.cap === "company") {
            if (!curUp.startsWith("PCĐT-")) {
              issues.push({
                category: "Thể thức",
                checkType: "text",
                quote: soLine.slice(0, 70),
                issue: `Công văn cấp Công ty đang dùng ký hiệu '/${afterSlash}' thiếu tiền tố 'PCĐT-'.`,
                suggestion: `Ghi đúng cấp Công ty: 'Số: .../PCĐT-<Mã Phòng>' (hoặc đổi cơ quan ban hành sang cấp Phòng/Đơn vị).`,
                replacement: ""
              });
            }
          } else if (activeProfile === "pcdt" && matchedUnit.cap !== "company" && curUp.startsWith("PCĐT-")) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: soLine.slice(0, 70),
              issue: `Văn bản cấp Phòng/Đơn vị (${matchedUnit.don_vi_ban_hanh}) không dùng ký hiệu '/PCĐT-...' của cấp Công ty.`,
              suggestion: `Đổi sang ký hiệu của đơn vị: 'Số: .../${matchedUnit.ky_hieu_cong_van}'.`,
              replacement: ""
            });
          } else if (curUp !== expCv && !curUp.endsWith("-" + normUpper(matchedUnit.ky_hieu_co_ten_loai || ""))) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: soLine.slice(0, 70),
              issue: `Ký hiệu Công văn '/${afterSlash}' chưa khớp '${matchedUnit.don_vi_ban_hanh}' trong danh mục (chuẩn: '/${matchedUnit.ky_hieu_cong_van}').`,
              suggestion: `Sửa ký hiệu thành 'Số: .../${matchedUnit.ky_hieu_cong_van}'.`,
              replacement: ""
            });
          }
        }
      } else if (isTitledDoc && afterSlash) {
        // Văn bản nội bộ cấp Phòng (PCĐT): mọi loại văn bản nội bộ (Tờ trình, Báo cáo, Thông báo, Kế hoạch...) dùng ký hiệu Số: .../<Mã phòng> (VD: .../VP, .../KT)
        if (activeProfile === "pcdt" && matchedUnit && matchedUnit.cap === "dept") {
          const curUp = normUpper(afterSlash);
          const expDept = normUpper(matchedUnit.ky_hieu_cong_van || matchedUnit.ky_hieu_co_ten_loai || "");
          if (curUp.startsWith("PCĐT-")) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: soLine.slice(0, 70),
              issue: `Văn bản nội bộ cấp Phòng (${matchedUnit.don_vi_ban_hanh}) không dùng ký hiệu '/PCĐT-...' của cấp Công ty.`,
              suggestion: `Đổi sang ký hiệu nội bộ của phòng: 'Số: .../${matchedUnit.ky_hieu_cong_van}'.`,
              replacement: ""
            });
          } else if (expDept && curUp !== expDept && !curUp.endsWith("-" + expDept)) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: soLine.slice(0, 70),
              issue: `Ký hiệu văn bản nội bộ '/${afterSlash}' chưa khớp '${matchedUnit.don_vi_ban_hanh}' (chuẩn nội bộ: '/${matchedUnit.ky_hieu_cong_van}').`,
              suggestion: `Sửa ký hiệu thành 'Số: .../${matchedUnit.ky_hieu_cong_van}'.`,
              replacement: ""
            });
          }
        } else if (validTypeCodes.length > 0 && afterSlash.includes("-")) {
          // Văn bản đi ra ngoài / cấp Công ty / Đơn vị có tên loại NĐ 30: Số: 123/QĐ-PCĐT, 45/KH-PCĐT, 08/QĐ-CĐPCĐT
          const prefixCode = normUpper(afterSlash.split("-")[0]);
          if (prefixCode !== "PCĐT" && !validTypeCodes.some((c) => normUpper(c) === prefixCode)) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: soLine.slice(0, 70),
              issue: `Mã loại '${prefixCode}-' trong số ký hiệu chưa khớp loại văn bản '${docType}' (chuẩn: '${validTypeCodes.join("/")}-').`,
              suggestion: `Đổi mã loại thành '${validTypeCodes[0]}-${matchedUnit?.ky_hieu_co_ten_loai || "PCĐT"}'.`,
              replacement: ""
            });
          }
        }
      }
    }

    // -----------------------------------------------------------------------
    // MỤC 4: ĐÚNG ĐỊA DANH THEO ĐƠN VỊ / KHỐI TRONG CSV
    // -----------------------------------------------------------------------
    if (matchedUnit && matchedUnit.dia_danh) {
      const dateLine = topLines.find((l) => /,\s*ngày\b/i.test(l)) || "";
      if (dateLine) {
        const locMatch = dateLine.match(/(?:^|\t|\s{2,}|\/[A-ZĐ0-9\-]+\s+)([A-ZĐÂÊÔƠƯĂa-zđà-ỹ\s]{2,35}),\s*ngày\b/i) ||
          dateLine.match(/^([^,\r\n]{2,35}),\s*ngày\b/i);
        if (locMatch) {
          const foundLoc = locMatch[1].trim();
          const expectedLoc = matchedUnit.dia_danh.trim();
          if (normUpper(foundLoc) !== normUpper(expectedLoc)) {
            issues.push({
              category: "Thể thức",
              checkType: "text",
              quote: `${foundLoc}, ngày`.slice(0, 60),
              issue: `Địa danh '${foundLoc}' chưa khớp quy định của đơn vị '${matchedUnit.don_vi_ban_hanh}' trong danh mục (chuẩn là '${expectedLoc}').`,
              suggestion: `Sửa địa danh thành '${expectedLoc}, ngày ...' (hoặc cập nhật cột dia_danh trong config/danh-muc-don-vi.csv).`,
              replacement: `${expectedLoc}, ngày`
            });
          }
        }
      }
    }

    // -----------------------------------------------------------------------
    // MỤC 5: ĐÚNG QUYỀN HẠN KÝ TƯƠNG ỨNG CẤP BAN HÀNH (TỪ CSV)
    // -----------------------------------------------------------------------
    if (matchedUnit && Array.isArray(matchedUnit.quyen_han_ky_hop_le) && matchedUnit.quyen_han_ky_hop_le.length > 0) {
      const hasNoiNhan = /Nơi\s+nhận\s*:/i.test(fullText);
      if (hasNoiNhan) {
        const noiNhanIdx = allLines.findIndex((l) => /Nơi\s+nhận\s*:/i.test(l));
        const bottomLines = noiNhanIdx >= 0 ? allLines.slice(Math.max(0, noiNhanIdx - 2)) : allLines.slice(-16);
        const bottomUp = normUpper(bottomLines.join(" "));
        const hasValidAuthority = matchedUnit.quyen_han_ky_hop_le.some((auth) => bottomUp.includes(normUpper(auth)));
        if (!hasValidAuthority) {
          issues.push({
            category: "Thể thức",
            checkType: "text",
            quote: bottomLines[0] ? bottomLines[0].slice(0, 65) : "",
            issue: `Khối chữ ký cuối văn bản chưa thấy quyền hạn/chức vụ ký hợp lệ của '${matchedUnit.don_vi_ban_hanh}'.`,
            suggestion: `Quyền hạn ký hợp lệ theo danh mục gồm: ${matchedUnit.quyen_han_ky_hop_le.join(", ")}.`,
            replacement: ""
          });
        }
      }
    }

    return issues;
  }

  PCDT.runCatalogFormatChecks = runCatalogFormatChecks;
  PCDT.runStep1TechnicalAndHardRules = runStep1TechnicalAndHardRules;
  PCDT.recheckSingleIssue = recheckSingleIssue;
})(window.PCDT);
