window.PCDT = window.PCDT || {};

(function (PCDT) {
  function parseLooseJson(rawText, expectArray = false) {
    let cleaned = String(rawText || "").trim();
    // Loại bỏ khối suy nghĩ <think>...</think> nếu model local (như Qwen3) trả về
    cleaned = cleaned.replace(/<think>[\s\S]*?<\/think>/gi, "").trim();
    cleaned = cleaned.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```$/i, "").trim();

    let parsed;
    try {
      parsed = JSON.parse(cleaned);
    } catch (_e) {
      // Cố gắng trích JSON array hoặc object đầu tiên
      const arrMatch = cleaned.match(/\[[\s\S]*\]/);
      const objMatch = cleaned.match(/\{[\s\S]*\}/);
      const candidate = expectArray ? (arrMatch ? arrMatch[0] : objMatch ? objMatch[0] : "[]") : (objMatch ? objMatch[0] : arrMatch ? arrMatch[0] : "{}");
      parsed = JSON.parse(candidate);
    }

    if (expectArray) {
      if (Array.isArray(parsed)) return parsed;
      if (parsed && Array.isArray(parsed.issues)) return parsed.issues;
      if (parsed && Array.isArray(parsed.errors)) return parsed.errors;
      if (parsed && Array.isArray(parsed.results)) return parsed.results;
      if (parsed && Array.isArray(parsed.items)) return parsed.items;
      return [];
    }
    return parsed;
  }

  async function callGeminiJson(apiKey, prompt, stepLabel, expectArray = false) {
    const models = ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-2.5-flash"];
    let lastError = "";

    for (const model of models) {
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${apiKey}`;

      for (let attempt = 1; attempt <= 2; attempt++) {
        PCDT.setStatus(`${stepLabel} (${model} - lần ${attempt})...`);
        const response = await fetch(url, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            contents: [{ parts: [{ text: prompt }] }],
            generationConfig: {
              responseMimeType: "application/json",
              temperature: 0.0
            }
          })
        });

        if (response.ok) {
          const data = await response.json();
          const rawText = data.candidates?.[0]?.content?.parts?.[0]?.text || (expectArray ? "[]" : "{}");
          return parseLooseJson(rawText, expectArray);
        }

        lastError = `Lỗi Gemini API (${response.status}) với ${model}`;
        if (response.status === 503 || response.status === 429) {
          await new Promise((resolve) => setTimeout(resolve, 2000));
          continue;
        } else {
          break;
        }
      }
    }

    throw new Error(`${lastError}. Máy chủ Google đang bận, vui lòng thử lại sau ít phút.`);
  }

  async function fetchOllamaModels(ollamaUrl) {
    const base = (ollamaUrl || "http://127.0.0.1:11434").trim().replace(/\/+$/, "");
    const h = (window.location && window.location.hostname || "").toLowerCase();
    const isLocal = h === "localhost" || h === "127.0.0.1" || h === "[::1]";
    let res;
    if (isLocal) {
      res = await fetch("/api/ollama/tags", {
        method: "GET",
        headers: { "x-ollama-url": base }
      });
    } else {
      try {
        res = await fetch(`${base}/api/tags`, { method: "GET" });
      } catch (_netErr) {
        throw new Error("Không kết nối được Ollama từ bản Online (GitHub Pages). Hãy chạy offline-server cục bộ hoặc bật OLLAMA_ORIGINS=*.");
      }
    }
    const text = await res.text();
    let data = {};
    try {
      data = JSON.parse(text);
    } catch (_e) {
      throw new Error("Không kết nối được proxy Ollama cục bộ. Hãy chạy offline-server.");
    }
    if (!res.ok) {
      throw new Error(data.error || `Lỗi Ollama (${res.status})`);
    }
    const models = Array.isArray(data.models) ? data.models.map((m) => m.name).filter(Boolean) : [];
    return models;
  }

  async function callOllamaJson(prompt, stepLabel, aiCfg, expectArray = false) {
    const cfg = aiCfg || (PCDT.getAiSettings ? PCDT.getAiSettings() : { ollamaUrl: "http://127.0.0.1:11434", ollamaModel: "qwen3:4b" });
    const model = (cfg.ollamaModel || "qwen3:4b").trim();
    const baseUrl = (cfg.ollamaUrl || "http://127.0.0.1:11434").trim();

    PCDT.setStatus(`${stepLabel} (AI Cục bộ: ${model})...`);

    const response = await fetch("/api/ollama/chat", {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "x-ollama-url": baseUrl
      },
      body: JSON.stringify({
        model,
        stream: false,
        format: "json",
        think: false,
        options: {
          temperature: 0,
          num_ctx: 8192
        },
        messages: [
          {
            role: "system",
            content:
              "Bạn là chuyên gia rà soát văn bản hành chính tiếng Việt. Luôn trả về duy nhất JSON hợp lệ theo đúng cấu trúc được yêu cầu, không giải thích thêm."
          },
          {
            role: "user",
            content: prompt
          }
        ]
      })
    });

    if (!response.ok) {
      let errMsg = `Lỗi AI Cục bộ Ollama (${response.status})`;
      try {
        const errJson = await response.json();
        if (errJson.error) errMsg = errJson.error;
      } catch (_e) {}
      throw new Error(errMsg);
    }

    const data = await response.json();
    const rawText = data.message?.content || (expectArray ? "[]" : "{}");
    return parseLooseJson(rawText, expectArray);
  }

  async function callOpenAiCompatJson(prompt, stepLabel, aiCfg, expectArray = false) {
    const cfg = aiCfg || (PCDT.getAiSettings ? PCDT.getAiSettings() : {});
    const model = (cfg.openaiModel || "gpt-4o-mini").trim();
    const gatewayUrl = (cfg.openaiUrl || "https://api.openai.com/v1").trim();
    const apiKey = (cfg.openaiKey || "").trim();

    PCDT.setStatus(`${stepLabel} (${model})...`);
    const response = await fetch("/api/ai/chat", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        provider: "openai_compat",
        gatewayUrl,
        apiKey,
        model,
        stream: false,
        temperature: 0,
        messages: [
          {
            role: "system",
            content:
              "Bạn là chuyên gia rà soát văn bản hành chính tiếng Việt. Luôn trả về duy nhất JSON hợp lệ theo đúng cấu trúc được yêu cầu, không giải thích thêm."
          },
          { role: "user", content: prompt }
        ]
      })
    });

    if (!response.ok) {
      let errMsg = `Lỗi máy chủ AI (${response.status})`;
      try {
        const errJson = await response.json();
        if (errJson.error) errMsg = typeof errJson.error === "string" ? errJson.error : JSON.stringify(errJson.error);
      } catch (_e) {}
      throw new Error(errMsg);
    }
    const data = await response.json();
    const rawText = data.choices?.[0]?.message?.content || (expectArray ? "[]" : "{}");
    return parseLooseJson(rawText, expectArray);
  }

  async function callActiveAiJson(apiKey, prompt, stepLabel, expectArray = false) {
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    if (aiCfg.provider === "ollama") {
      return await callOllamaJson(prompt, stepLabel, aiCfg, expectArray);
    }
    if (aiCfg.provider === "openai_compat") {
      return await callOpenAiCompatJson(prompt, stepLabel, aiCfg, expectArray);
    }
    return await callGeminiJson(apiKey, prompt, stepLabel, expectArray);
  }

  function splitTextIntoChunks(text, maxChars = 3800) {
    if (text.length <= maxChars) return [text];
    const lines = text.split(/\r?\n/);
    const chunks = [];
    let current = "";
    for (const line of lines) {
      if (current.length + line.length + 1 > maxChars && current.trim()) {
        chunks.push(current);
        current = line;
      } else {
        current = current ? `${current}\n${line}` : line;
      }
    }
    if (current.trim()) chunks.push(current);
    return chunks;
  }

  async function detectDocumentType(apiKey, fullText) {
    // 1. Ưu tiên nhận diện tức thời từ danh-muc-loai-van-ban.csv (hỗ trợ cả các loại mở rộng HD, CTr, GM, KL...)
    if (PCDT.detectDocTypeFromCatalog) {
      const catMatch = PCDT.detectDocTypeFromCatalog(fullText);
      if (catMatch) return catMatch;
    }

    const csvTypes = (PCDT.CATALOG_DOC_TYPES || []).map((d) => d.ten_loai).filter(Boolean);
    const validTypes =
      csvTypes.length > 0
        ? csvTypes
        : [
            "Công văn",
            "Quyết định",
            "Tờ trình",
            "Báo cáo",
            "Thông báo",
            "Kế hoạch",
            "Biên bản",
            "Nghị quyết",
            "Quy định / Quy chế",
            "Hướng dẫn",
            "Chương trình",
            "Giấy mời",
            "Kết luận",
            "Văn bản hành chính khác"
          ];

    const headerLines = fullText
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean)
      .slice(0, 22);

    for (const line of headerLines) {
      if (/^QUYẾT ĐỊNH\s*:?$/i.test(line)) return "Quyết định";
      if (/^TỜ TRÌNH\s*:?$/i.test(line)) return "Tờ trình";
      if (/^BÁO CÁO\s*:?$/i.test(line)) return "Báo cáo";
      if (/^THÔNG BÁO\s*:?$/i.test(line)) return "Thông báo";
      if (/^KẾ HOẠCH\s*:?$/i.test(line)) return "Kế hoạch";
      if (/^BIÊN BẢN\s*:?$/i.test(line)) return "Biên bản";
      if (/^NGHỊ QUYẾT\s*:?$/i.test(line)) return "Nghị quyết";
      if (/^(QUY ĐỊNH|QUY CHẾ)\s*:?$/i.test(line)) return "Quy định / Quy chế";
    }

    if (headerLines.some((l) => /^V\/v\b/i.test(l))) {
      return "Công văn";
    }

    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    if (aiCfg.provider === "offline") return "Văn bản hành chính khác";
    if (aiCfg.provider === "gemini" && (!apiKey || !navigator.onLine)) {
      return "Văn bản hành chính khác";
    }

    const detectPrompt = `
Xác định loại văn bản hành chính Việt Nam của đoạn trích dưới đây.
CHỈ chọn đúng 1 giá trị trong danh sách: ${JSON.stringify(validTypes)}.
Trả về JSON dạng: {"docType": "..."}

Đoạn trích văn bản:
"""
${fullText.slice(0, 1200)}
"""
`;
    try {
      const res = await callActiveAiJson(apiKey, detectPrompt, "Đang tự động nhận diện loại văn bản", false);
      if (res && validTypes.includes(res.docType)) return res.docType;
    } catch (_e) {}

    return "Văn bản hành chính khác";
  }

  // BƯỚC 2 (AI ONLINE / OLLAMA LOCAL): KIỂM TRA CHÍNH TẢ & NGÔN NGỮ (TỰ BẢO VỆ QUA PRIVACY SHIELD)
  async function runStep2Spelling(apiKey, documentText) {
    const globalIgnoreSection = PCDT.buildGlobalIgnorePromptSection();
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const isOllama = aiCfg.provider === "ollama";

    const useShield = PCDT.PrivacyShield && PCDT.PrivacyShield.isShieldActiveForAiConfig(aiCfg);
    const shieldSession = useShield ? PCDT.PrivacyShield.createSession() : null;
    let workingText = documentText;
    let shieldRuleNote = "";
    if (useShield) {
      const mRes = PCDT.PrivacyShield.maskText(documentText, shieldSession);
      const audited = PCDT.PrivacyShield.auditAndSanitizeOutbound(mRes.maskedText, shieldSession);
      workingText = audited.sanitizedText;
      shieldRuleNote = PCDT.PrivacyShield.buildMaskingSystemInstruction(shieldSession);
    }

    const chunks = isOllama ? splitTextIntoChunks(workingText, 3800) : [workingText];
    const allIssues = [];
    const seenQuotes = new Set();

    for (let i = 0; i < chunks.length; i++) {
      const chunkLabel =
        chunks.length > 1
          ? `Bước 2/3: Kiểm tra chính tả (đoạn ${i + 1}/${chunks.length})`
          : "Bước 2/3: Kiểm tra chính tả & ngôn ngữ";

      const prompt = `
Bạn là biên tập viên tiếng Việt chuyên rà soát văn bản hành chính.
NHIỆM VỤ DUY NHẤT: Chỉ kiểm tra lỗi CHÍNH TẢ, lỗi ĐÁNH MÁY, lỗi DẤU CÂU và từ ngữ KHẨU NGỮ/BIỆT NGỮ (như: vại, bít, thui, chúa nhật...).
KHÔNG kiểm tra thể thức, KHÔNG kiểm tra lề/font, KHÔNG kiểm tra pháp lý hay nơi nhận.
KHÔNG báo lỗi thiếu dấu cách giữa hai dòng khác nhau (vì văn bản đã được tách dòng theo bố cục trình bày).
Chỉ báo lỗi khi CHẮC CHẮN SAI (không bắt lỗi danh từ riêng, tên viết tắt ngành điện như EVN, CẤP TRÊN, PCĐT, TBA, kV, MW...).
${shieldRuleNote}${globalIgnoreSection}
CHỈ TRẢ VỀ JSON dạng {"issues": [...]} hoặc mảng JSON hợp lệ với mỗi phần tử theo cấu trúc:
{
  "category": "Chính tả",
  "quote": "trích dẫn chính xác 1 cụm từ ngắn có chứa lỗi trong văn bản (tối đa 60 ký tự, nằm trên cùng 1 dòng)",
  "issue": "mô tả ngắn gọn lỗi chính tả/đánh máy",
  "suggestion": "đề xuất cách sửa",
  "replacement": "CHUỖI ĐẦY ĐỦ để thay thế trực tiếp cho TOÀN BỘ trường quote (giữ nguyên các từ đúng xung quanh trong quote, TUYỆT ĐỐI KHÔNG chỉ trả về mỗi từ bị sửa). Ví dụ: nếu quote là 'móng bê tông cốt thép đỗ tại chỗ' thì replacement PHẢI là 'móng bê tông cốt thép đổ tại chỗ' (KHÔNG được chỉ ghi 'đổ')."
}

Nếu không có lỗi chính tả nào, trả về {"issues": []}.

Nội dung văn bản:
"""
${chunks[i]}
"""
`;
      const rawRes = await callActiveAiJson(apiKey, prompt, chunkLabel, true);
      const res = useShield ? PCDT.PrivacyShield.unmaskIssuesArray(rawRes, shieldSession) : rawRes;
      if (Array.isArray(res)) {
        for (const it of res) {
          if (!it || !it.issue) continue;
          const key = PCDT.normalizeText(it.quote || it.issue);
          if (!seenQuotes.has(key)) {
            seenQuotes.add(key);
            allIssues.push(it);
          }
        }
      }
    }

    return allIssues;
  }

  // BƯỚC 3: KIỂM TRA CẤU TRÚC THỂ THỨC & TÍNH HỢP LỆ (HỖ TRỢ 4 KHỐI)
  function getProfileRegulationHeader(profileId) {
    if (profileId === "dang") {
      return {
        role: "chuyên gia công tác văn thư Đảng (Hướng dẫn 05-HD/VPTW và Quy định 4148-QĐ/VPTW)",
        rules: `
QUY ĐỊNH THỂ THỨC ĐẢNG (HD 05-HD/VPTW & QĐ 4148):
- Tiêu đề góc phải là "ĐẢNG CỘNG SẢN VIỆT NAM" (KHÔNG ghi Quốc hiệu Cộng hòa XHCN Việt Nam), bên dưới là dấu "*" ở giữa dòng tên cơ quan hoặc dưới tiêu đề.
- Số, ký hiệu dùng dấu gạch chéo và gạch ngang chuẩn Đảng (VD: Số 12-CV/ĐU, Số 05-QĐ/ĐU, Số 08-NQ/ĐU, Số 03-BC/CB). Lưu ý: sau chữ "Số" trong văn bản Đảng KHÔNG có dấu hai chấm (":").
- Quyền hạn ký: "T/M ĐẢNG ỦY" hoặc "T/M BAN THƯỜNG VỤ" hoặc "T/M CHI BỘ" (dùng dấu gạch chéo T/M, không dùng TM.).
- Nơi nhận: ghi "Nơi nhận:" bên trái cuối văn bản, dòng cuối là "- Lưu Văn phòng Đảng ủy." hoặc "- Lưu Chi bộ.".`
      };
    }
    if (profileId === "doan") {
      return {
        role: "chuyên gia văn thư Đoàn TNCS Hồ Chí Minh (Hướng dẫn 29-HD/TWĐTN)",
        rules: `
QUY ĐỊNH THỂ THỨC ĐOÀN THANH NIÊN (HD 29-HD/TWĐTN):
- Tiêu đề góc phải là "ĐOÀN TNCS HỒ CHÍ MINH" (KHÔNG ghi Quốc hiệu Cộng hòa XHCN Việt Nam).
- Số, ký hiệu chuẩn Đoàn: VD Số: 12-CV/ĐTN, Số: 05-QĐ/ĐTN, Số: 04-KH/ĐTN, Số: 02-BC/ĐCS.
- Quyền hạn ký: "TM. BAN CHẤP HÀNH" hoặc "TM. BAN THƯỜNG VỤ" (BÍ THƯ / PHÓ BÍ THƯ).`
      };
    }
    if (profileId === "congdoan") {
      return {
        role: "chuyên gia văn thư Công đoàn Việt Nam (Quyết định 933/QĐ-TLĐ và NĐ 30/2020/NĐ-CP)",
        rules: `
QUY ĐỊNH THỂ THỨC CÔNG ĐOÀN (QĐ 933/QĐ-TLĐ):
- Quốc hiệu và Tiêu ngữ đầy đủ theo chuẩn NĐ 30.
- Cơ quan chủ quản là Công đoàn cấp trên (VD: CÔNG ĐOÀN CƠ QUAN CẤP TRÊN), đơn vị ban hành là CÔNG ĐOÀN ĐƠN VỊ MẪU.
- Số, ký hiệu: VD Số: 15/CĐCS (Công văn) hoặc Số: 08/QĐ-CĐCS (Quyết định).
- Quyền hạn ký: "TM. BAN CHẤP HÀNH" hoặc "TM. BAN THƯỜNG VỤ" (CHỦ TỊCH / PHÓ CHỦ TỊCH).`
      };
    }
    return {
      role: "chuyên gia văn thư lưu trữ và pháp chế tại Việt Nam (Nghị định 30/2020/NĐ-CP, QĐ 739/QĐ-EVN và quy định nội bộ Đơn vị)",
      rules: ""
    };
  }

  function getDocTypeSpecificChecklist(docType, profileId = "pcdt") {
    const isPcdt = profileId === "pcdt";
    const checklists = {
      "Công văn": isPcdt
        ? `
- Trích yếu (V/v): Phải phản ánh đầy đủ nội dung, viết chữ thường sau "V/v" (trừ danh từ riêng), không lồng tên loại ("V/v thông báo...", "V/v báo cáo...").
- Phân cấp cơ quan ban hành & Số, ký hiệu (theo QĐ 3738/QĐ-PCĐT, 981/QĐ-PCĐT, 3219/QĐ-PCĐT):
  + Cấp Công ty: Cơ quan chủ quản là "CƠ QUAN CẤP TRÊN", đơn vị ban hành là "ĐƠN VỊ MẪU", số ký hiệu là ".../PCĐT-<Mã văn thư>" (VD: /PCĐT-VP, /PCĐT-ĐT), người ký là GIÁM ĐỐC / KT. GIÁM ĐỐC.
  + Cấp Phòng/Ban nội bộ: Cơ quan chủ quản là "ĐƠN VỊ MẪU", đơn vị ban hành là tên Phòng/Ban, số ký hiệu là ".../<Mã văn thư>" (không có PCĐT-), người ký là TRƯỞNG PHÒNG / CHÁNH VĂN PHÒNG / GIÁM ĐỐC BAN. Bảng mã văn thư chuẩn: TCNS, KHVT, TCKT, ĐT, KT, KD, AT, ĐĐ, KTTT, VTCNTT, VP, QLDA.
  + Cấp Đơn vị trực thuộc: Cơ quan chủ quản là "ĐƠN VỊ MẪU", số ký hiệu theo mã đơn vị (VD: ĐLBP, ĐCL, ĐSĐ, XNCT, XNDV...).
- Số, ký hiệu Công văn: KHÔNG có chữ "CV" trong ký hiệu (VD đúng: Số: 3156/PCĐT-VP hoặc Số: 123/ĐT).
- Kính gửi & Nơi nhận: Văn bản gửi ra ngoài Công ty không được ghi lẫn cả đơn vị bên ngoài và đơn vị nội bộ trong cùng mục "Kính gửi" (đơn vị nội bộ chuyển xuống "Nơi nhận").
- Viện dẫn pháp lý: Lần đầu ghi đầy đủ; ngày tháng phải viết đầy đủ "ngày ... tháng ... năm ...".`
        : `
- Trích yếu (V/v): Phản ánh đầy đủ nội dung, viết chữ thường sau "V/v" (trừ danh từ riêng).
- Kiểm tra đúng Kính gửi, Nơi nhận và thẩm quyền ký theo quy định của khối văn bản đang chọn.`,
      "Quyết định": isPcdt
        ? `
- Phân biệt rõ 2 vị trí chức danh:
  + Vị trí 1 - THẨM QUYỀN BAN HÀNH (nằm ngay dưới trích yếu và TRÊN phần "Căn cứ...", ví dụ: "GIÁM ĐỐC CÔNG TY ..."): Đây KHÔNG phải chỗ ký. TUYỆT ĐỐI KHÔNG báo lỗi thiếu "KT."/"TM.", KHÔNG báo lỗi thiếu họ tên tại vị trí này.
  + Vị trí 2 - NGƯỜI KÝ BAN HÀNH (chỉ nằm ở CUỐI văn bản, SAU ký hiệu "./." và ngang hàng mục "Nơi nhận:"): Kiểm tra quyền hạn ký và họ tên người ký tại đây.
- Định dạng căn cứ: mỗi dòng kết thúc bằng ";", căn cứ cuối kết thúc bằng "." (hoặc ";" nếu tiếp theo là "Theo đề nghị của..."). Không dùng "Xét đề nghị của...".
- Điều khoản thi hành: Phải có Điều về hiệu lực thi hành và Điều về trách nhiệm thi hành; phần Nơi nhận có "- Như Điều ...;".`
        : `
- Có đầy đủ phần Thẩm quyền ban hành, các Căn cứ (kết thúc bằng ";", căn cứ cuối kết thúc bằng "."), phần "QUYẾT ĐỊNH:" và các Điều (hiệu lực thi hành, trách nhiệm thi hành).
- Nơi nhận có "- Như Điều ...;".`,
      "Tờ trình": `
- Đúng đối tượng gửi: Chỉ dùng trình cấp trên có thẩm quyền phê duyệt, KHÔNG dùng Tờ trình gửi đơn vị cùng cấp.
- Mục nơi nhận đầu văn bản phải ghi "Kính gửi:" (không ghi "Kính trình:" ở đầu văn bản; "Kính trình ... xem xét, quyết định./." chỉ dùng ở câu kết). Không dùng "Xin trân trọng cảm ơn./.".
- Bố cục: Rõ lý do/sự cần thiết, nội dung đề xuất (phương án, kinh phí, tiến độ), kiến nghị phê duyệt cụ thể.`,
      "Báo cáo": `
- Bắt buộc có mục "Kính gửi:" gửi cơ quan/đơn vị trực tiếp chỉ đạo hoặc giải quyết.
- Bố cục: Kết quả đạt được → Tồn tại, hạn chế, nguyên nhân → Phương hướng, nhiệm vụ → Kiến nghị, đề xuất.
- Kiểm tra tính thống nhất của số liệu, thời gian kỳ báo cáo.`,
      "Thông báo": `
- Phải nêu rõ cơ sở, nội dung truyền đạt ý kiến chỉ đạo, kết luận (ai kết luận nếu là thông báo kết luận cuộc họp) hoặc sự việc cần phổ biến và đối tượng thực hiện.`,
      "Kế hoạch": `
- Bố cục rõ ràng: I. Mục đích, yêu cầu → II. Nội dung, nhiệm vụ (chủ trì, phối hợp, thời gian thực hiện) → III. Tổ chức thực hiện (kinh phí, trách nhiệm, chế độ báo cáo).`,
      "Biên bản": `
- Đầy đủ thông tin: Thời gian bắt đầu, địa điểm, thành phần tham dự (chủ trì, thư ký, có mặt/vắng mặt), diễn biến nội dung, kết luận, thời gian kết thúc.
- Khối ký: Thư ký (bên trái) và Chủ trì (bên phải).`,
      "Nghị quyết": `
- Đầy đủ căn cứ, bối cảnh ban hành, phần "QUYẾT NGHỊ:", mục tiêu/nhiệm vụ giải pháp và tổ chức thực hiện theo đúng thẩm quyền ban hành.`,
      "Quy định / Quy chế": `
- Thường ban hành kèm theo Quyết định.
- Bố cục phân cấp chuẩn: Phần → Chương → Mục → Tiểu mục → Điều → Khoản → Điểm (a, b, c, d, đ, e, g, h...).`
    };
    return checklists[docType] || "- Kiểm tra đầy đủ tiêu đề/Quốc hiệu, Tên cơ quan, Địa danh ngày tháng, Trích yếu, Viện dẫn pháp lý, Thẩm quyền ký và Nơi nhận.";
  }

  async function runStep3FormatAndValidity(apiKey, documentText, docType, profileId = "pcdt") {
    const activeProfile = profileId || (PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt");
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const useShield = PCDT.PrivacyShield && PCDT.PrivacyShield.isShieldActiveForAiConfig(aiCfg);
    const shieldSession = useShield ? PCDT.PrivacyShield.createSession() : null;

    let safeDocText = documentText;
    let shieldNote = "";
    if (useShield) {
      const mRes = PCDT.PrivacyShield.maskText(documentText, shieldSession);
      const audited = PCDT.PrivacyShield.auditAndSanitizeOutbound(mRes.maskedText, shieldSession);
      safeDocText = audited.sanitizedText;
      shieldNote = PCDT.PrivacyShield.buildMaskingSystemInstruction(shieldSession);
    }

    const customRules = localStorage.getItem("custom_rules_text") || "";
    const customRulesSection = customRules
      ? `\nQUY ĐỊNH NỘI BỘ BẮT BUỘC ƯU TIÊN ÁP DỤNG (nếu khác chuẩn chung thì ưu tiên theo quy định này):\n"""\n${customRules}\n"""\n`
      : "";
    const globalIgnoreSection = PCDT.buildGlobalIgnorePromptSection();
    const profileMeta = getProfileRegulationHeader(activeProfile);
    const specificChecklist = getDocTypeSpecificChecklist(docType, activeProfile);
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    const roleContextLine = activeRole
      ? `\nVỊ TRÍ NGƯỜI SOẠN THẢO HIỆN TẠI: ${activeRole.roleTitle || ""} tại ${activeRole.unitName || activeRole.unitId || ""} (Khối: ${activeRole.orgGroup || activeProfile}, Cấp: ${activeRole.level || ""}${activeRole.saveCode ? `, Lưu mẫu: ${activeRole.saveCode}` : ""}). Hãy đối chiếu thẩm quyền ký, cơ quan ban hành, Nơi nhận và mục Lưu phù hợp với vị trí/cấp này.\n`
      : "";

    const prompt = `
Bạn là ${profileMeta.role}.
LOẠI VĂN BẢN ĐANG KIỂM TRA: "${docType}".
${profileMeta.rules}
${roleContextLine}

NHIỆM VỤ: Chỉ kiểm tra CẤU TRÚC THỂ THỨC, VĂN PHONG CÔNG VỤ và TÍNH HỢP LỆ/LOGIC của văn bản theo đúng loại "${docType}".
TUYỆT ĐỐI KHÔNG lặp lại các lỗi đã kiểm tra ở bước trước: KHÔNG báo lỗi chính tả/đánh máy, KHÔNG báo lỗi font chữ/cỡ chữ/căn lề, KHÔNG báo lỗi thiếu "Số:" hay thiếu "./.".
KHÔNG tự bịa số liệu hoặc căn cứ thay thế khi đề xuất; nếu thiếu thông tin thì ghi rõ cần bổ sung.
${shieldNote}
Hãy rà soát tuần tự theo danh mục kiểm tra cố định sau:
1. Tên cơ quan ban hành, Địa danh và ngày tháng năm (viết đầy đủ ngày tháng, số < 10 và tháng 1, 2 thêm số 0).
2. Tiêu chí riêng cho loại "${docType}":
${specificChecklist}
3. Quyền hạn, chức vụ, họ tên người ký (không ghi học hàm/học vị trước tên).
4. Văn phong hành chính – công vụ:
   - Tính minh xác: câu mệnh lệnh/giao việc phải rõ chủ thể thực hiện và thời hạn cụ thể (tránh viết chung chung kiểu "khẩn trương thực hiện" không rõ ai làm, khi nào xong).
   - Quan hệ gửi – nhận: phân biệt đúng "đề nghị" (cấp dưới/ngang cấp) và "yêu cầu/giao" (cấp trên).
   - Tránh từ ngữ biểu cảm, văn chương, sáo ngữ rườm rà lặp lại, dấu chấm than (!), dấu chấm lửng (...), emoji.
5. Tính hợp lệ & logic nội dung: mâu thuẫn ngày tháng, mâu thuẫn số liệu, viện dẫn văn bản không liên quan hoặc hết hiệu lực, sai thẩm quyền.
${customRulesSection}${globalIgnoreSection}
CHỈ TRẢ VỀ JSON dạng {"issues": [...]} hoặc mảng JSON hợp lệ cho các mục CÓ LỖI theo cấu trúc:
{
  "category": "Hợp lệ",
  "quote": "trích dẫn chính xác 1 cụm từ ngắn nằm trên cùng 1 dòng có trong văn bản để tìm kiếm (tối đa 80 ký tự), để rỗng nếu là lỗi thiếu thành phần",
  "issue": "mô tả ngắn gọn lỗi thể thức, văn phong hoặc tính hợp lệ",
  "suggestion": "đề xuất cách sửa cụ thể",
  "replacement": ""
}

Nếu không phát hiện lỗi nào, trả về {"issues": []}.

Nội dung văn bản:
"""
${safeDocText}
"""
`;
    const rawRes = await callActiveAiJson(apiKey, prompt, `Bước 3/3: Kiểm tra thể thức & hợp lệ (${docType})`, true);
    const res = useShield ? PCDT.PrivacyShield.unmaskIssuesArray(rawRes, shieldSession) : rawRes;
    return Array.isArray(res) ? res : [];
  }

  PCDT.callGeminiJson = callGeminiJson;
  PCDT.fetchOllamaModels = fetchOllamaModels;
  PCDT.callOllamaJson = callOllamaJson;
  PCDT.callActiveAiJson = callActiveAiJson;
  PCDT.detectDocumentType = detectDocumentType;
  PCDT.runStep2Spelling = runStep2Spelling;
  PCDT.getDocTypeSpecificChecklist = getDocTypeSpecificChecklist;
  PCDT.runStep3FormatAndValidity = runStep3FormatAndValidity;
})(window.PCDT);
