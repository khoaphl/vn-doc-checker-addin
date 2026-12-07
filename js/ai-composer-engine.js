window.PCDT = window.PCDT || {};

(function (PCDT) {
  const PROMPTS_STORAGE_KEY = "pcdt_prompt_templates_v30";
  const HISTORY_STORAGE_KEY = "pcdt_composer_history_v30";
  const COMPOSER_WORD_CTX_KEY = "pcdt_composer_word_context_v30";
  const MAX_HISTORY_ITEMS = 40;
  const MAP_REDUCE_CHAR_THRESHOLD = 24000;

  let cachedTemplates = null;
  let cachedHistory = null;

  const FALLBACK_DEFAULT_PROMPTS = [
    {
      id: "pcdt_kehoach",
      bloc: "pcdt",
      title: "1. Kế hoạch triển khai văn bản cấp trên (Chuẩn NĐ 30 / QĐ 739)",
      docType: "Kế hoạch",
      codeSuffix: "KH-PCĐT",
      defaultDirective:
        "Bám sát mục tiêu, chỉ tiêu, nhiệm vụ và mốc thời gian của văn bản cấp trên; phân công rõ Phòng/Ban chủ trì, đơn vị phối hợp và thời hạn hoàn thành nội bộ sớm hơn hạn cấp trên.",
      systemPrompt:
        "Vai trò: Bạn là Chuyên viên Tham mưu Tổng hợp cao cấp của Đơn vị, nắm vững Nghị định 30/2020/NĐ-CP và QĐ 739/QĐ-EVN.\nNhiệm vụ: Xây dựng dự thảo KẾ HOẠCH triển khai chi tiết (I. MỤC ĐÍCH, YÊU CẦU; II. NỘI DUNG NHIỆM VỤ VÀ PHÂN CÔNG THỰC HIỆN; III. TỔ CHỨC THỰC HIỆN)."
    }
  ];

  // =========================================================================
  // 1. QUẢN LÝ THƯ VIỆN MẪU PROMPT & KHO LỊCH SỬ SOẠN THẢO
  // =========================================================================
  async function loadPromptTemplates(forceReload = false) {
    if (!forceReload && Array.isArray(cachedTemplates) && cachedTemplates.length > 0) {
      return cachedTemplates.map((t) => ({ ...t }));
    }
    if (!forceReload) {
      try {
        const loc = JSON.parse(localStorage.getItem(PROMPTS_STORAGE_KEY) || "null");
        if (Array.isArray(loc) && loc.length > 0) {
          cachedTemplates = loc;
          return loc.map((t) => ({ ...t }));
        }
      } catch (_e) {}
    }
    if (typeof fetch === "function") {
      try {
        const resp = await fetch(`config/mau-prompt.json?ts=${Date.now()}`, { cache: "no-store" });
        if (resp.ok) {
          const txt = (await resp.text()).replace(/^\uFEFF/, "").trim();
          const parsed = JSON.parse(txt);
          if (Array.isArray(parsed) && parsed.length > 0) {
            cachedTemplates = parsed;
            localStorage.setItem(PROMPTS_STORAGE_KEY, JSON.stringify(parsed));
            return parsed.map((t) => ({ ...t }));
          }
        }
      } catch (_e) {}
    }
    cachedTemplates = FALLBACK_DEFAULT_PROMPTS.map((t) => ({ ...t }));
    return cachedTemplates.map((t) => ({ ...t }));
  }

  async function savePromptTemplates(list) {
    const cleanList = Array.isArray(list) ? list : [];
    cachedTemplates = cleanList.map((t) => ({ ...t }));
    const jsonStr = JSON.stringify(cachedTemplates, null, 2);
    localStorage.setItem(PROMPTS_STORAGE_KEY, jsonStr);
    let savedToDisk = false;
    if (typeof fetch === "function") {
      try {
        const resp = await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "prompts", content: jsonStr })
        });
        if (resp.ok) savedToDisk = true;
      } catch (_e) {}
    }
    return { savedToDisk, count: cachedTemplates.length };
  }

  async function resetDefaultPromptTemplates() {
    localStorage.removeItem(PROMPTS_STORAGE_KEY);
    cachedTemplates = null;
    return await loadPromptTemplates(true);
  }

  async function loadComposerHistory() {
    if (Array.isArray(cachedHistory)) return cachedHistory.slice();
    try {
      const loc = JSON.parse(localStorage.getItem(HISTORY_STORAGE_KEY) || "null");
      if (Array.isArray(loc)) {
        cachedHistory = loc;
        return loc.slice();
      }
    } catch (_e) {}
    if (typeof fetch === "function") {
      try {
        const resp = await fetch(`config/lich-su-soan-thao.json?ts=${Date.now()}`, { cache: "no-store" });
        if (resp.ok) {
          const parsed = JSON.parse((await resp.text()).replace(/^\uFEFF/, "") || "[]");
          if (Array.isArray(parsed)) {
            cachedHistory = parsed;
            localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(parsed));
            return parsed.slice();
          }
        }
      } catch (_e) {}
    }
    cachedHistory = [];
    return [];
  }

  async function saveHistoryEntry(entry) {
    const list = await loadComposerHistory();
    const record = {
      id: entry.id || "his_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 5),
      createdAt: entry.createdAt || new Date().toISOString(),
      mode: entry.mode || "standard",
      bloc: entry.bloc || "pcdt",
      promptId: entry.promptId || "",
      docType: entry.docType || "Kế hoạch",
      subject: entry.subject || "",
      directive: entry.directive || "",
      attachmentNames: Array.isArray(entry.attachmentNames) ? entry.attachmentNames : [],
      draftMarkdown: entry.draftMarkdown || "",
      analysisMarkdown: entry.analysisMarkdown || ""
    };
    const filtered = list.filter((x) => x.id !== record.id);
    filtered.unshift(record);
    cachedHistory = filtered.slice(0, MAX_HISTORY_ITEMS);
    const jsonStr = JSON.stringify(cachedHistory, null, 2);
    localStorage.setItem(HISTORY_STORAGE_KEY, jsonStr);
    if (typeof fetch === "function") {
      try {
        await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "history", content: jsonStr })
        });
      } catch (_e) {}
    }
    return record;
  }

  async function deleteHistoryEntry(id) {
    const list = await loadComposerHistory();
    cachedHistory = list.filter((x) => x.id !== id);
    const jsonStr = JSON.stringify(cachedHistory, null, 2);
    localStorage.setItem(HISTORY_STORAGE_KEY, jsonStr);
    if (typeof fetch === "function") {
      try {
        await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "history", content: jsonStr })
        });
      } catch (_e) {}
    }
    return cachedHistory.slice();
  }

  async function clearAllHistory() {
    cachedHistory = [];
    localStorage.removeItem(HISTORY_STORAGE_KEY);
    if (typeof fetch === "function") {
      try {
        await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "history", content: "[]" })
        });
      } catch (_e) {}
    }
  }

  // =========================================================================
  // 2. BỘ CẮT ĐOẠN AN TOÀN (KHÔNG BAO GIỜ CẮT NGANG THẺ [CATEGORY_NN]) & CHỐNG LẶP
  // =========================================================================
  function splitSafeContextChunks(text, maxChars = 11000) {
    const clean = String(text || "").trim();
    if (!clean) return [];
    if (clean.length <= maxChars) return [clean];

    const paragraphs = clean.split(/\n{2,}/);
    const chunks = [];
    let cur = "";

    const safeSliceOutsideBrackets = (s, limit) => {
      if (s.length <= limit) return s;
      let cut = limit;
      const openIdx = s.lastIndexOf("[", limit);
      const closeIdx = s.lastIndexOf("]", limit);
      if (openIdx > closeIdx && limit - openIdx < 32) {
        cut = openIdx;
      }
      return s.slice(0, Math.max(100, cut));
    };

    for (const para of paragraphs) {
      if (para.length > maxChars) {
        if (cur.trim()) {
          chunks.push(cur.trim());
          cur = "";
        }
        let rem = para;
        while (rem.length > maxChars) {
          const piece = safeSliceOutsideBrackets(rem, maxChars);
          chunks.push(piece.trim());
          rem = rem.slice(piece.length).trim();
        }
        if (rem) cur = rem;
      } else if (cur.length + para.length + 2 > maxChars && cur.trim()) {
        chunks.push(cur.trim());
        cur = para;
      } else {
        cur = cur ? `${cur}\n\n${para}` : para;
      }
    }
    if (cur.trim()) chunks.push(cur.trim());
    return chunks;
  }

  function detectRepetitionLoop(text) {
    if (!text || text.length < 400) return false;
    const tail = text.slice(-600);
    const lines = tail.split(/\r?\n/).map((l) => l.trim()).filter((l) => l.length > 25);
    if (lines.length >= 5) {
      const last = lines[lines.length - 1];
      let same = 0;
      for (let i = lines.length - 1; i >= 0; i--) {
        if (lines[i] === last) same++;
      }
      if (same >= 4) return true;
    }
    // Lặp cụm 80 ký tự liên tiếp 3 lần
    if (tail.length >= 260) {
      const seg = tail.slice(-80);
      const firstIdx = tail.indexOf(seg);
      if (firstIdx >= 0 && firstIdx <= tail.length - 240) {
        const midIdx = tail.indexOf(seg, firstIdx + 70);
        if (midIdx > firstIdx && midIdx <= tail.length - 150) return true;
      }
    }
    return false;
  }

  // =========================================================================
  // 3. KẾT NỐI ĐA NGUỒN AI HỖ TRỢ SSE STREAMING (GEMINI / OLLAMA / OPENAI-COMPAT)
  // =========================================================================
  function resolveRuntimeAiEndpoint() {
    const cfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const geminiKey = (localStorage.getItem("gemini_api_key") || "").trim();
    if (cfg.provider === "ollama") {
      return {
        provider: "ollama",
        gatewayUrl: cfg.ollamaUrl || "http://127.0.0.1:11434",
        apiKey: "",
        model: cfg.ollamaModel || "qwen3:4b",
        temperature: Number.isFinite(Number(cfg.temperature)) ? Number(cfg.temperature) : 0.2
      };
    }
    if (cfg.provider === "openai_compat") {
      return {
        provider: "openai_compat",
        gatewayUrl: cfg.openaiUrl || "https://api.openai.com/v1",
        apiKey: cfg.openaiKey || "",
        model: cfg.openaiModel || "gpt-4o-mini",
        temperature: Number.isFinite(Number(cfg.temperature)) ? Number(cfg.temperature) : 0.2
      };
    }
    return {
      provider: "gemini",
      gatewayUrl: "https://generativelanguage.googleapis.com",
      apiKey: geminiKey,
      model: cfg.geminiModel || "gemini-2.5-flash",
      temperature: Number.isFinite(Number(cfg.temperature)) ? Number(cfg.temperature) : 0.2
    };
  }

  function isLocalOfflineServer() {
    const h = (window.location && window.location.hostname || "").toLowerCase();
    return h === "localhost" || h === "127.0.0.1" || h === "[::1]";
  }

  async function fetchDirectAiChat(ep, { messages, temperature, jsonMode, useStream, signal }) {
    const temp = temperature !== undefined ? temperature : ep.temperature;
    if (ep.provider === "gemini") {
      const systemTexts = [];
      const contents = [];
      (messages || []).forEach((m) => {
        if (!m || !m.content) return;
        if (m.role === "system") {
          systemTexts.push(String(m.content));
        } else {
          contents.push({
            role: m.role === "assistant" ? "model" : "user",
            parts: [{ text: String(m.content) }]
          });
        }
      });
      const body = {
        contents,
        generationConfig: {
          temperature: temp,
          ...(jsonMode ? { responseMimeType: "application/json" } : {})
        }
      };
      if (systemTexts.length) {
        body.systemInstruction = { parts: [{ text: systemTexts.join("\n\n") }] };
      }
      const action = useStream ? "streamGenerateContent?alt=sse&" : "generateContent?";
      const url = `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(ep.model)}:${action}key=${encodeURIComponent(ep.apiKey)}`;
      return fetch(url, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        signal,
        body: JSON.stringify(body)
      });
    }
    if (ep.provider === "ollama") {
      const base = (ep.gatewayUrl || "http://127.0.0.1:11434").replace(/\/+$/, "");
      return fetch(`${base}/api/chat`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        signal,
        body: JSON.stringify({
          model: ep.model,
          messages,
          stream: useStream,
          ...(jsonMode ? { format: "json" } : {}),
          options: { temperature: temp }
        })
      });
    }
    const base = (ep.gatewayUrl || "https://api.openai.com/v1").replace(/\/+$/, "");
    const headers = { "Content-Type": "application/json" };
    if (ep.apiKey) headers.Authorization = `Bearer ${ep.apiKey}`;
    return fetch(`${base}/chat/completions`, {
      method: "POST",
      headers,
      signal,
      body: JSON.stringify({
        model: ep.model,
        messages,
        stream: useStream,
        temperature: temp,
        ...(jsonMode ? { response_format: { type: "json_object" } } : {})
      })
    });
  }

  async function streamChatCompletion({ messages, temperature, jsonMode = false, onDelta = null, signal = null, endpointOverride = null }) {
    const ep = endpointOverride || resolveRuntimeAiEndpoint();
    if (ep.provider === "gemini" && !ep.apiKey) {
      throw new Error("Chưa cấu hình Google Gemini API Key. Hãy mở Cài đặt Hệ thống → Động cơ AI & API Key để nhập.");
    }

    const useStream = Boolean(onDelta) && !jsonMode;
    let resp;
    if (isLocalOfflineServer()) {
      resp = await fetch("/api/ai/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        signal,
        body: JSON.stringify({
          provider: ep.provider,
          gatewayUrl: ep.gatewayUrl,
          apiKey: ep.apiKey,
          model: ep.model,
          stream: useStream,
          jsonMode,
          temperature: temperature !== undefined ? temperature : ep.temperature,
          messages
        })
      });
      if (resp.status === 404 || resp.status === 405) {
        resp = await fetchDirectAiChat(ep, { messages, temperature, jsonMode, useStream, signal });
      }
    } else {
      resp = await fetchDirectAiChat(ep, { messages, temperature, jsonMode, useStream, signal });
    }

    if (!resp.ok) {
      const errTxt = await resp.text();
      let msg = `Lỗi máy chủ AI (HTTP ${resp.status})`;
      try {
        const j = JSON.parse(errTxt);
        msg = j.error?.message || j.error || msg;
      } catch (_e) {
        if (errTxt) msg += ": " + errTxt.slice(0, 220);
      }
      throw new Error(msg);
    }

    if (!useStream || !resp.body || typeof resp.body.getReader !== "function") {
      const data = await resp.json();
      let full = "";
      if (ep.provider === "gemini") {
        full = (data.candidates?.[0]?.content?.parts || []).map((p) => p.text || "").join("");
      } else if (ep.provider === "ollama") {
        full = data.message?.content || "";
      } else {
        full = data.choices?.[0]?.message?.content || "";
      }
      full = full.replace(/<think>[\s\S]*?<\/think>/gi, "").trim();
      if (onDelta && full) onDelta(full, full);
      return full;
    }

    const reader = resp.body.getReader();
    const decoder = new TextDecoder("utf-8");
    let buffer = "";
    let accumulated = "";

    const extractDeltaFromParsed = (obj) => {
      if (!obj || typeof obj !== "object") return "";
      if (ep.provider === "gemini") {
        return (obj.candidates?.[0]?.content?.parts || []).map((p) => p.text || "").join("");
      }
      if (ep.provider === "ollama") {
        return obj.message?.content || "";
      }
      return obj.choices?.[0]?.delta?.content || obj.choices?.[0]?.message?.content || "";
    };

    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });

      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() || "";

      for (const rawLine of lines) {
        const line = rawLine.trim();
        if (!line || line === "data: [DONE]") continue;
        const jsonPart = line.startsWith("data:") ? line.slice(5).trim() : line;
        try {
          const parsed = JSON.parse(jsonPart);
          if (parsed.error) {
            throw new Error(parsed.error.message || JSON.stringify(parsed.error));
          }
          const delta = extractDeltaFromParsed(parsed);
          if (delta) {
            accumulated += delta;
            if (onDelta) onDelta(delta, accumulated);
            if (detectRepetitionLoop(accumulated)) {
              try { await reader.cancel(); } catch (_e) {}
              return accumulated.replace(/<think>[\s\S]*?<\/think>/gi, "").trim();
            }
          }
        } catch (parseErr) {
          if (parseErr && parseErr.message && !/Unexpected|JSON/i.test(parseErr.message)) {
            throw parseErr;
          }
        }
      }
    }

    if (buffer.trim() && buffer.trim() !== "data: [DONE]") {
      const jsonPart = buffer.trim().startsWith("data:") ? buffer.trim().slice(5).trim() : buffer.trim();
      try {
        const parsed = JSON.parse(jsonPart);
        const delta = extractDeltaFromParsed(parsed);
        if (delta) {
          accumulated += delta;
          if (onDelta) onDelta(delta, accumulated);
        }
      } catch (_e) {}
    }

    return accumulated.replace(/<think>[\s\S]*?<\/think>/gi, "").trim();
  }

  // =========================================================================
  // 4. ĐỘNG CƠ TƯ DUY 3 CẤP ĐỘ + MAP-REDUCE + TỐI ƯU PROMPT + ĐIỀN BẢNG
  // =========================================================================
  function buildUnitAndDutiesContextBlock(unitInfo) {
    const duties = PCDT.getUnitDutiesText ? PCDT.getUnitDutiesText() : "";
    const rules = localStorage.getItem("custom_rules_text") || "";
    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : null;
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    let ctx = `\n[HỒ SƠ ĐƠN VỊ ĐANG ÁP DỤNG]:\n`;
    ctx += `- Cơ quan cấp trên: ${unitInfo.parentAgency || "CƠ QUAN CẤP TRÊN"}\n`;
    ctx += `- Đơn vị ban hành: ${unitInfo.agencyName || "ĐƠN VỊ MẪU"}\n`;
    ctx += `- Địa danh: ${unitInfo.location || "Địa danh"} | Ký hiệu hậu tố: /${unitInfo.codeSuffix || "PCĐT-VP"}\n`;
    if (prof && (prof.userName || activeRole)) {
      if (activeRole) {
        const directSign = PCDT.isDirectSigningUserRole ? PCDT.isDirectSigningUserRole(activeRole) : false;
        ctx += `\n[VAI TRÒ NGƯỜI SOẠN THẢO HIỆN TẠI]:\n`;
        if (prof.userName) ctx += `- Người soạn thảo: ${prof.userName}\n`;
        ctx += `- Chức danh / Vai trò đang dùng: ${activeRole.roleTitle || ""}${activeRole.saveCode ? ` | Mã lưu cá nhân: ${activeRole.saveCode}` : ""}\n`;
        ctx += directSign
          ? `- Tính chất vai trò: Chức danh lãnh đạo / chủ trì ký duyệt trực tiếp.\n`
          : `- Tính chất vai trò: Chuyên viên / Thành viên tham mưu (đề xuất Lãnh đạo đơn vị hoặc Trưởng bộ phận ký ban hành).\n`;
      } else if (prof.customRoleActive && prof.userName) {
        ctx += `\n[VAI TRÒ NGƯỜI SOẠN THẢO HIỆN TẠI]:\n`;
        ctx += `- Người soạn thảo: ${prof.userName} (đang chọn chế độ vai trò khác tự nhập).\n`;
      }
    }
    if (duties.trim()) {
      ctx += `\n[TRI THỨC CHỨC NĂNG, NHIỆM VỤ CÁC PHÒNG/BAN & ĐƠN VỊ TRỰC THUỘC]:\n"""\n${duties.trim()}\n"""\n`;
    }
    if (rules.trim()) {
      ctx += `\n[QUY ĐỊNH VĂN THƯ NỘI BỘ CẦN TUÂN THỦ]:\n"""\n${rules.slice(0, 4500)}\n"""\n`;
    }
    return ctx;
  }

  async function compressAttachmentsIfNeeded(maskedAttachmentsText, onStage, signal) {
    if (!maskedAttachmentsText || maskedAttachmentsText.length <= MAP_REDUCE_CHAR_THRESHOLD) {
      return maskedAttachmentsText;
    }
    const chunks = splitSafeContextChunks(maskedAttachmentsText, 12000);
    if (chunks.length <= 1) return maskedAttachmentsText;

    const summaries = [];
    for (let i = 0; i < chunks.length; i++) {
      if (onStage) onStage(`Đang trích lọc tài liệu dài (Map-Reduce phần ${i + 1}/${chunks.length})...`);
      const partSummary = await streamChatCompletion({
        temperature: 0.08,
        signal,
        messages: [
          {
            role: "system",
            content:
              "Bạn là bộ trích xuất dữ kiện tham mưu chính xác tuyệt đối. Hãy trích toàn bộ: (1) Số/ký hiệu/ngày văn bản, (2) Mục tiêu & chỉ tiêu con số, (3) Các đầu việc giao & mốc thời hạn, (4) Các bảng số liệu quan trọng. TUYỆT ĐỐI giữ nguyên các thẻ bảo mật dạng [DOI_TUONG_01], [TO_CHUC_01]... không bỏ sót con số nào."
          },
          {
            role: "user",
            content: `Trích xuất dữ kiện cứng của Phần ${i + 1}/${chunks.length}:\n"""\n${chunks[i]}\n"""`
          }
        ]
      });
      summaries.push(`### Tóm lược dữ kiện Phần ${i + 1}/${chunks.length}\n${partSummary}`);
    }
    return summaries.join("\n\n");
  }

  async function runComposerWorkflow(params) {
    const {
      mode = "standard", // "standard" | "selection" | "freeform"
      thinkingTier = "pro", // "fast" | "pro" | "ultra"
      promptTemplate = null,
      unitInfo = {},
      attachmentsText = "",
      styleSampleText = "",
      selectedWordText = "",
      directive = "",
      previousDraft = "",
      refineInstruction = "",
      shieldEnabled = true,
      existingShieldSession = null,
      onStage = null,
      onStreamDraft = null,
      onStreamAnalysis = null,
      signal = null
    } = params;

    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const activeShield = shieldEnabled && PCDT.PrivacyShield && PCDT.PrivacyShield.isShieldActiveForAiConfig(aiCfg);
    const shieldSession = activeShield ? PCDT.PrivacyShield.createSession(existingShieldSession) : null;

    const maskIfActive = (txt) => {
      if (!activeShield || !txt) return String(txt || "");
      const m = PCDT.PrivacyShield.maskText(txt, shieldSession);
      return PCDT.PrivacyShield.auditAndSanitizeOutbound(m.maskedText, shieldSession).sanitizedText;
    };

    const safeAttachments = maskIfActive(attachmentsText);
    const safeSample = maskIfActive(styleSampleText);
    const safeSelected = maskIfActive(selectedWordText);
    const safeDirective = maskIfActive(directive);
    const safePrevDraft = maskIfActive(previousDraft);
    const safeRefine = maskIfActive(refineInstruction);
    const shieldRule = activeShield ? PCDT.PrivacyShield.buildMaskingSystemInstruction(shieldSession) : "";

    // Bước Map-Reduce tự động khi tài liệu đính kèm siêu dài
    const effectiveSource = await compressAttachmentsIfNeeded(safeAttachments, onStage, signal);
    const unitBlock = buildUnitAndDutiesContextBlock(unitInfo);

    const formatRulesForStandard =
      mode === "standard"
        ? `\n[QUY TẮC XUẤT NỘI DUNG PHẦN THÂN ĐỂ LẮP VÀO KHUNG WORD NĐ 30 / QĐ 739]:
- CHỈ viết từ dòng TÊN LOẠI VĂN BẢN / TRÍCH YẾU đến hết câu kết thúc phần nội dung (kết thúc bằng dấu "./.").
- KHÔNG tự vẽ bảng Quốc hiệu / Cơ quan ban hành ở đầu và KHÔNG lặp lại bảng Chữ ký / Nơi nhận ở cuối (vì phần mềm sẽ tự động đóng khung Quốc hiệu, Số ký hiệu, Nơi nhận & Chữ ký chuẩn QĐ 739/EVN của đơn vị!).
- Định dạng đề mục chuẩn Markdown sạch:
  + Dòng 1: # [TÊN LOẠI VĂN BẢN IN HOA] (riêng Công văn thì dòng 1 ghi: V/v [trích yếu chữ thường])
  + Dòng 2 (nếu có trích yếu dưới tên loại): **[Trích yếu văn bản]**
  + Mục lớn dùng: **I. TIÊU ĐỀ MỤC LỚN IN HOA**
  + Khoản dùng: **1. Tiêu đề khoản đậm**
  + Bảng biểu (nếu có) bắt buộc dùng bảng Markdown chuẩn | Cột 1 | Cột 2 | ... |.\n`
        : "";

    const baseSysPrompt =
      (promptTemplate && promptTemplate.systemPrompt
        ? promptTemplate.systemPrompt
        : "Bạn là chuyên gia tham mưu tổng hợp và soạn thảo văn bản hành chính tại Đơn vị.") +
      unitBlock +
      shieldRule +
      formatRulesForStandard +
      (safeSample ? `\n[VĂN BẢN MẪU THAM KHẢO VĂN PHONG & BỐ CỤC]:\n"""\n${safeSample.slice(0, 6000)}\n"""\n` : "");

    let userContextMsg = "";
    if (safeRefine && safePrevDraft) {
      userContextMsg =
        `[BẢN DỰ THẢO HIỆN TẠI]:\n"""\n${safePrevDraft}\n"""\n\n` +
        (effectiveSource ? `[TÀI LIỆU NGUỒN ĐÍNH KÈM]:\n"""\n${effectiveSource}\n"""\n\n` : "") +
        `[YÊU CẦU TINH CHỈNH / BỔ SUNG]:\n${safeRefine}\n\nHãy xuất lại toàn bộ bản văn bản hoàn chỉnh sau khi đã thực hiện chính xác yêu cầu tinh chỉnh trên.`;
    } else if (mode === "selection") {
      userContextMsg =
        `[ĐOẠN VĂN / NỘI DUNG ĐANG BÔI ĐEN TRONG WORD]:\n"""\n${safeSelected}\n"""\n\n` +
        (effectiveSource ? `[TÀI LIỆU THAM CHIẾU ĐÍNH KÈM]:\n"""\n${effectiveSource}\n"""\n\n` : "") +
        `[YÊU CẦU CHỈNH SỬA / VIẾT LẠI]:\n${safeDirective || "Biên tập lại chuẩn văn phong hành chính công vụ, mạch lạc, chặt chẽ, giữ chính xác 100% số liệu."}`;
    } else {
      userContextMsg =
        (effectiveSource ? `[TÀI LIỆU NGUỒN / VĂN BẢN CẤP TRÊN ĐÍNH KÈM]:\n"""\n${effectiveSource}\n"""\n\n` : "") +
        `[YÊU CẦU CHỈ ĐẠO / NỘI DUNG CẦN SOẠN THẢO]:\n${safeDirective || (promptTemplate && promptTemplate.defaultDirective) || "Soạn thảo văn bản đầy đủ, chặt chẽ theo đúng quy định."}`;
    }

    let analysisLog = "";

    // PHA 1: Phân tích 5 bước (khi chọn Pro High hoặc Ultra và không phải lệnh sửa nhỏ)
    if ((thinkingTier === "pro" || thinkingTier === "ultra") && !safeRefine) {
      if (onStage) onStage("Pha 1/2: Đang phân tích tham mưu 5 bước & lập ma trận phân công...");
      const analysisPrompt =
        `Hãy thực hiện PHÂN TÍCH THAM MƯU 5 BƯỚC ngắn gọn, sắc bén trước khi soạn thảo:\n` +
        `1. Dữ kiện cứng & Căn cứ cốt lõi (số hiệu, ngày tháng, con số chỉ tiêu từ tài liệu nguồn).\n` +
        `2. Ma trận phân rã nhiệm vụ (Nội dung việc | Phòng/Đơn vị chủ trì | Đơn vị phối hợp | Mốc hạn nội bộ).\n` +
        `3. Kiểm tra khớp nối tiến độ ngược (hạn nội bộ sớm hơn hạn cấp trên).\n` +
        `4. Đề cương chi tiết các mục của dự thảo.\n` +
        `5. Điểm mù / Lưu ý rủi ro cần tránh (chống bịa số liệu).\n\n` +
        userContextMsg;

      const rawAnalysis = await streamChatCompletion({
        temperature: 0.1,
        signal,
        messages: [
          { role: "system", content: baseSysPrompt },
          { role: "user", content: analysisPrompt }
        ],
        onDelta: (_d, acc) => {
          if (onStreamAnalysis) {
            onStreamAnalysis(activeShield ? PCDT.PrivacyShield.unmaskTextSmart(acc, shieldSession) : acc);
          }
        }
      });
      analysisLog = rawAnalysis;
    }

    // PHA 2: Soạn thảo dự thảo chính
    if (onStage) {
      onStage(
        thinkingTier === "ultra"
          ? "Pha 2/3: Đang soạn thảo dự thảo toàn văn bám sát đề cương..."
          : thinkingTier === "pro" && !safeRefine
          ? "Pha 2/2: Đang soạn thảo dự thảo toàn văn..."
          : "Đang soạn thảo AI thời gian thực..."
      );
    }

    const draftMessages = [{ role: "system", content: baseSysPrompt }];
    if (analysisLog) {
      draftMessages.push({
        role: "user",
        content: `${userContextMsg}\n\n[HỒ SƠ PHÂN TÍCH & ĐỀ CƯƠNG ĐÃ LẬP]:\n"""\n${analysisLog}\n"""\n\nBây giờ hãy viết TOÀN VĂN bản dự thảo hoàn chỉnh, đầy đủ chi tiết, tuyệt đối không viết tắt hay lược bớt mục nào.`
      });
    } else {
      draftMessages.push({ role: "user", content: userContextMsg });
    }

    let rawDraft = await streamChatCompletion({
      temperature: 0.2,
      signal,
      messages: draftMessages,
      onDelta: (_d, acc) => {
        if (onStreamDraft) {
          onStreamDraft(activeShield ? PCDT.PrivacyShield.unmaskTextSmart(acc, shieldSession) : acc);
        }
      }
    });

    // Tự động nối tiếp nếu văn bản hành chính bị cắt cụt giữa chừng
    if (mode === "standard" && rawDraft.length > 600 && !/[./!?)"”]\s*$/.test(rawDraft.trim())) {
      if (onStage) onStage("Phát hiện câu bị ngắt giữa chừng — đang tự động viết nối tiếp hoàn chỉnh...");
      const tailContext = rawDraft.slice(-1200);
      const cont = await streamChatCompletion({
        temperature: 0.15,
        signal,
        messages: [
          { role: "system", content: baseSysPrompt },
          {
            role: "user",
            content: `Đoạn cuối của dự thảo đang dừng dở tại:\n"""\n${tailContext}\n"""\nHãy viết TIẾP TỤC ngay từ chỗ đang dở cho đến hết văn bản (kết thúc bằng ./.), KHÔNG lặp lại phần đã viết.`
          }
        ],
        onDelta: (_d, acc) => {
          if (onStreamDraft) {
            const combined = rawDraft + "\n" + acc;
            onStreamDraft(activeShield ? PCDT.PrivacyShield.unmaskTextSmart(combined, shieldSession) : combined);
          }
        }
      });
      if (cont.trim()) rawDraft = `${rawDraft.trim()}\n${cont.trim()}`;
    }

    // PHA 3 (Ultra): Thẩm định phản biện độc lập 2 pha (3A đối chiếu nguồn -> 3B tự hiệu đính nếu có sai lệch)
    if (thinkingTier === "ultra") {
      if (onStage) onStage("Pha 3A/3: Đang thẩm định phản biện độc lập (đối chiếu số liệu, mốc hạn & thể thức)...");
      const auditReport = await streamChatCompletion({
        temperature: 0.05,
        signal,
        messages: [
          {
            role: "system",
            content:
              "Bạn là Hội đồng Thẩm định Văn bản độc lập. Hãy đối chiếu chéo từng con số, mốc thời gian, tên phòng ban và thể thức trong Dự thảo so với Tài liệu nguồn & Yêu cầu. Kết thúc bằng dòng: VERDICT: PASS (nếu chuẩn xác 100%) hoặc VERDICT: REVISE (nếu có sai lệch cần sửa)."
          },
          {
            role: "user",
            content: `[YÊU CẦU & NGUỒN]:\n${userContextMsg}\n\n[DỰ THẢO CẦN THẨM ĐỊNH]:\n"""\n${rawDraft}\n"""`
          }
        ],
        onDelta: (_d, acc) => {
          if (onStreamAnalysis) {
            const fullAna = (analysisLog ? analysisLog + "\n\n---\n### KẾT LUẬN THẨM ĐỊNH PHẢN BIỆN (ULTRA)\n" : "### KẾT LUẬN THẨM ĐỊNH PHẢN BIỆN (ULTRA)\n") + acc;
            onStreamAnalysis(activeShield ? PCDT.PrivacyShield.unmaskTextSmart(fullAna, shieldSession) : fullAna);
          }
        }
      });
      analysisLog = (analysisLog ? analysisLog + "\n\n---\n### KẾT LUẬN THẨM ĐỊNH PHẢN BIỆN (ULTRA)\n" : "### KẾT LUẬN THẨM ĐỊNH PHẢN BIỆN (ULTRA)\n") + auditReport;

      if (/VERDICT:\s*REVISE/i.test(auditReport)) {
        if (onStage) onStage("Pha 3B/3: Đang tự động hiệu đính lại toàn văn theo kết luận thẩm định...");
        rawDraft = await streamChatCompletion({
          temperature: 0.12,
          signal,
          messages: [
            { role: "system", content: baseSysPrompt },
            {
              role: "user",
              content: `[DỰ THẢO GỐC]:\n"""\n${rawDraft}\n"""\n\n[BÁO CÁO LỖI CẦN KHẮC PHỤC]:\n"""\n${auditReport}\n"""\n\nHãy xuất lại toàn văn bản dự thảo hoàn chỉnh sau khi đã sửa triệt để các điểm nêu trên.`
            }
          ],
          onDelta: (_d, acc) => {
            if (onStreamDraft) {
              onStreamDraft(activeShield ? PCDT.PrivacyShield.unmaskTextSmart(acc, shieldSession) : acc);
            }
          }
        });
      }
    }

    const finalDraft = activeShield ? PCDT.PrivacyShield.unmaskTextSmart(rawDraft, shieldSession) : rawDraft;
    const finalAnalysis = activeShield ? PCDT.PrivacyShield.unmaskTextSmart(analysisLog, shieldSession) : analysisLog;

    return {
      draftMarkdown: finalDraft,
      analysisMarkdown: finalAnalysis,
      shieldSession,
      maskedCount: shieldSession ? shieldSession.entries.length : 0
    };
  }

  async function optimizeDirectivePrompt(rawDirective, docType, attachmentsPreview = "") {
    const duties = PCDT.getUnitDutiesText ? PCDT.getUnitDutiesText() : "";
    const out = await streamChatCompletion({
      temperature: 0.2,
      messages: [
        {
          role: "system",
          content:
            "Bạn là Chánh Văn phòng giàu kinh nghiệm. Hãy biên tập lại ghi chú chỉ đạo rời rạc của người dùng thành 1 đoạn yêu cầu soạn thảo văn bản bài bản, rõ mục tiêu, rõ phân công phòng/ban (nếu có dữ liệu), rõ mốc thời hạn và yêu cầu chất lượng. Chỉ trả về nội dung yêu cầu đã tối ưu (ngắn gọn 4-8 câu), không giải thích."
        },
        {
          role: "user",
          content:
            `Loại văn bản: ${docType}\n` +
            (duties ? `Chức năng các phòng:\n${duties.slice(0, 2500)}\n` : "") +
            (attachmentsPreview ? `Trích yếu tài liệu đính kèm:\n${attachmentsPreview.slice(0, 2000)}\n` : "") +
            `Ý chỉ đạo ban đầu: "${rawDirective || "Triển khai thực hiện nghiêm túc, đúng hạn"}"`
        }
      ]
    });
    return out.trim();
  }

  // Lập kế hoạch điền bảng Word tại chỗ từ tài liệu nguồn
  async function generateTableFillPlan({ tableMatrix, attachmentsText, directive, shieldEnabled = true }) {
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const useShield = shieldEnabled && PCDT.PrivacyShield && PCDT.PrivacyShield.isShieldActiveForAiConfig(aiCfg);
    const session = useShield ? PCDT.PrivacyShield.createSession() : null;
    const maskFn = (s) => (useShield ? PCDT.PrivacyShield.maskText(s, session).maskedText : String(s || ""));

    const safeSource = maskFn(attachmentsText);
    const safeDir = maskFn(directive);
    const safeMatrix = (tableMatrix || []).map((row) => row.map((c) => maskFn(c)));

    const prompt = `
Bạn là động cơ điền bảng số liệu hành chính chính xác tuyệt đối.
[CẤU TRÚC BẢNG ĐANG CHỌN TRONG WORD (mảng 2 chiều hàng x cột, chỉ số bắt đầu từ 0)]:
${JSON.stringify(safeMatrix, null, 2)}

[DỮ LIỆU NGUỒN ĐÍNH KÈM]:
"""
${safeSource.slice(0, 28000)}
"""

[YÊU CẦU BỔ SUNG]: ${safeDir || "Điền chính xác dữ liệu vào các ô trống/tương ứng của bảng, giữ nguyên hàng tiêu đề."}

Hãy trả về DUY NHẤT JSON hợp lệ theo cấu trúc:
{
  "summary": "Tóm tắt ngắn gọn số dòng/ô đã khớp và các lưu ý kiểm toán số liệu",
  "cellPatches": [
    { "row": 1, "col": 2, "value": "giá trị điền vào ô có sẵn" }
  ],
  "appendRows": [
    ["giá trị cột 0", "giá trị cột 1", "..."]
  ],
  "warnings": ["cảnh báo nếu có chỉ tiêu thiếu dữ liệu trong nguồn"]
}
TUYỆT ĐỐI KHÔNG sửa hàng tiêu đề (thường là row 0), KHÔNG tự bịa con số không có trong nguồn!`;

    const rawTxt = await streamChatCompletion({
      temperature: 0.05,
      jsonMode: true,
      messages: [
        { role: "system", content: "Chỉ trả về JSON hợp lệ theo schema được yêu cầu." },
        { role: "user", content: prompt }
      ]
    });

    let cleaned = rawTxt.replace(/^```json\s*/i, "").replace(/^```\s*/i, "").replace(/```$/i, "").trim();
    const mObj = cleaned.match(/\{[\s\S]*\}/);
    const parsed = JSON.parse(mObj ? mObj[0] : cleaned);

    if (useShield) {
      if (parsed.summary) parsed.summary = PCDT.PrivacyShield.unmaskTextSmart(parsed.summary, session);
      if (Array.isArray(parsed.cellPatches)) {
        parsed.cellPatches = parsed.cellPatches.map((p) => ({
          ...p,
          value: PCDT.PrivacyShield.unmaskTextSmart(String(p.value ?? ""), session)
        }));
      }
      if (Array.isArray(parsed.appendRows)) {
        parsed.appendRows = parsed.appendRows.map((r) =>
          (Array.isArray(r) ? r : []).map((c) => PCDT.PrivacyShield.unmaskTextSmart(String(c ?? ""), session))
        );
      }
      if (Array.isArray(parsed.warnings)) {
        parsed.warnings = parsed.warnings.map((w) => PCDT.PrivacyShield.unmaskTextSmart(String(w || ""), session));
      }
    }
    return parsed;
  }

  // =========================================================================
  // 5. CHUYỂN ĐỔI MARKDOWN DỰ THẢO -> OOXML CHUẨN NĐ 30 / QĐ 739 / D-OFFICE
  // =========================================================================
  function parseMarkdownTableBlock(lines) {
    const rows = [];
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i].trim();
      if (!l.startsWith("|")) continue;
      const cells = l
        .replace(/^\|/, "")
        .replace(/\|$/, "")
        .split("|")
        .map((c) => c.replace(/\*\*/g, "").trim());
      // Bỏ qua dòng phân cách |---|---|
      if (cells.every((c) => /^:?-{2,}:?$/.test(c) || c === "")) continue;
      rows.push(cells);
    }
    return rows;
  }

  function buildBorderedMarkdownTableXml(rows, usableTwips, fontSize = 12) {
    if (!rows || rows.length === 0 || !PCDT.buildParagraphXml) return "";
    const colCount = Math.max(...rows.map((r) => r.length));
    if (colCount === 0) return "";

    // Tính độ rộng cột thông minh theo độ dài nội dung trung bình (cột STT nhỏ gọn)
    const weights = new Array(colCount).fill(1);
    for (let c = 0; c < colCount; c++) {
      const hdr = (rows[0][c] || "").toLowerCase();
      if (/^(stt|tt|số tt)$/.test(hdr)) {
        weights[c] = 0.55;
      } else {
        let maxLen = 4;
        rows.forEach((r) => {
          maxLen = Math.max(maxLen, Math.min(45, String(r[c] || "").length));
        });
        weights[c] = Math.max(0.8, Math.sqrt(maxLen));
      }
    }
    const sumW = weights.reduce((a, b) => a + b, 0);
    const colWidths = weights.map((w) => Math.max(650, Math.round((w / sumW) * usableTwips)));
    const diff = usableTwips - colWidths.reduce((a, b) => a + b, 0);
    colWidths[colWidths.length - 1] += diff;

    const gridCols = colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("");
    let rowsXml = "";
    rows.forEach((r, rIdx) => {
      const isHeader = rIdx === 0;
      const trPr = isHeader ? `<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>` : `<w:trPr><w:cantSplit/></w:trPr>`;
      let cellsXml = "";
      for (let c = 0; c < colCount; c++) {
        const val = String(r[c] || "").trim();
        const isNumeric = !isHeader && /^[-+]?[\d.,]+(%|\s*[a-zA-ZÀ-ỹ]{0,4})?$/.test(val) && /\d/.test(val);
        const align = isHeader ? "center" : c === 0 && val.length <= 4 ? "center" : isNumeric ? "right" : "left";
        const pXml = PCDT.buildParagraphXml(val, {
          size: fontSize,
          bold: isHeader,
          align,
          spaceBeforePt: 2,
          spaceAfterPt: 2,
          lineSpacing: 1.1
        });
        cellsXml += PCDT.buildCellXml(colWidths[c], pXml, "center");
      }
      rowsXml += `<w:tr>${trPr}${cellsXml}</w:tr>`;
    });

    return (
      `<w:tbl>` +
      `<w:tblPr>` +
      `<w:tblW w:w="${usableTwips}" w:type="dxa"/>` +
      `<w:jc w:val="center"/>` +
      `<w:tblBorders>` +
      `<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>` +
      `</w:tblBorders>` +
      `<w:tblLayout w:type="fixed"/>` +
      `<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="90" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="90" w:type="dxa"/></w:tblCellMar>` +
      `</w:tblPr>` +
      `<w:tblGrid>${gridCols}</w:tblGrid>` +
      rowsXml +
      `</w:tbl>`
    );
  }

  function stripMdInline(line) {
    return String(line || "")
      .replace(/^\s*#{1,4}\s*/, "")
      .replace(/\*\*([^*]+)\*\*/g, "$1")
      .replace(/\*([^*]+)\*/g, "$1")
      .replace(/^[-•]\s+/, "- ")
      .trim();
  }

  function buildMarkdownBodyXml(markdownText, opts = {}) {
    const pBuilder = PCDT.buildParagraphXml;
    const ruleBuilder = PCDT.buildCenteredRuleXml;
    if (!pBuilder) return "";

    const bodySize = Number(opts.bodySize) || 13;
    const titleSize = Number(opts.docTypeTitleSize) || 14;
    const indentCm = Number(opts.indentCm) || 1.27;
    const usableTwips = Number(opts.usableTwips) || 9354;
    const docType = String(opts.docType || "Kế hoạch");
    const isCongVan = docType === "Công văn";

    const rawLines = String(markdownText || "").split(/\r?\n/);
    let xml = "";
    let i = 0;
    let seenMainTitle = false;
    let justRenderedTitle = false;

    while (i < rawLines.length) {
      const raw = rawLines[i];
      const trimmed = raw.trim();
      if (!trimmed || /^---+$/.test(trimmed)) {
        i++;
        continue;
      }

      // Khối bảng Markdown
      if (trimmed.startsWith("|")) {
        const tblLines = [];
        while (i < rawLines.length && rawLines[i].trim().startsWith("|")) {
          tblLines.push(rawLines[i]);
          i++;
        }
        const rows = parseMarkdownTableBlock(tblLines);
        if (rows.length > 0) {
          xml += buildBorderedMarkdownTableXml(rows, usableTwips, Math.max(11, bodySize - 1));
          xml += pBuilder("", { size: 6, spaceAfterPt: 4 });
        }
        justRenderedTitle = false;
        continue;
      }

      // Bỏ qua dòng V/v nếu là Công văn (đã nằm trong Header)
      if (isCongVan && !seenMainTitle && /^V\/v\b/i.test(stripMdInline(trimmed))) {
        seenMainTitle = true;
        i++;
        continue;
      }

      // Dòng tiêu đề tên loại văn bản (# KẾ HOẠCH, # BÁO CÁO, # TỜ TRÌNH, # QUYẾT ĐỊNH...)
      if (!isCongVan && !seenMainTitle && (/^#\s+/.test(trimmed) || /^(KẾ HOẠCH|BÁO CÁO|TỜ TRÌNH|QUYẾT ĐỊNH|THÔNG BÁO|NGHỊ QUYẾT|CHƯƠNG TRÌNH|HƯỚNG DẪN)\b/i.test(stripMdInline(trimmed)))) {
        const cleanT = stripMdInline(trimmed).toUpperCase();
        xml += pBuilder(cleanT, {
          size: titleSize,
          bold: true,
          align: "center",
          spaceBeforePt: 8,
          spaceAfterPt: 2,
          keepNext: true
        });
        seenMainTitle = true;
        justRenderedTitle = true;
        i++;
        continue;
      }

      // Dòng Trích yếu ngay dưới Tên loại văn bản
      if (justRenderedTitle && !/^(Kính gửi|Căn cứ|I\.|1\.|Điều\s+1)/i.test(stripMdInline(trimmed))) {
        const subTxt = stripMdInline(trimmed);
        xml += pBuilder(subTxt, {
          size: bodySize + 0.5,
          bold: true,
          align: "center",
          spaceBeforePt: 0,
          spaceAfterPt: 2,
          keepNext: true
        });
        if (ruleBuilder && docType !== "Quyết định") {
          xml += ruleBuilder(usableTwips, 0.34, 2, 8);
        }
        justRenderedTitle = false;
        i++;
        continue;
      }
      justRenderedTitle = false;

      const plain = stripMdInline(trimmed);

      // Thẩm quyền ban hành của Quyết định ("GIÁM ĐỐC ĐƠN VỊ MẪU") hoặc "QUYẾT ĐỊNH:" / "QUYẾT NGHỊ:"
      if (/^(GIÁM ĐỐC|HỘI ĐỒNG|BAN CHẤP HÀNH|BAN THƯỜNG VỤ|ĐẢNG ỦY|CHỦ TỊCH)\s+/i.test(plain) && plain === plain.toUpperCase()) {
        xml += pBuilder(plain, { size: bodySize, bold: true, align: "center", spaceBeforePt: 6, spaceAfterPt: 6, keepNext: true });
        i++;
        continue;
      }
      if (/^(QUYẾT ĐỊNH|QUYẾT NGHỊ)\s*:?$/i.test(plain)) {
        xml += pBuilder(plain.toUpperCase().replace(/:?$/, ":"), { size: bodySize + 0.5, bold: true, align: "center", spaceBeforePt: 6, spaceAfterPt: 6, keepNext: true });
        i++;
        continue;
      }

      // Kính gửi
      if (/^Kính\s+gửi\s*:/i.test(plain)) {
        xml += pBuilder(plain, {
          size: bodySize + 0.5,
          bold: true,
          align: docType === "Tờ trình" || docType === "Báo cáo" || isCongVan ? "center" : "left",
          spaceBeforePt: 4,
          spaceAfterPt: 6,
          keepNext: true
        });
        i++;
        continue;
      }

      // Căn cứ / Thực hiện / Theo đề nghị (in nghiêng, thụt đầu dòng)
      if (/^(Căn\s+cứ|Xét\s+|Theo\s+đề\s+nghị)\b/i.test(plain)) {
        xml += pBuilder(plain, {
          size: bodySize,
          italic: true,
          align: "both",
          firstLineCm: indentCm,
          spaceBeforePt: 3,
          spaceAfterPt: 3
        });
        i++;
        continue;
      }

      // Mục lớn La Mã (I., II., III. hoặc Phần thứ nhất...)
      if (/^([IVX]+\.\s+|PHẦN\s+THỨ\s+)/i.test(plain)) {
        xml += pBuilder(plain, {
          size: bodySize,
          bold: true,
          align: "left",
          firstLineCm: indentCm,
          spaceBeforePt: 6,
          spaceAfterPt: 4,
          keepNext: true
        });
        i++;
        continue;
      }

      // Điều 1., Điều 2. hoặc Khoản 1., 2. có in đậm nguyên dòng trong Markdown (**1. ...**)
      const isWholeBold = /^\*\*[^*]+\*\*$/.test(trimmed) || /^#{2,4}\s+/.test(trimmed) || /^Điều\s+\d+[.:]/i.test(plain);
      if (isWholeBold) {
        xml += pBuilder(plain, {
          size: bodySize,
          bold: true,
          align: "both",
          firstLineCm: indentCm,
          spaceBeforePt: 5,
          spaceAfterPt: 3,
          keepNext: /^(\d+\.|[a-zđ]\))/i.test(plain)
        });
        i++;
        continue;
      }

      // Đoạn văn thông thường chuẩn NĐ 30 (thụt đầu dòng 1,27cm, căn đều 2 bên)
      xml += pBuilder(plain, {
        size: bodySize,
        bold: false,
        align: "both",
        firstLineCm: indentCm,
        spaceBeforePt: 4,
        spaceAfterPt: 4
      });
      i++;
    }

    return xml;
  }

  function buildFullComposedDocumentOoxml(payload) {
    const {
      profileId = "pcdt",
      docType = "Kế hoạch",
      infoOverride = null,
      signerOverride = null,
      recipientsOverride = "",
      teamSigners = null,
      approvers = null,
      approvalBlanks = 11,
      markdownBody = "",
      usableTwips = 9354
    } = payload || {};

    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(profileId) : null;
    const bodySize = Number(std?.bodySize) || (profileId === "dang" || profileId === "doan" ? 14 : 13);
    const titleSize = Number(std?.docTypeTitleSize) || (profileId === "dang" || profileId === "doan" ? 15 : 14);
    const indentCm = Number(std?.indentCm) || 1.27;

    // Trích dòng V/v từ markdownBody nếu là Công văn để gán vào Header
    let effectiveInfo = infoOverride ? { ...infoOverride } : null;
    const headerXml = PCDT.buildHeaderTableXml
      ? PCDT.buildHeaderTableXml(profileId, docType === "Tờ trình nội bộ" ? "Tờ trình" : docType, usableTwips, effectiveInfo)
      : "";

    let finalHeaderXml = headerXml;
    if (docType === "Công văn") {
      const vvMatch = String(markdownBody || "").match(/^\s*(?:#\s*)?(V\/v\s+[^\r\n]+)/im);
      if (vvMatch && finalHeaderXml.includes("V/v [Trích yếu nội dung Công văn]")) {
        finalHeaderXml = finalHeaderXml.replace("V/v [Trích yếu nội dung Công văn]", vvMatch[1].trim().replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;"));
      }
    }

    const bodyXml = buildMarkdownBodyXml(markdownTextCleanFooter(markdownBody), {
      bodySize,
      docTypeTitleSize: titleSize,
      indentCm,
      usableTwips,
      docType: docType === "Tờ trình nội bộ" ? "Tờ trình" : docType
    });

    const sigXml = PCDT.buildSignatureTableXml
      ? PCDT.buildSignatureTableXml(
          profileId,
          docType === "Tờ trình nội bộ" ? "Tờ trình" : docType,
          signerOverride,
          usableTwips,
          recipientsOverride,
          teamSigners
        )
      : "";

    const appXml =
      Array.isArray(approvers) && approvers.length > 0 && PCDT.buildMultiApprovalXml
        ? PCDT.buildMultiApprovalXml(profileId, approvers, approvalBlanks)
        : "";

    const spacer = PCDT.buildParagraphXml ? PCDT.buildParagraphXml("", { size: 6, spaceAfterPt: 4 }) : "";
    return finalHeaderXml + spacer + bodyXml + spacer + sigXml + appXml;
  }

  // Loại bỏ phần Nơi nhận / Người ký nếu AI lỡ viết thừa ở cuối dự thảo
  function markdownTextCleanFooter(md) {
    const lines = String(md || "").split(/\r?\n/);
    const cutIdx = lines.findIndex((l, idx) => idx > lines.length * 0.6 && /^\s*(\*\*)?Nơi\s+nhận\s*:?\s*(\*\*)?$/i.test(l.trim()));
    if (cutIdx > 0) return lines.slice(0, cutIdx).join("\n").trim();
    return String(md || "").trim();
  }

  // =========================================================================
  // 6. VISION OCR CHO PDF SCAN / ẢNH CHỤP & CẦU NỐI TRỰC TIẾP VỚI WORD (OFFICE.JS)
  // =========================================================================
  async function runVisionOcrOnImages(pages, opts = {}) {
    const validPages = (Array.isArray(pages) ? pages : []).filter((p) => p && p.imageBase64);
    if (validPages.length === 0) throw new Error("Không có trang ảnh nào để nhận diện OCR.");

    const ep = resolveRuntimeAiEndpoint();
    const shield = PCDT.PrivacyShield ? PCDT.PrivacyShield.getShieldSettings() : { enabled: true, layer7_block_raw_media: true };
    const isLocal =
      ep.provider === "ollama" ||
      (ep.provider === "openai_compat" && /^(https?:\/\/)?(localhost|127\.0\.0\.1|192\.168\.|10\.|172\.(1[6-9]|2\d|3[0-1])\.)/i.test(ep.gatewayUrl || ""));

    if (!isLocal && shield.enabled && shield.layer7_block_raw_media && !opts.allowCloudVisionOverride) {
      throw new Error(
        "Lớp 7 Bảo mật đang CHẶN gửi ảnh/PDF scan thô lên Cloud AI. Nếu đây là văn bản công khai (không mật), hãy bấm xác nhận dùng Vision OCR một lần hoặc chuyển sang Ollama Vision nội bộ."
      );
    }

    const ocrInstruction =
      "Hãy đọc chính xác 100% văn bản tiếng Việt trong ảnh tài liệu hành chính này. Giữ nguyên số ký hiệu, ngày tháng, tiêu đề, các mục và chuyển mọi bảng số liệu sang bảng Markdown chuẩn | Cột 1 | Cột 2 |. Chỉ xuất nội dung văn bản trích xuất được, không bình luận.";

    const outputs = [];
    for (let i = 0; i < validPages.length; i++) {
      const pg = validPages[i];
      if (opts.onStage) opts.onStage(`Đang nhận diện Vision OCR trang ${pg.page || i + 1}/${validPages.length}...`);

      let userMsg;
      if (ep.provider === "gemini") {
        userMsg = {
          role: "user",
          parts: [
            { text: ocrInstruction },
            { inline_data: { mime_type: pg.mimeType || "image/png", data: pg.imageBase64 } }
          ]
        };
      } else if (ep.provider === "ollama") {
        userMsg = {
          role: "user",
          content: ocrInstruction,
          images: [pg.imageBase64]
        };
      } else {
        userMsg = {
          role: "user",
          content: [
            { type: "text", text: ocrInstruction },
            { type: "image_url", image_url: { url: `data:${pg.mimeType || "image/png"};base64,${pg.imageBase64}` } }
          ]
        };
      }

      const pageTxt = await streamChatCompletion({
        temperature: 0.05,
        signal: opts.signal || null,
        messages: [userMsg]
      });
      outputs.push(`[Trang ${pg.page || i + 1}]\n${pageTxt.trim()}`);
    }
    return outputs.join("\n\n");
  }

  function getSavedWordContextForComposer() {
    try {
      const parsed = JSON.parse(localStorage.getItem(COMPOSER_WORD_CTX_KEY) || "null");
      return parsed && typeof parsed === "object" ? parsed : null;
    } catch (_e) {
      return null;
    }
  }

  async function captureWordContextForComposer() {
    const emptyCtx = {
      capturedAt: Date.now(),
      selectedText: "",
      hasTable: false,
      tableMatrix: [],
      tableRowCount: 0,
      tableColCount: 0
    };
    if (typeof Word === "undefined" || typeof Word.run !== "function") {
      localStorage.setItem(COMPOSER_WORD_CTX_KEY, JSON.stringify(emptyCtx));
      return emptyCtx;
    }

    try {
      const captured = await Word.run(async (context) => {
        const sel = context.document.getSelection();
        sel.load("text");
        const selTables = sel.tables;
        selTables.load("items");

        let parentTbl = null;
        if (typeof sel.parentTableOrNullObject !== "undefined") {
          parentTbl = sel.parentTableOrNullObject;
          parentTbl.load(["isNullObject", "values", "rowCount"]);
        }
        await context.sync();

        let targetTbl = null;
        if (parentTbl && !parentTbl.isNullObject) {
          targetTbl = parentTbl;
        } else if (selTables.items && selTables.items.length > 0) {
          targetTbl = selTables.items[0];
          targetTbl.load(["values", "rowCount"]);
          await context.sync();
        }

        let matrix = [];
        if (targetTbl && Array.isArray(targetTbl.values)) {
          matrix = targetTbl.values.map((r) =>
            (Array.isArray(r) ? r : []).map((c) => String(c || "").replace(/\r?\n/g, " ").trim())
          );
        }

        return {
          capturedAt: Date.now(),
          selectedText: String(sel.text || "").trim(),
          hasTable: matrix.length > 0,
          tableMatrix: matrix.slice(0, 80),
          tableRowCount: matrix.length,
          tableColCount: matrix.length > 0 ? Math.max(...matrix.map((r) => r.length)) : 0
        };
      });
      localStorage.setItem(COMPOSER_WORD_CTX_KEY, JSON.stringify(captured));
      return captured;
    } catch (_err) {
      localStorage.setItem(COMPOSER_WORD_CTX_KEY, JSON.stringify(emptyCtx));
      return emptyCtx;
    }
  }

  async function insertComposedDocToWord(payload) {
    if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
    return await Word.run(async (context) => {
      const defaults = PCDT.getND30Defaults
        ? PCDT.getND30Defaults()
        : { marginTop: 20, marginBottom: 20, marginLeft: 30, marginRight: 15 };
      const usableMm = 210 - (Number(defaults.marginLeft) || 30) - (Number(defaults.marginRight) || 15);
      const usableTwips = Math.round(usableMm * 56.6929);

      if (payload && payload.applyPageSetup !== false) {
        try {
          const body = context.document.body;
          body.load("text");
          await context.sync();
          if (!String(body.text || "").trim() && context.document.sections) {
            const sec = context.document.sections.getFirst();
            if (sec && sec.pageSetup) {
              const mmToPt = (mm) => Math.round(mm * 2.83465 * 100) / 100;
              sec.pageSetup.topMargin = mmToPt(defaults.marginTop || 20);
              sec.pageSetup.bottomMargin = mmToPt(defaults.marginBottom || 20);
              sec.pageSetup.leftMargin = mmToPt(defaults.marginLeft || 30);
              sec.pageSetup.rightMargin = mmToPt(defaults.marginRight || 15);
            }
          }
        } catch (_e) {}
      }

      const innerXml = payload && payload.bodyOnly
        ? buildMarkdownBodyXml(payload.markdownBody || "", {
            bodySize: Number(payload.bodySize) || 13,
            usableTwips,
            docType: payload.docType || "Kế hoạch"
          })
        : buildFullComposedDocumentOoxml({ ...(payload || {}), usableTwips });

      const ooxml = PCDT.wrapFlatOpcOoxml(innerXml);
      await PCDT.insertOoxmlSmart(context, ooxml);
      await context.sync();
      if (PCDT.setStatus) {
        PCDT.setStatus(`✅ Đã chèn dự thảo "${(payload && payload.docType) || "Văn bản"}" chuẩn NĐ 30 / QĐ 739 vào Word!`);
      }
    });
  }

  async function replaceSelectionWithMarkdown(payload) {
    return await Word.run(async (context) => {
      const defaults = PCDT.getND30Defaults
        ? PCDT.getND30Defaults()
        : { marginLeft: 30, marginRight: 15 };
      const usableMm = 210 - (Number(defaults.marginLeft) || 30) - (Number(defaults.marginRight) || 15);
      const usableTwips = Math.round(usableMm * 56.6929);

      const profileId = (payload && payload.profileId) || "pcdt";
      const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(profileId) : null;
      const bodySize = Number(std?.bodySize) || (profileId === "dang" || profileId === "doan" ? 14 : 13);

      const innerXml = buildMarkdownBodyXml((payload && payload.markdownBody) || "", {
        bodySize,
        usableTwips,
        docType: (payload && payload.docType) || "Công văn"
      });
      const ooxml = PCDT.wrapFlatOpcOoxml(innerXml);
      const sel = context.document.getSelection();
      sel.insertOoxml(ooxml, Word.InsertLocation.replace);
      await context.sync();
      if (PCDT.setStatus) {
        PCDT.setStatus("✅ Đã thay thế vùng chọn trong Word bằng nội dung AI chuẩn thể thức (1 lần Ctrl+Z để hoàn tác).");
      }
    });
  }

  async function applyTableFillPlanToWord(plan) {
    return await Word.run(async (context) => {
      const sel = context.document.getSelection();
      const selTables = sel.tables;
      selTables.load("items");

      let parentTbl = null;
      if (typeof sel.parentTableOrNullObject !== "undefined") {
        parentTbl = sel.parentTableOrNullObject;
        parentTbl.load("isNullObject");
      }
      const allTables = context.document.body.tables;
      allTables.load("items");
      await context.sync();

      let tbl = null;
      if (parentTbl && !parentTbl.isNullObject) {
        tbl = parentTbl;
      } else if (selTables.items && selTables.items.length > 0) {
        tbl = selTables.items[0];
      } else if (allTables.items && allTables.items.length > 0) {
        tbl = allTables.items[0];
      }

      if (!tbl) {
        throw new Error("Không tìm thấy bảng nào trong Word. Hãy đặt con trỏ vào trong bảng cần điền trước khi thực hiện.");
      }

      const rows = tbl.rows;
      rows.load("items");
      await context.sync();

      rows.items.forEach((r) => r.cells.load("items"));
      await context.sync();

      let patchedCount = 0;
      const patches = Array.isArray(plan?.cellPatches) ? plan.cellPatches : [];
      for (const p of patches) {
        const rIdx = Number(p.row);
        const cIdx = Number(p.col);
        if (Number.isInteger(rIdx) && rIdx >= 0 && rIdx < rows.items.length) {
          const rowCells = rows.items[rIdx].cells.items;
          if (Number.isInteger(cIdx) && cIdx >= 0 && cIdx < rowCells.length) {
            rowCells[cIdx].body.insertText(String(p.value ?? ""), Word.InsertLocation.replace);
            patchedCount++;
          }
        }
      }

      let appendedCount = 0;
      const appendRows = Array.isArray(plan?.appendRows) ? plan.appendRows : [];
      if (appendRows.length > 0) {
        const colCount = rows.items.length > 0 ? rows.items[rows.items.length - 1].cells.items.length : appendRows[0].length;
        const normalizedRows = appendRows.map((r) => {
          const arr = Array.isArray(r) ? r.map((v) => String(v ?? "")) : [];
          while (arr.length < colCount) arr.push("");
          return arr.slice(0, colCount);
        });
        tbl.addRows(Word.InsertLocation.end, normalizedRows.length, normalizedRows);
        appendedCount = normalizedRows.length;
      }

      await context.sync();
      if (PCDT.setStatus) {
        PCDT.setStatus(`✅ Đã điền ${patchedCount} ô và nối thêm ${appendedCount} dòng mới vào bảng Word!`);
      }
      return { patchedCount, appendedCount };
    });
  }

  async function handleComposerDialogMessage(msg) {
    if (!msg || typeof msg !== "object") return false;
    if (msg.type === "INSERT_COMPOSED_DOC") {
      await insertComposedDocToWord(msg.payload || {});
      return true;
    }
    if (msg.type === "REPLACE_SELECTION_OOXML") {
      await replaceSelectionWithMarkdown(msg.payload || {});
      return true;
    }
    if (msg.type === "APPLY_TABLE_FILL_PLAN") {
      await applyTableFillPlanToWord(msg.plan || {});
      return true;
    }
    if (msg.type === "CAPTURE_WORD_SELECTION") {
      await captureWordContextForComposer();
      return true;
    }
    return false;
  }

  PCDT.AiComposerEngine = {
    COMPOSER_WORD_CTX_KEY,
    loadPromptTemplates,
    savePromptTemplates,
    resetDefaultPromptTemplates,
    loadComposerHistory,
    saveHistoryEntry,
    deleteHistoryEntry,
    clearAllHistory,
    splitSafeContextChunks,
    detectRepetitionLoop,
    buildUnitAndDutiesContextBlock,
    resolveRuntimeAiEndpoint,
    streamChatCompletion,
    runComposerWorkflow,
    optimizeDirectivePrompt,
    generateTableFillPlan,
    parseMarkdownTableBlock,
    buildBorderedMarkdownTableXml,
    buildMarkdownBodyXml,
    buildFullComposedDocumentOoxml,
    runVisionOcrOnImages,
    getSavedWordContextForComposer,
    captureWordContextForComposer,
    insertComposedDocToWord,
    replaceSelectionWithMarkdown,
    applyTableFillPlanToWord,
    handleComposerDialogMessage
  };
})(window.PCDT);
