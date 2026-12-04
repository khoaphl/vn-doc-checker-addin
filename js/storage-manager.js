window.PCDT = window.PCDT || {};

(function (PCDT) {
  const DEFAULT_ND30_SETTINGS = {
    fontSize: 13,
    indent: 1.27,
    lineSpacing: 1.15,
    spaceBeforeAfter: 6,
    marginTop: 20,
    marginBottom: 20,
    marginLeft: 30,
    marginRight: 15
  };

  let sessionIgnoredKeys = new Set();

  function saveApiKey() {
    const key = document.getElementById("apiKey").value.trim();
    if (!key) return alert("Vui lòng nhập API Key.");
    localStorage.setItem("gemini_api_key", key);
    PCDT.setStatus("Đã lưu API Key vào trình duyệt.");
  }

  function updateRulesStatusUI() {
    const savedRules = localStorage.getItem("custom_rules_text");
    const savedName = localStorage.getItem("custom_rules_name");
    const statusEl = document.getElementById("rulesStatus");
    const clearBtn = document.getElementById("clearRulesBtn");

    if (statusEl) {
      if (savedRules) {
        statusEl.textContent = `✅ Đang áp dụng: ${savedName || "config/quy-dinh-noi-bo.txt"} (${savedRules.length} ký tự)`;
        statusEl.style.color = "#0f766e";
      } else {
        statusEl.textContent = "Chưa nạp quy định riêng (chỉ dùng chuẩn NĐ 30/2020/NĐ-CP).";
        statusEl.style.color = "#64748b";
      }
    }
    if (clearBtn) {
      clearBtn.style.display = savedRules ? "inline-block" : "none";
    }
  }

  function getInternalRulesInfo() {
    const text = localStorage.getItem("custom_rules_text") || "";
    const filename = localStorage.getItem("custom_rules_name") || "config/quy-dinh-noi-bo.txt";
    return { text, filename, hasRules: Boolean(text.trim()) };
  }

  async function loadInternalRulesFromServer(forceReload = false) {
    const existing = localStorage.getItem("custom_rules_text");
    const isOldPlaceholder =
      typeof existing === "string" &&
      existing.startsWith("# QUY ĐỊNH NỘI BỘ CÔNG TY ĐIỆN LỰC ĐỒNG THÁP (Gửi kèm cho AI Bước 3");
    if (!forceReload && existing !== null && !isOldPlaceholder) {
      return { loaded: true, source: "local", text: existing };
    }
    if (typeof fetch !== "function") {
      return { loaded: false, source: "none", text: existing || "" };
    }
    try {
      const resp = await fetch(`config/quy-dinh-noi-bo.txt?ts=${Date.now()}`, { cache: "no-store" });
      if (resp.ok) {
        const text = (await resp.text()).replace(/^\uFEFF/, "").trim();
        if (text) {
          localStorage.setItem("custom_rules_text", text);
          localStorage.setItem("custom_rules_name", "config/quy-dinh-noi-bo.txt");
          updateRulesStatusUI();
          return { loaded: true, source: "file", text };
        }
      }
    } catch (_e) {}
    return { loaded: false, source: "local", text: existing || "" };
  }

  async function saveInternalRulesText(content, filename = "config/quy-dinh-noi-bo.txt") {
    const clean = String(content || "").trim();
    if (clean) {
      localStorage.setItem("custom_rules_text", clean);
      localStorage.setItem("custom_rules_name", filename || "config/quy-dinh-noi-bo.txt");
    } else {
      localStorage.removeItem("custom_rules_text");
      localStorage.removeItem("custom_rules_name");
    }
    updateRulesStatusUI();

    let savedToDisk = false;
    if (typeof fetch === "function") {
      try {
        const resp = await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "rules", content: clean })
        });
        if (resp.ok) savedToDisk = true;
      } catch (_e) {}
    }
    return { savedToDisk, length: clean.length };
  }

  function handleRulesFileUpload(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const content = (e.target.result || "").trim();
      if (!content) return alert("File quy định đang trống.");
      localStorage.setItem("custom_rules_text", content);
      localStorage.setItem("custom_rules_name", file.name);
      updateRulesStatusUI();
      PCDT.setStatus(`Đã lưu quy định nội bộ từ file ${file.name} vào máy tính.`);
    };
    reader.readAsText(file, "UTF-8");
  }

  function clearCustomRules() {
    localStorage.removeItem("custom_rules_text");
    localStorage.removeItem("custom_rules_name");
    const input = document.getElementById("rulesFileInput");
    if (input) input.value = "";
    updateRulesStatusUI();
  }

  // --- Cơ chế Bỏ qua 2 cấp độ ---
  function getIssueKey(item) {
    const type = item.checkType || item.category || "general";
    const quoteNorm = PCDT.normalizeText(item.quote || "");
    if (quoteNorm) return `${type}::${quoteNorm}`;
    return `${type}::${PCDT.normalizeText(item.issue || "").slice(0, 60)}`;
  }

  function getGlobalIgnoredList() {
    try {
      return JSON.parse(localStorage.getItem("global_ignored_rules") || "[]");
    } catch (e) {
      return [];
    }
  }

  function saveGlobalIgnoredList(list) {
    localStorage.setItem("global_ignored_rules", JSON.stringify(list));
    renderGlobalIgnoreManager();
  }

  function addGlobalIgnoredRule(item, reason) {
    const list = getGlobalIgnoredList();
    const key = getIssueKey(item);
    if (!list.some((r) => r.key === key)) {
      list.push({
        id: Date.now().toString() + Math.random().toString(36).slice(2, 6),
        key,
        quote: item.quote || "",
        issue: item.issue || "",
        reason: reason.trim()
      });
      saveGlobalIgnoredList(list);
    }
  }

  function addSessionIgnoredKey(key) {
    sessionIgnoredKeys.add(key);
    updateRestoreBarUI();
  }

  function isIssueIgnored(item) {
    const key = getIssueKey(item);
    if (sessionIgnoredKeys.has(key)) return true;
    const globalList = getGlobalIgnoredList();
    const quoteNorm = PCDT.normalizeText(item.quote || "");
    return globalList.some(
      (r) => r.key === key || (quoteNorm && r.quote && PCDT.normalizeText(r.quote) === quoteNorm)
    );
  }

  function updateRestoreBarUI() {
    const bar = document.getElementById("restoreBar");
    const textEl = document.getElementById("restoreText");
    if (!bar || !textEl) return;
    const count = sessionIgnoredKeys.size;
    if (count > 0) {
      bar.style.display = "flex";
      textEl.textContent = `Đã bỏ qua ${count} lỗi ở văn bản này.`;
    } else {
      bar.style.display = "none";
    }
  }

  function restoreSessionIgnored() {
    sessionIgnoredKeys.clear();
    updateRestoreBarUI();
    if (PCDT.lastRawGroups && PCDT.renderFilteredGroups) {
      PCDT.renderFilteredGroups(PCDT.lastRawGroups);
      PCDT.setStatus("Đã khôi phục toàn bộ các lỗi đã bỏ qua ở văn bản này.");
    }
  }

  function renderGlobalIgnoreManager() {
    const list = getGlobalIgnoredList();
    const toggleBtn = document.getElementById("toggleGlobalIgnoreBtn");
    const listDiv = document.getElementById("globalIgnoreList");
    const exportBtn = document.getElementById("exportGlobalIgnoreBtn");
    if (!toggleBtn || !listDiv || !exportBtn) return;

    toggleBtn.textContent = `📋 Quản lý danh sách bỏ qua chung (${list.length})`;
    listDiv.innerHTML = "";

    if (list.length === 0) {
      listDiv.innerHTML = `<div class="hint" style="margin-bottom:6px;">Chưa có mục bỏ qua chung nào.</div>`;
      exportBtn.disabled = true;
      exportBtn.style.opacity = "0.5";
      return;
    }

    exportBtn.disabled = false;
    exportBtn.style.opacity = "1";
    list.forEach((rule) => {
      const row = document.createElement("div");
      row.className = "global-item";

      const header = document.createElement("div");
      header.className = "global-item-header";

      const info = document.createElement("div");
      const labelText = rule.quote ? `"${rule.quote}"` : (rule.issue || "").slice(0, 60);
      info.innerHTML = `<strong>${PCDT.escapeHtml(labelText)}</strong><br/><span>Lý do: ${PCDT.escapeHtml(rule.reason)}</span>`;

      const delBtn = document.createElement("button");
      delBtn.className = "global-item-del";
      delBtn.textContent = "🗑️ Xóa";
      delBtn.onclick = () => {
        const updated = getGlobalIgnoredList().filter((r) => r.id !== rule.id);
        saveGlobalIgnoredList(updated);
        if (PCDT.lastRawGroups && PCDT.renderFilteredGroups) {
          PCDT.renderFilteredGroups(PCDT.lastRawGroups);
        }
      };

      header.appendChild(info);
      header.appendChild(delBtn);
      row.appendChild(header);
      listDiv.appendChild(row);
    });
  }

  function exportGlobalIgnoreTxt() {
    const list = getGlobalIgnoredList();
    if (list.length === 0) return alert("Danh sách bỏ qua chung đang trống.");

    const lines = [
      "# DANH SÁCH LƯU Ý BỎ QUA CHUNG (DÙNG CHO WORD ADD-IN RÀ SOÁT VĂN BẢN - PC ĐỒNG THÁP)",
      ""
    ];
    list.forEach((r, idx) => {
      const target = r.quote ? `Cụm từ "${r.quote}"` : `Lỗi "${r.issue}"`;
      lines.push(`${idx + 1}. Không báo lỗi đối với ${target} — Lý do: ${r.reason}`);
    });

    const blob = new Blob([lines.join("\n")], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "luu_y_bo_qua_chung.txt";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  function handleImportGlobalIgnoreTxt(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
      const text = e.target.result || "";
      const lines = text.split(/\r?\n/).map((l) => l.trim()).filter((l) => l && !l.startsWith("#"));
      const currentList = getGlobalIgnoredList();
      let addedCount = 0;

      lines.forEach((line) => {
        let quote = "";
        let issue = "";
        let reason = "";

        const mQuote = line.match(/Cụm từ\s+"([^"]+)"\s*[—\-]+\s*Lý do:\s*(.+)$/i);
        const mIssue = line.match(/Lỗi\s+"([^"]+)"\s*[—\-]+\s*Lý do:\s*(.+)$/i);

        if (mQuote) {
          quote = mQuote[1].trim();
          reason = mQuote[2].trim();
        } else if (mIssue) {
          issue = mIssue[1].trim();
          reason = mIssue[2].trim();
        } else {
          const parts = line.replace(/^\d+\.\s*/, "").split(/\s*[—\-:]\s*/);
          if (parts.length >= 2) {
            quote = parts[0].replace(/^["']|["']$/g, "").trim();
            reason = parts.slice(1).join(" - ").trim();
          } else {
            issue = line.replace(/^\d+\.\s*/, "").trim();
            reason = "Nhập từ file chia sẻ";
          }
        }

        if (!quote && !issue) return;

        const tempItem = { category: "imported", quote, issue };
        const key = getIssueKey(tempItem);
        const quoteNorm = PCDT.normalizeText(quote);

        const isDuplicate = currentList.some(
          (r) => r.key === key || (quoteNorm && r.quote && PCDT.normalizeText(r.quote) === quoteNorm)
        );

        if (!isDuplicate) {
          currentList.push({
            id: Date.now().toString() + Math.random().toString(36).slice(2, 7),
            key,
            quote,
            issue,
            reason
          });
          addedCount++;
        }
      });

      if (addedCount > 0) {
        saveGlobalIgnoredList(currentList);
        if (PCDT.lastRawGroups && PCDT.renderFilteredGroups) {
          PCDT.renderFilteredGroups(PCDT.lastRawGroups);
        }
        PCDT.setStatus(`Đã nhập và gộp thêm ${addedCount} lưu ý mới (đã tự động lọc trùng).`);
      } else {
        PCDT.setStatus("Không có mục mới nào được thêm (các mục trong file đã tồn tại).");
      }
      event.target.value = "";
    };
    reader.readAsText(file, "UTF-8");
  }

  function buildGlobalIgnorePromptSection() {
    const list = getGlobalIgnoredList();
    if (list.length === 0) return "";
    const lines = list.map((r, i) => {
      const target = r.quote ? `"${r.quote}"` : r.issue;
      return `${i + 1}. BỎ QUA (KHÔNG báo lỗi) đối với ${target}. Lý do: ${r.reason}`;
    });
    return `\nCÁC LƯU Ý NGOẠI LỆ DO NGƯỜI DÙNG QUY ĐỊNH (TUYỆT ĐỐI KHÔNG BÁO LỖI TƯƠNG TỰ):\n${lines.join("\n")}\n`;
  }

  // --- Từ điển riêng cho kiểm tra chính tả Offline ---
  function getCustomDict() {
    try {
      const arr = JSON.parse(localStorage.getItem("custom_spell_dict") || "[]");
      return Array.isArray(arr) ? arr : [];
    } catch (e) {
      return [];
    }
  }

  function saveCustomDict(words) {
    localStorage.setItem("custom_spell_dict", JSON.stringify(words));
    renderCustomDictManager();
  }

  function addCustomDictWord(word) {
    const clean = (word || "").trim();
    if (!clean) return false;
    const list = getCustomDict();
    const exists = list.some((w) => w.toLowerCase() === clean.toLowerCase());
    if (exists) return false;
    list.push(clean);
    saveCustomDict(list);
    return true;
  }

  function removeCustomDictWord(word) {
    const list = getCustomDict().filter((w) => w.toLowerCase() !== (word || "").toLowerCase());
    saveCustomDict(list);
  }

  function renderCustomDictManager() {
    const toggleBtn = document.getElementById("toggleCustomDictBtn");
    const listDiv = document.getElementById("customDictList");
    if (!toggleBtn || !listDiv) return;

    const list = getCustomDict();
    toggleBtn.textContent = `📖 Từ điển riêng Offline (${list.length})`;
    listDiv.innerHTML = "";

    if (list.length === 0) {
      listDiv.innerHTML = `<div class="hint" style="margin-bottom:4px;">Chưa có từ riêng nào. Thêm tên riêng, viết tắt đơn vị để bỏ qua khi kiểm tra Offline.</div>`;
      return;
    }

    list.forEach((word) => {
      const chip = document.createElement("span");
      chip.className = "dict-chip";
      chip.innerHTML = `<span>${PCDT.escapeHtml(word)}</span>`;

      const delBtn = document.createElement("button");
      delBtn.className = "dict-chip-del";
      delBtn.title = "Xóa khỏi từ điển riêng";
      delBtn.textContent = "×";
      delBtn.onclick = () => removeCustomDictWord(word);

      chip.appendChild(delBtn);
      listDiv.appendChild(chip);
    });
  }

  // --- Từ điển từ sai cố định (tusai: cặp "từ sai => từ đúng") ---
  function getCustomWrongDict() {
    try {
      const parsed = JSON.parse(localStorage.getItem("custom_wrong_dict_v2") || "[]");
      return Array.isArray(parsed) ? parsed : [];
    } catch (_e) {
      return [];
    }
  }

  function addCustomWrongPair(wrong, right) {
    const w = (wrong || "").trim();
    const r = (right || "").trim();
    if (!w || !r || w.toLowerCase() === r.toLowerCase()) return false;
    const list = getCustomWrongDict();
    const idx = list.findIndex((it) => (it.wrong || "").toLowerCase() === w.toLowerCase());
    if (idx !== -1) list[idx].right = r;
    else list.push({ wrong: w, right: r });
    localStorage.setItem("custom_wrong_dict_v2", JSON.stringify(list));
    renderCustomWrongDictManager();
    return true;
  }

  function removeCustomWrongPair(wrong) {
    const wLower = (wrong || "").toLowerCase();
    const next = getCustomWrongDict().filter((it) => (it.wrong || "").toLowerCase() !== wLower);
    localStorage.setItem("custom_wrong_dict_v2", JSON.stringify(next));
    renderCustomWrongDictManager();
  }

  function renderCustomWrongDictManager() {
    const listDiv = document.getElementById("customWrongDictList");
    const countSpan = document.getElementById("customWrongDictCount");
    if (!listDiv) return;
    const list = getCustomWrongDict();
    if (countSpan) countSpan.textContent = String(list.length);
    listDiv.innerHTML = "";
    if (list.length === 0) {
      listDiv.innerHTML = '<div class="hint">Chưa có cặp từ sai cố định (VD: tên phòng/đơn vị cũ → tên mới).</div>';
      return;
    }
    list.forEach((item) => {
      const chip = document.createElement("span");
      chip.className = "dict-chip";
      chip.style.borderColor = "#fecaca";
      chip.style.background = "#fef2f2";
      chip.style.color = "#991b1b";
      chip.innerHTML = `<span>${PCDT.escapeHtml(item.wrong)} → <strong>${PCDT.escapeHtml(item.right)}</strong></span>`;
      const delBtn = document.createElement("button");
      delBtn.className = "dict-chip-del";
      delBtn.title = "Xóa cặp từ sai cố định";
      delBtn.textContent = "×";
      delBtn.onclick = () => removeCustomWrongPair(item.wrong);
      chip.appendChild(delBtn);
      listDiv.appendChild(chip);
    });
  }

  // --- Cài đặt Chế độ AI (Gemini Online / Ollama Cục bộ / OpenAI-compatible / Chỉ Offline) ---
  const DEFAULT_AI_SETTINGS = {
    provider: "gemini",
    geminiModel: "gemini-2.5-flash",
    ollamaUrl: "http://127.0.0.1:11434",
    ollamaModel: "qwen3:4b",
    openaiUrl: "https://api.openai.com/v1",
    openaiKey: "",
    openaiModel: "gpt-4o-mini",
    temperature: 0.2
  };

  function getAiSettings() {
    try {
      const saved = JSON.parse(localStorage.getItem("pcdt_ai_settings_v2") || "null");
      if (!saved || typeof saved !== "object") return { ...DEFAULT_AI_SETTINGS };
      return { ...DEFAULT_AI_SETTINGS, ...saved };
    } catch (_e) {
      return { ...DEFAULT_AI_SETTINGS };
    }
  }

  function saveAiSettings(settings) {
    const next = { ...getAiSettings(), ...settings };
    localStorage.setItem("pcdt_ai_settings_v2", JSON.stringify(next));
    return next;
  }

  // --- Tri thức Chức năng Nhiệm vụ Phòng/Ban (config/chuc-nang-nhiem-vu.txt) ---
  const DUTIES_STORAGE_KEY = "pcdt_unit_duties_text_v30";

  function getUnitDutiesText() {
    return localStorage.getItem(DUTIES_STORAGE_KEY) || "";
  }

  async function loadUnitDutiesFromServer(forceReload = false) {
    const cur = localStorage.getItem(DUTIES_STORAGE_KEY);
    if (!forceReload && cur !== null && cur.trim()) {
      return { loaded: true, source: "local", text: cur };
    }
    if (typeof fetch !== "function") return { loaded: false, source: "none", text: cur || "" };
    try {
      const resp = await fetch(`config/chuc-nang-nhiem-vu.txt?ts=${Date.now()}`, { cache: "no-store" });
      if (resp.ok) {
        const text = (await resp.text()).replace(/^\uFEFF/, "").trim();
        if (text) {
          localStorage.setItem(DUTIES_STORAGE_KEY, text);
          return { loaded: true, source: "file", text };
        }
      }
    } catch (_e) {}
    return { loaded: false, source: "local", text: cur || "" };
  }

  async function saveUnitDutiesText(content) {
    const clean = String(content || "").trim();
    if (clean) localStorage.setItem(DUTIES_STORAGE_KEY, clean);
    else localStorage.removeItem(DUTIES_STORAGE_KEY);

    let savedToDisk = false;
    if (typeof fetch === "function") {
      try {
        const resp = await fetch("/api/config/save-text", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ kind: "duties", content: clean })
        });
        if (resp.ok) savedToDisk = true;
      } catch (_e) {}
    }
    return { savedToDisk, length: clean.length };
  }

  // --- Xuất / Nhập trọn gói cấu hình hệ thống (Preset .json) ---
  function exportSystemPresetObject() {
    return {
      schema: "pcdt-system-preset-v3.0",
      exportedAt: new Date().toISOString(),
      aiSettings: { ...getAiSettings(), openaiKey: "" },
      userDeptProfile: PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : null,
      privacyShield: PCDT.PrivacyShield ? PCDT.PrivacyShield.getShieldSettings() : null,
      internalRulesText: localStorage.getItem("custom_rules_text") || "",
      unitDutiesText: getUnitDutiesText(),
      promptTemplates: JSON.parse(localStorage.getItem("pcdt_prompt_templates_v30") || "null"),
      customDict: getCustomDict(),
      customWrongDict: getCustomWrongDict(),
      globalIgnoredRules: getGlobalIgnoredList(),
      hierarchy: PCDT.CATALOG_HIERARCHY || [],
      units: PCDT.CATALOG_UNITS || [],
      signers: PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : []
    };
  }

  async function importSystemPresetObject(preset) {
    if (!preset || preset.schema !== "pcdt-system-preset-v3.0") {
      throw new Error("Tệp JSON không đúng định dạng Preset cấu hình PC Đồng Tháp v3.0.");
    }
    if (preset.aiSettings && typeof preset.aiSettings === "object") {
      const curAi = getAiSettings();
      saveAiSettings({ ...preset.aiSettings, openaiKey: preset.aiSettings.openaiKey || curAi.openaiKey });
    }
    if (preset.userDeptProfile && PCDT.saveUserDeptProfile) {
      PCDT.saveUserDeptProfile(preset.userDeptProfile);
    }
    if (preset.privacyShield && PCDT.PrivacyShield) {
      PCDT.PrivacyShield.saveShieldSettings(preset.privacyShield);
    }
    if (typeof preset.internalRulesText === "string") {
      await saveInternalRulesText(preset.internalRulesText);
    }
    if (typeof preset.unitDutiesText === "string") {
      await saveUnitDutiesText(preset.unitDutiesText);
    }
    if (Array.isArray(preset.promptTemplates) && PCDT.AiComposerEngine) {
      await PCDT.AiComposerEngine.savePromptTemplates(preset.promptTemplates);
    }
    if (Array.isArray(preset.customDict)) {
      saveCustomDict(preset.customDict);
    }
    if (Array.isArray(preset.customWrongDict)) {
      localStorage.setItem("custom_wrong_dict_v2", JSON.stringify(preset.customWrongDict));
      renderCustomWrongDictManager();
    }
    if (Array.isArray(preset.globalIgnoredRules)) {
      saveGlobalIgnoredList(preset.globalIgnoredRules);
    }
    if (Array.isArray(preset.hierarchy) && preset.hierarchy.length > 0 && PCDT.applyHierarchyToUnitsAndPersist) {
      if (Array.isArray(preset.units) && preset.units.length > 0) {
        PCDT.CATALOG_UNITS = preset.units;
      }
      await PCDT.applyHierarchyToUnitsAndPersist(preset.hierarchy);
    }
    if (Array.isArray(preset.signers) && preset.signers.length > 0 && PCDT.persistSignersDirectory) {
      await PCDT.persistSignersDirectory(preset.signers);
    }
    return true;
  }

  // --- 8 thông số mặc định NĐ 30 ---
  function getND30Defaults() {
    try {
      const saved = JSON.parse(localStorage.getItem("nd30_default_settings") || "null");
      if (!saved || typeof saved !== "object") return { ...DEFAULT_ND30_SETTINGS };
      return { ...DEFAULT_ND30_SETTINGS, ...saved };
    } catch (e) {
      return { ...DEFAULT_ND30_SETTINGS };
    }
  }

  function saveND30Defaults(settings) {
    localStorage.setItem("nd30_default_settings", JSON.stringify(settings));
  }

  PCDT.DEFAULT_ND30_SETTINGS = DEFAULT_ND30_SETTINGS;
  PCDT.saveApiKey = saveApiKey;
  PCDT.updateRulesStatusUI = updateRulesStatusUI;
  PCDT.getInternalRulesInfo = getInternalRulesInfo;
  PCDT.loadInternalRulesFromServer = loadInternalRulesFromServer;
  PCDT.saveInternalRulesText = saveInternalRulesText;
  PCDT.handleRulesFileUpload = handleRulesFileUpload;
  PCDT.clearCustomRules = clearCustomRules;
  PCDT.getIssueKey = getIssueKey;
  PCDT.getGlobalIgnoredList = getGlobalIgnoredList;
  PCDT.saveGlobalIgnoredList = saveGlobalIgnoredList;
  PCDT.addGlobalIgnoredRule = addGlobalIgnoredRule;
  PCDT.addSessionIgnoredKey = addSessionIgnoredKey;
  PCDT.isIssueIgnored = isIssueIgnored;
  PCDT.updateRestoreBarUI = updateRestoreBarUI;
  PCDT.restoreSessionIgnored = restoreSessionIgnored;
  PCDT.renderGlobalIgnoreManager = renderGlobalIgnoreManager;
  PCDT.exportGlobalIgnoreTxt = exportGlobalIgnoreTxt;
  PCDT.handleImportGlobalIgnoreTxt = handleImportGlobalIgnoreTxt;
  PCDT.buildGlobalIgnorePromptSection = buildGlobalIgnorePromptSection;
  PCDT.getCustomDict = getCustomDict;
  PCDT.addCustomDictWord = addCustomDictWord;
  PCDT.removeCustomDictWord = removeCustomDictWord;
  PCDT.renderCustomDictManager = renderCustomDictManager;
  PCDT.getCustomWrongDict = getCustomWrongDict;
  PCDT.addCustomWrongPair = addCustomWrongPair;
  PCDT.removeCustomWrongPair = removeCustomWrongPair;
  PCDT.renderCustomWrongDictManager = renderCustomWrongDictManager;
  PCDT.getAiSettings = getAiSettings;
  PCDT.saveAiSettings = saveAiSettings;
  PCDT.getUnitDutiesText = getUnitDutiesText;
  PCDT.loadUnitDutiesFromServer = loadUnitDutiesFromServer;
  PCDT.saveUnitDutiesText = saveUnitDutiesText;
  PCDT.exportSystemPresetObject = exportSystemPresetObject;
  PCDT.importSystemPresetObject = importSystemPresetObject;
  PCDT.getND30Defaults = getND30Defaults;
  PCDT.saveND30Defaults = saveND30Defaults;
})(window.PCDT);
