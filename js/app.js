window.PCDT = window.PCDT || {};

(function (PCDT) {
  const STEP_SELECTION_KEY = "pcdt_selected_steps_v2";
  const PILL_SELECTION_KEY = "pcdt_format_pills_v21";
  const DEFAULT_PILLS = {
    margins: true,
    font: true,
    spacing: true,
    align: true,
    punctuation: true,
    pageNum: true,
    cleanBlank: true,
    condense: false,
    cleanMd: false,
    legacyFont: false
  };

  PCDT.lastRawGroups = null;

  try {
    window.addEventListener("storage", (ev) => {
      if (ev.key === "pcdt_cache_bust" && ev.newValue) {
        const u = new URL(window.location.href);
        u.searchParams.set("_cb", String(ev.newValue));
        window.location.replace(u.href);
      }
    });
  } catch (_e) {}

  function updateConnectionBadge() {
    const badge = document.getElementById("connBadge");
    if (!badge) return;
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    if (aiCfg.provider === "ollama") {
      badge.textContent = `Ollama: ${aiCfg.ollamaModel || "local"}`;
      badge.className = "conn-badge conn-ollama";
    } else if (aiCfg.provider === "openai_compat") {
      badge.textContent = `OpenAI: ${aiCfg.openaiModel || "gateway"}`;
      badge.className = "conn-badge conn-online";
    } else if (aiCfg.provider === "offline") {
      badge.textContent = "Offline 100%";
      badge.className = "conn-badge conn-offline";
    } else if (navigator.onLine) {
      badge.textContent = "Gemini Online";
      badge.className = "conn-badge conn-online";
    } else {
      badge.textContent = "Offline";
      badge.className = "conn-badge conn-offline";
    }
    updateTaskpaneShieldPill();
  }

  function updateTaskpaneShieldPill() {
    const pill = document.getElementById("taskpaneShieldPill");
    if (!pill || !PCDT.PrivacyShield) return;
    const cfgShield = PCDT.PrivacyShield.getShieldSettings();
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const active = PCDT.PrivacyShield.isShieldActiveForAiConfig(aiCfg);
    pill.classList.remove("off", "lan");
    if (!cfgShield.enabled) {
      pill.classList.add("off");
      pill.textContent = "🛡️ Ẩn danh: TẮT";
    } else if (active) {
      pill.textContent = "🛡️ Ẩn danh 7 lớp";
    } else {
      pill.classList.add("lan");
      pill.textContent = "🛡️ LAN nội bộ";
    }
  }

  function updateNetworkModeBadge(isOfflineMode, reasonText) {
    const badge = document.getElementById("modeBadge");
    if (!badge) return;
    if (isOfflineMode) {
      badge.style.display = "block";
      badge.className = "mode-badge mode-offline";
      badge.textContent = reasonText || "📴 Chế độ Offline: Đang dùng bộ kiểm tra chính tả 3 lớp cục bộ.";
    } else {
      badge.style.display = "none";
    }
  }

  // --- Quản lý 3 Tab & Sticky Footer đồng bộ ---
  function switchTab(targetPanelId) {
    const tabBtns = document.querySelectorAll(".nav-tab");
    const panels = document.querySelectorAll(".tab-panel");
    tabBtns.forEach((b) => {
      const isAct = b.getAttribute("data-tab") === targetPanelId;
      b.classList.toggle("active", isAct);
      b.setAttribute("aria-selected", isAct ? "true" : "false");
    });
    panels.forEach((p) => {
      p.classList.toggle("active", p.id === targetPanelId);
    });

    const fFmt = document.getElementById("footerFormat");
    const fChk = document.getElementById("footerCheck");
    if (fFmt) fFmt.classList.toggle("active", targetPanelId === "panelFormat");
    if (fChk) fChk.classList.toggle("active", targetPanelId === "panelCheck");
  }

  function initTabs() {
    document.querySelectorAll(".nav-tab").forEach((btn) => {
      btn.onclick = () => switchTab(btn.getAttribute("data-tab"));
    });
    const viewParam = (new URLSearchParams(window.location.search).get("view") || "home").toLowerCase();
    const navTabs = document.getElementById("taskpaneNavTabs");
    const focusBar = document.getElementById("taskpaneFocusBar");
    if (navTabs) navTabs.style.display = "grid";
    if (focusBar) focusBar.style.display = "none";
    if (viewParam === "check") {
      switchTab("panelCheck");
    } else {
      switchTab("panelFormat");
    }
  }

  // --- Quản lý 10 Thẻ Pill Toggle Chuẩn hóa (v2.1) ---
  function getActivePills() {
    const pills = {};
    document.querySelectorAll("#formatPillGrid .pill-toggle").forEach((btn) => {
      const key = btn.getAttribute("data-pill");
      if (key) pills[key] = btn.classList.contains("active");
    });
    return pills;
  }

  function applyPillsStateToUI(stateObj) {
    document.querySelectorAll("#formatPillGrid .pill-toggle").forEach((btn) => {
      const key = btn.getAttribute("data-pill");
      btn.classList.toggle("active", Boolean(stateObj[key]));
    });
    updatePillFooterButton();
  }

  function savePillsState() {
    localStorage.setItem(PILL_SELECTION_KEY, JSON.stringify(getActivePills()));
  }

  function loadPillsState() {
    try {
      const saved = JSON.parse(localStorage.getItem(PILL_SELECTION_KEY) || "null");
      if (saved && typeof saved === "object") {
        applyPillsStateToUI({ ...DEFAULT_PILLS, ...saved });
        return;
      }
    } catch (_e) {}
    applyPillsStateToUI(DEFAULT_PILLS);
  }

  function updatePillFooterButton() {
    const pills = getActivePills();
    const count = Object.values(pills).filter(Boolean).length;
    const btn = document.getElementById("runPillFormatBtn");
    if (!btn) return;
    if (count === 0) {
      btn.textContent = "Chọn ít nhất 1 mục chuẩn hóa";
    } else {
      btn.textContent = `Chuẩn hóa toàn văn bản (${count} mục)`;
    }
  }

  // --- Quản lý Công tắc chọn độc lập 3 bước ---
  function getSelectedSteps() {
    const s1 = document.getElementById("chkStep1")?.checked ?? true;
    const s2 = document.getElementById("chkStep2")?.checked ?? true;
    const s3 = document.getElementById("chkStep3")?.checked ?? true;
    return { s1, s2, s3 };
  }

  function saveSelectedSteps() {
    localStorage.setItem(STEP_SELECTION_KEY, JSON.stringify(getSelectedSteps()));
  }

  function loadSelectedSteps() {
    try {
      const saved = JSON.parse(localStorage.getItem(STEP_SELECTION_KEY) || "null");
      if (saved && typeof saved === "object") {
        if (document.getElementById("chkStep1")) document.getElementById("chkStep1").checked = !!saved.s1;
        if (document.getElementById("chkStep2")) document.getElementById("chkStep2").checked = !!saved.s2;
        if (document.getElementById("chkStep3")) document.getElementById("chkStep3").checked = !!saved.s3;
      }
    } catch (_e) {}
    updateStepSelectorUI();
  }

  function updateStepSelectorUI() {
    const { s1, s2, s3 } = getSelectedSteps();
    const activeNames = [];
    if (s1) activeNames.push("B1");
    if (s2) activeNames.push("B2");
    if (s3) activeNames.push("B3");

    document.getElementById("chipStep1")?.classList.toggle("checked", s1);
    document.getElementById("chipStep2")?.classList.toggle("checked", s2);
    document.getElementById("chipStep3")?.classList.toggle("checked", s3);

    const summary = document.getElementById("selectedStepsSummary");
    if (summary) summary.textContent = `${activeNames.length}/3 bước`;

    const btnText = document.getElementById("runCheckBtnText");
    if (btnText) {
      if (activeNames.length === 3) {
        btnText.textContent = "Kiểm tra theo quy trình (3 bước)";
      } else if (activeNames.length > 0) {
        btnText.textContent = `Kiểm tra (${activeNames.length} bước: ${activeNames.join(", ")})`;
      } else {
        btnText.textContent = "Vui lòng chọn ít nhất 1 bước";
      }
    }
  }

  // --- Quản lý 4 Khối Văn bản (Profiles), 2 Cấp Ban Hành, Thông số & Danh bạ Người ký ---
  function updateIssuingPreviewTag(info) {
    const tag = document.getElementById("issuingPreviewTag");
    if (!tag || !info) return;
    const code = info.codeSuffix ? `Số: .../${info.codeSuffix}` : "";
    const lastRec = (info.recipients || "")
      .split(/\r?\n/)
      .map((s) => s.trim())
      .filter(Boolean)
      .slice(-1)[0] || "";
    tag.textContent = `${info.agencyName || ""} · ${code}${lastRec ? " · " + lastRec : ""}`;
  }

  function populateLevelsAndUnitsUI(profileId, activeLevelId, activeUnitId) {
    const def = PCDT.getProfileDefinition(profileId);
    const lvlSel = document.getElementById("issueLevelSelect");
    const unitSel = document.getElementById("pcdtPresetSelect");
    const unitLbl = document.getElementById("pcdtUnitSelectLabel");
    const delBtn = document.getElementById("btnDeleteCustomPreset");

    const levels = def.levels || [{ id: "company", label: def.name }];
    const chosenLevel = levels.some((l) => l.id === activeLevelId) ? activeLevelId : levels[0].id;

    if (lvlSel) {
      lvlSel.innerHTML = "";
      levels.forEach((l) => {
        const opt = document.createElement("option");
        opt.value = l.id;
        opt.textContent = l.label;
        lvlSel.appendChild(opt);
      });
      lvlSel.value = chosenLevel;
    }

    if (unitLbl) {
      if (profileId === "pcdt" && chosenLevel === "company") {
        unitLbl.textContent = "Phòng/Ban tham mưu (ghép /PCĐT-<Mã>) & Quốc hiệu:";
      } else if (profileId === "pcdt" && chosenLevel === "dept") {
        unitLbl.textContent = "Phòng/Ban ban hành (cấp Phòng) & Quốc hiệu:";
      } else if (profileId === "pcdt" && chosenLevel === "unit") {
        unitLbl.textContent = "Đơn vị trực thuộc & Quốc hiệu:";
      } else {
        unitLbl.textContent = "Đơn vị ban hành / Mẫu tự lưu & Quốc hiệu:";
      }
    }

    if (unitSel) {
      unitSel.innerHTML = "";
      const options = PCDT.getUnitOptionsForLevel(profileId, chosenLevel);
      const groups = {};
      options.forEach((o) => {
        if (!groups[o.group]) groups[o.group] = [];
        groups[o.group].push(o);
      });
      Object.keys(groups).forEach((gName) => {
        const og = document.createElement("optgroup");
        og.label = gName;
        groups[gName].forEach((o) => {
          const opt = document.createElement("option");
          opt.value = o.id;
          opt.textContent = o.label;
          og.appendChild(opt);
        });
        unitSel.appendChild(og);
      });

      const hasActive = options.some((o) => o.id === activeUnitId);
      if (hasActive) {
        unitSel.value = activeUnitId;
      } else if (options.length > 0) {
        unitSel.value = options[0].id;
      }

      if (delBtn) {
        delBtn.style.display = String(unitSel.value || "").startsWith("custom:") ? "inline-flex" : "none";
      }
    }
  }

  function loadTemplateOptionsToUI() {
    const opts = PCDT.getTemplateOptions();
    const setVal = (id, v) => {
      const el = document.getElementById(id);
      if (el) el.value = String(v);
    };
    setVal("tplDateModeSelect", opts.dateMode || "today");
    setVal("tplHeaderFontSelect", opts.headerFontSize || 12);
    setVal("tplHeaderRatioSelect", opts.headerLeftRatio || 41.5);
    setVal("tplSignBlanksSelect", opts.signatureBlankLines || 4);
  }

  function saveTemplateOptionsFromUI() {
    const opts = PCDT.saveTemplateOptions({
      dateMode: document.getElementById("tplDateModeSelect")?.value || "today",
      headerFontSize: Number(document.getElementById("tplHeaderFontSelect")?.value) || 12,
      headerLeftRatio: Number(document.getElementById("tplHeaderRatioSelect")?.value) || 41.5,
      signatureBlankLines: Number(document.getElementById("tplSignBlanksSelect")?.value) || 4
    });
    PCDT.setStatus(
      `✅ Đã lưu thông số chèn (${opts.dateMode === "blank" ? "Ngày trống D-Office" : "Ngày hôm nay"}, ${opts.headerFontSize}pt, ${opts.signatureBlankLines} dòng ký).`
    );
  }

  let editingTaskpaneSignerId = null;
  const APPROVAL_LEADER_KEY = "pcdt_approval_leader_v24";

  function loadApprovalSettingsToUI() {
    try {
      const saved = JSON.parse(localStorage.getItem(APPROVAL_LEADER_KEY) || "null");
      if (saved && typeof saved === "object") {
        const roleEl = document.getElementById("approvalRoleSelect");
        const nameEl = document.getElementById("approvalNameInput");
        if (roleEl && saved.role) roleEl.value = saved.role;
        if (nameEl && typeof saved.name === "string") nameEl.value = saved.name;
      }
    } catch (_e) {}
  }

  function saveApprovalSettingsFromUI() {
    const role = document.getElementById("approvalRoleSelect")?.value || "Phó Giám đốc";
    const name = (document.getElementById("approvalNameInput")?.value || "").trim();
    localStorage.setItem(APPROVAL_LEADER_KEY, JSON.stringify({ role, name }));
  }

  function getApprovalOptionsFromUI() {
    const enabled = Boolean(document.getElementById("chkIncludeApproval")?.checked);
    const role = document.getElementById("approvalRoleSelect")?.value || "Phó Giám đốc";
    const name = (document.getElementById("approvalNameInput")?.value || "").trim();
    return { enabled, role, name };
  }

  function resetTaskpaneSignerEditMode() {
    editingTaskpaneSignerId = null;
    const tIn = document.getElementById("newSignerTitleInput");
    const nIn = document.getElementById("newSignerNameInput");
    const addBtn = document.getElementById("btnAddSigner");
    const cancelBtn = document.getElementById("btnCancelEditSigner");
    if (tIn) tIn.value = "";
    if (nIn) nIn.value = "";
    if (addBtn) addBtn.textContent = "+ Thêm";
    if (cancelBtn) cancelBtn.style.display = "none";
  }

  function renderSignersDirectoryUI() {
    const signers = PCDT.getSignersDirectory();
    const sel = document.getElementById("signerPresetSelect");
    const approvalSel = document.getElementById("approvalPresetSelect");
    const listDiv = document.getElementById("signersDirList");

    if (sel) {
      const prev = sel.value;
      sel.innerHTML = "";
      const defOpt = document.createElement("option");
      defOpt.value = "";
      defOpt.textContent = "Theo cấu hình đơn vị đang chọn";
      sel.appendChild(defOpt);
      signers.forEach((s) => {
        const opt = document.createElement("option");
        opt.value = s.id;
        opt.textContent = s.label;
        sel.appendChild(opt);
      });
      if (Array.from(sel.options).some((o) => o.value === prev)) sel.value = prev;
    }

    if (approvalSel) {
      approvalSel.innerHTML = '<option value="">— Chọn nhanh từ Danh bạ người ký —</option>';
      signers.forEach((s) => {
        const opt = document.createElement("option");
        opt.value = s.id;
        opt.textContent = s.label;
        approvalSel.appendChild(opt);
      });
    }

    if (listDiv) {
      listDiv.innerHTML = "";
      signers.forEach((s) => {
        const chip = document.createElement("span");
        chip.className = "dict-chip";
        if (s.id === editingTaskpaneSignerId) {
          chip.style.borderColor = "#0b63ce";
          chip.style.background = "#eff6ff";
        }
        chip.innerHTML = `<span>${PCDT.escapeHtml(s.label)}</span>`;

        const editBtn = document.createElement("button");
        editBtn.className = "dict-chip-del";
        editBtn.style.color = "#0b63ce";
        editBtn.title = "Chỉnh sửa người ký";
        editBtn.textContent = "✎";
        editBtn.onclick = () => {
          editingTaskpaneSignerId = s.id;
          document.getElementById("newSignerTitleInput").value = (s.title || "").replace(/\r?\n/g, "|");
          document.getElementById("newSignerNameInput").value = s.name || "";
          document.getElementById("btnAddSigner").textContent = "💾 Lưu";
          document.getElementById("btnCancelEditSigner").style.display = "inline-flex";
          document.getElementById("newSignerTitleInput").focus();
          renderSignersDirectoryUI();
        };

        const del = document.createElement("button");
        del.className = "dict-chip-del";
        del.title = "Xóa người ký khỏi danh bạ";
        del.textContent = "×";
        del.onclick = () => {
          if (editingTaskpaneSignerId === s.id) resetTaskpaneSignerEditMode();
          PCDT.removeSignerFromDirectory(s.id);
          renderSignersDirectoryUI();
          PCDT.setStatus("Đã xóa mục khỏi danh bạ người ký.");
        };
        chip.appendChild(editBtn);
        chip.appendChild(del);
        listDiv.appendChild(chip);
      });
    }
  }

  function loadProfileToUI(profileId) {
    const id = profileId || PCDT.getActiveProfileId();
    PCDT.setActiveProfileId(id);
    const def = PCDT.getProfileDefinition(id);
    const info = PCDT.getProfileUserInfo(id);

    const sel = document.getElementById("profileSelect");
    if (sel) sel.value = id;

    const tag = document.getElementById("toolsProfileTag");
    if (tag) tag.textContent = def.shortName;
    const chkBadge = document.getElementById("checkProfileBadge");
    if (chkBadge) chkBadge.textContent = def.shortName;

    populateLevelsAndUnitsUI(id, info.issueLevel || "company", info.unitId || "");
    updateIssuingPreviewTag(info);

    const setVal = (elId, val) => {
      const el = document.getElementById(elId);
      if (el) el.value = val || "";
    };
    setVal("profParentAgency", info.parentAgency);
    setVal("profAgencyName", info.agencyName);
    setVal("profLocation", info.location);
    setVal("profCodeSuffix", info.codeSuffix);
    setVal("profDecisionSuffix", info.decisionSuffix);
    setVal("profAuthorityTitle", info.authorityTitle);
    setVal("profSignerTitle", info.signerTitle);
    setVal("profSignerName", info.signerName);
    setVal("profRecipients", info.recipients);
  }

  function readProfileFormFields() {
    const getVal = (elId) => (document.getElementById(elId)?.value || "").trim();
    return {
      issueLevel: document.getElementById("issueLevelSelect")?.value || "company",
      unitId: document.getElementById("pcdtPresetSelect")?.value || "",
      parentAgency: getVal("profParentAgency"),
      agencyName: getVal("profAgencyName"),
      location: getVal("profLocation") || "Địa danh",
      codeSuffix: getVal("profCodeSuffix"),
      decisionSuffix: getVal("profDecisionSuffix"),
      authorityTitle: getVal("profAuthorityTitle"),
      signerTitle: getVal("profSignerTitle"),
      signerName: getVal("profSignerName"),
      recipients: getVal("profRecipients")
    };
  }

  function saveProfileFormFromUI() {
    const id = PCDT.getActiveProfileId();
    const updated = PCDT.saveProfileUserInfo(id, readProfileFormFields());
    updateIssuingPreviewTag(updated);
    PCDT.setStatus("✅ Đã lưu thông tin cơ quan, ký hiệu & người ký!");
  }

  function exportTemplateConfigJson() {
    const bundle = PCDT.exportTemplateConfigBundle();
    const blob = new Blob([JSON.stringify(bundle, null, 2)], { type: "application/json;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "pcdt_cau_hinh_the_thuc_v2.json";
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    PCDT.setStatus("✅ Đã xuất tệp cấu hình thể thức & danh bạ (.json)!");
  }

  function handleImportTemplateConfigJson(event) {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const parsed = JSON.parse(e.target.result || "{}");
        PCDT.importTemplateConfigBundle(parsed);
        loadTemplateOptionsToUI();
        renderSignersDirectoryUI();
        loadProfileToUI(PCDT.getActiveProfileId());
        PCDT.setStatus("✅ Đã nhập thành công cấu hình thể thức, mẫu đơn vị & danh bạ người ký!");
      } catch (err) {
        alert("Lỗi khi nhập tệp JSON: " + err.message);
      } finally {
        event.target.value = "";
      }
    };
    reader.readAsText(file, "utf-8");
  }

  // --- Quản lý Tóm tắt Tab 3 & Cấu hình AI (v2.5) ---
  function syncAiSettingsUI() {
    const cfg = PCDT.getAiSettings();
    const provSel = document.getElementById("aiProviderSelect");
    if (provSel) provSel.value = cfg.provider || "gemini";

    const sumEl = document.getElementById("aiConfigSummaryText");
    if (sumEl) {
      if (cfg.provider === "ollama") {
        sumEl.textContent = `🖥️ Ollama cục bộ: ${cfg.ollamaModel || "qwen3:4b"} (${cfg.ollamaUrl || "http://127.0.0.1:11434"}).`;
      } else if (cfg.provider === "openai_compat") {
        sumEl.textContent = `🌐 OpenAI-compatible: ${cfg.openaiModel || "gpt-4o-mini"} (${cfg.openaiUrl || ""}).`;
      } else if (cfg.provider === "offline") {
        sumEl.textContent = "📴 Chế độ Chỉ Offline: Bước 2 dùng từ điển tiếng Việt 3 lớp + tusai, không gửi dữ liệu ra mạng.";
      } else {
        const hasKey = Boolean((localStorage.getItem("gemini_api_key") || "").trim());
        sumEl.textContent = hasKey
          ? `☁️ Gemini Online (${cfg.geminiModel || "gemini-2.5-flash"}): Đã lưu API Key.`
          : "⚠️ Gemini Online: Chưa nhập API Key (bấm 'AI & Key' ở trên để nhập).";
      }
    }
    updateConnectionBadge();
  }

  function renderTaskpaneUserRoleSwitcher() {
    const wrap = document.getElementById("taskpaneUserRoleWrap");
    const sel = document.getElementById("taskpaneUserRoleSel");
    const lbl = document.getElementById("taskpaneUserRoleNameLbl");
    if (!wrap || !sel) return;
    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
    const roles = PCDT.getUserRoles ? PCDT.getUserRoles() : [];
    if (roles.length === 0) {
      wrap.style.display = "none";
      sel.innerHTML = "";
      return;
    }
    const active = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    wrap.style.display = "flex";
    if (lbl) {
      const shortName = String(prof.userName || "").trim().split(/\s+/).slice(-2).join(" ");
      lbl.textContent = shortName ? `👤 ${shortName}:` : "👤 Vai trò:";
    }
    sel.innerHTML =
      roles
        .map((r) => {
          const prefix = r.isPrimary ? "⭐ " : "";
          const code = r.saveCode ? ` (${r.saveCode})` : "";
          let unitName = r.unitName || "";
          if (!unitName && PCDT.resolveIssuingInfo) {
            try {
              unitName = PCDT.resolveIssuingInfo(r.profileId || r.orgGroup || "pcdt", r.level || "company", r.unitId).agencyName || "";
            } catch (_e) {}
          }
          const unitPart = unitName ? ` — ${unitName}` : "";
          return `<option value="${r.id}">${prefix}${r.roleTitle || r.unitId}${unitPart}${code}</option>`;
        })
        .join("") + `<option value="__other__">✏️ Với vai trò khác...</option>`;
    sel.value = prof.customRoleActive ? "__other__" : active ? active.id : roles[0].id;
  }

  function renderTab3SummaryUI() {
    const homeEl = document.getElementById("homeDeptStatusText");
    if (homeEl && PCDT.getUserDeptSummaryText) {
      homeEl.textContent = `⭐ ${PCDT.getUserDeptSummaryText()}`;
    }
    renderTaskpaneUserRoleSwitcher();
    if (PCDT.updateRulesStatusUI) PCDT.updateRulesStatusUI();
    const dictEl = document.getElementById("dictSummaryText");
    if (dictEl) {
      const td = PCDT.getCustomDict ? PCDT.getCustomDict().length : 0;
      const ts = PCDT.getCustomWrongDict ? PCDT.getCustomWrongDict().length : 0;
      const ig = PCDT.getGlobalIgnoredList ? PCDT.getGlobalIgnoredList().length : 0;
      dictEl.textContent = `Từ điển riêng: ${td} từ đúng (tudung) · ${ts} từ sai (tusai) · ${ig} bỏ qua chung.`;
    }
    syncAiSettingsUI();
  }

  function applyHomeSignerAndApprovalToUI() {
    if (!PCDT.getUserDeptProfile) return;
    const prof = PCDT.getUserDeptProfile();
    if (!prof.configured) return;

    const sigSel = document.getElementById("signerPresetSelect");
    if (sigSel && prof.defaultSignerId && Array.from(sigSel.options).some((o) => o.value === prof.defaultSignerId)) {
      sigSel.value = prof.defaultSignerId;
    }

    const chk = document.getElementById("chkIncludeApproval");
    const box = document.getElementById("approvalLeaderBox");
    if (chk) {
      chk.checked = Boolean(prof.defaultApprovalEnabled);
      if (box) box.style.display = chk.checked ? "block" : "none";
    }
    loadApprovalSettingsToUI();
  }

  // --- Preview QR & Đọc tiền nhanh ---
  function updateQrPreview() {
    const text = (document.getElementById("qrTextInput")?.value || "").trim();
    const fgColor = document.getElementById("qrColorSelect")?.value || "#000000";
    const wrap = document.getElementById("qrPreviewWrap");
    const img = document.getElementById("qrPreviewImg");
    if (!wrap || !img) return;

    if (!text) {
      wrap.style.display = "none";
      return;
    }
    try {
      img.src = PCDT.renderQrToCanvasDataUrl(text, { fgColor, scale: 6 });
      wrap.style.display = "flex";
    } catch (err) {
      wrap.style.display = "none";
      PCDT.setStatus("⚠️ " + err.message);
    }
  }

  function updateVndQuickPreview() {
    const val = (document.getElementById("vndQuickInput")?.value || "").trim();
    const box = document.getElementById("vndQuickPreview");
    if (!box) return;
    if (!val) {
      box.style.display = "none";
      return;
    }
    const words = PCDT.readVndAmountToWords(val);
    if (words) {
      box.textContent = `Bằng chữ: ${words}.`;
      box.style.display = "block";
    } else {
      box.style.display = "none";
    }
  }

  // --- Render Kết quả rà soát ---
  function renderFilteredGroups(rawGroups, docTypeLabel, statusOverride) {
    const filteredGroups = rawGroups.map((g) => ({
      ...g,
      items: (g.items || []).filter((item) => !PCDT.isIssueIgnored(item))
    }));

    const totalVisible = filteredGroups.reduce((sum, g) => sum + g.items.length, 0);
    PCDT.updateRestoreBarUI();

    if (totalVisible === 0) {
      document.getElementById("results").innerHTML = "";
      PCDT.setStatus(
        statusOverride ||
          (docTypeLabel
            ? `Hoàn tất kiểm tra (${docTypeLabel})! Không có lỗi mới.`
            : "Không có lỗi nào cần rà soát.")
      );
    } else {
      PCDT.setStatus(
        statusOverride ||
          (docTypeLabel
            ? `Hoàn tất (${docTypeLabel})! Còn ${totalVisible} lỗi cần rà soát.`
            : `Còn ${totalVisible} lỗi cần rà soát.`)
      );
      renderGroupedIssues(filteredGroups);
    }
  }

  function renderGroupedIssues(groups) {
    const container = document.getElementById("results");
    container.innerHTML = "";

    const allVisibleItems = [];
    groups.forEach((g) => {
      if (g.items && g.items.length > 0) allVisibleItems.push(...g.items);
    });

    if (allVisibleItems.length > 0) {
      const quickBar = document.createElement("div");
      quickBar.className = "io-row";
      quickBar.style.cssText = "margin-bottom: 8px; gap: 6px;";

      const highlightBtn = document.createElement("button");
      highlightBtn.className = "btn-secondary";
      highlightBtn.style.cssText = "font-size: 11px; padding: 6px 8px;";
      highlightBtn.textContent = "🖍 Đánh dấu lỗi trên Word";
      highlightBtn.onclick = () => PCDT.toggleHighlightIssuesInWord(allVisibleItems, highlightBtn);
      quickBar.appendChild(highlightBtn);

      const fixableCount = allVisibleItems.filter((it) => it.replacement && it.replacement !== it.quote).length;
      if (fixableCount > 0) {
        const fixAllBtn = document.createElement("button");
        fixAllBtn.className = "btn-fix";
        fixAllBtn.style.cssText = "font-size: 11px; padding: 6px 8px; margin-top: 0;";
        fixAllBtn.textContent = `⚡ Sửa nhanh (${fixableCount})`;
        fixAllBtn.onclick = async () => {
          const activeFixBtns = Array.from(
            container.querySelectorAll(".issue-item:not(.issue-fixed) .btn-fix")
          ).filter((b) => !b.disabled && b.textContent.includes("Sửa tự động"));
          if (activeFixBtns.length === 0) return;
          fixAllBtn.disabled = true;
          for (let i = 0; i < activeFixBtns.length; i++) {
            fixAllBtn.textContent = `⏳ Đang sửa (${i + 1}/${activeFixBtns.length})...`;
            await activeFixBtns[i].onclick();
          }
          fixAllBtn.textContent = "✅ Đã sửa nhanh";
        };
        quickBar.appendChild(fixAllBtn);
      }

      container.appendChild(quickBar);
    }

    function updateAllCounts() {
      const remainingTotal = container.querySelectorAll(".issue-item:not(.issue-fixed)").length;
      if (remainingTotal === 0) {
        PCDT.setStatus("Tuyệt vời! Toàn bộ các lỗi đã được sửa hoặc bỏ qua.");
      } else {
        PCDT.setStatus(`Còn lại ${remainingTotal} lỗi chưa xử lý.`);
      }
    }

    groups.forEach((group) => {
      if (!group.items || group.items.length === 0) return;

      const groupWrapper = document.createElement("div");
      groupWrapper.className = "result-group";

      const header = document.createElement("div");
      header.className = `group-header ${group.headerClass}`;

      const titleSpan = document.createElement("span");
      titleSpan.textContent = group.title;

      const countBadge = document.createElement("span");
      countBadge.className = "group-count";
      countBadge.textContent = `${group.items.length} lỗi`;

      header.appendChild(titleSpan);
      header.appendChild(countBadge);
      groupWrapper.appendChild(header);

      const listContainer = document.createElement("div");
      header.onclick = () => {
        listContainer.style.display = listContainer.style.display === "none" ? "block" : "none";
      };

      function updateGroupCount() {
        const unfixed = listContainer.querySelectorAll(".issue-item:not(.issue-fixed)").length;
        const totalCards = listContainer.querySelectorAll(".issue-item").length;
        if (totalCards === 0) {
          groupWrapper.remove();
        } else if (unfixed === 0) {
          countBadge.textContent = "✅ Đã xong";
        } else {
          countBadge.textContent = `${unfixed} lỗi`;
        }
        updateAllCounts();
      }

      group.items.forEach((item) => {
        const card = document.createElement("div");
        card.className = "card issue-item";

        const quoteEl = document.createElement("span");
        quoteEl.className = "quote";
        quoteEl.textContent = `"${item.quote || "Cấu hình trang / Toàn văn bản"}"`;

        const issueEl = document.createElement("div");
        issueEl.innerHTML = `<strong>Lỗi:</strong> `;
        issueEl.appendChild(document.createTextNode(item.issue));

        const sugEl = document.createElement("div");
        sugEl.innerHTML = `<strong>Đề xuất:</strong> `;
        sugEl.appendChild(document.createTextNode(item.suggestion));

        const recheckMsg = document.createElement("div");
        recheckMsg.className = "recheck-msg";
        recheckMsg.style.display = "none";

        card.appendChild(quoteEl);
        card.appendChild(issueEl);
        card.appendChild(sugEl);

        const btnGroup = document.createElement("div");
        btnGroup.className = "btn-group";

        function markCardAsFixed(msgText) {
          card.classList.add("issue-fixed");
          recheckMsg.textContent = `✅ Đã sửa: ${msgText}`;
          recheckMsg.style.color = "#15803d";
          recheckMsg.style.display = "block";
          updateGroupCount();
        }

        if (item.quote) {
          const locateBtn = document.createElement("button");
          locateBtn.className = "btn-locate";
          locateBtn.textContent = "📍 Đến vị trí";
          locateBtn.onclick = () => PCDT.navigateToIssue(item.quote);
          btnGroup.appendChild(locateBtn);
        }

        if (item.quote || item.checkType) {
          const recheckBtn = document.createElement("button");
          recheckBtn.className = "btn-recheck";
          recheckBtn.textContent = "🔄 Kiểm tra lại";
          recheckBtn.onclick = async () => {
            recheckBtn.textContent = "⏳ Đang kiểm tra...";
            recheckBtn.disabled = true;
            try {
              const res = await PCDT.recheckSingleIssue(item);
              if (res.fixed) {
                recheckBtn.textContent = "✅ Đã sửa";
                recheckBtn.style.background = "#16a34a";
                markCardAsFixed(res.message);
              } else {
                recheckBtn.textContent = "🔄 Kiểm tra lại";
                recheckBtn.disabled = false;
                if (card.classList.contains("issue-fixed")) {
                  card.classList.remove("issue-fixed");
                  updateGroupCount();
                }
                const fixBtnEl = card.querySelector(".btn-fix");
                if (fixBtnEl && fixBtnEl.textContent.includes("Đã sửa")) {
                  fixBtnEl.disabled = false;
                  fixBtnEl.textContent = "✏️ Sửa tự động";
                  fixBtnEl.style.background = "";
                }
                recheckMsg.textContent = `⚠️ Chưa xong: ${res.message}`;
                recheckMsg.style.color = "#b45309";
                recheckMsg.style.display = "block";
              }
            } catch (err) {
              recheckBtn.textContent = "🔄 Kiểm tra lại";
              recheckBtn.disabled = false;
              recheckMsg.textContent = `Lỗi kiểm tra: ${err.message}`;
              recheckMsg.style.color = "#991b1b";
              recheckMsg.style.display = "block";
            }
          };
          btnGroup.appendChild(recheckBtn);
        }

        if (item.quote) {
          const commentBtn = document.createElement("button");
          commentBtn.className = "btn-comment";
          commentBtn.textContent = "💬 Gắn Comment";
          commentBtn.onclick = () =>
            PCDT.insertWordComment(item.quote, `[${group.title}] ${item.issue}\n👉 Đề xuất: ${item.suggestion}`);
          btnGroup.appendChild(commentBtn);

          if (item.replacement && item.replacement !== item.quote) {
            const fixBtn = document.createElement("button");
            fixBtn.className = "btn-fix";
            fixBtn.textContent = "✏️ Sửa tự động";
            fixBtn.onclick = async () =>
              await PCDT.applyAutoFix(item.quote, item.replacement, fixBtn, () =>
                markCardAsFixed("Đã sửa tự động trực tiếp trong văn bản.")
              );
            btnGroup.appendChild(fixBtn);
          }
        }

        const ignoreBox = document.createElement("div");
        ignoreBox.className = "ignore-box";
        ignoreBox.style.display = "none";

        const ignoreTitle = document.createElement("div");
        ignoreTitle.className = "ignore-box-title";
        ignoreTitle.textContent = "Chọn phạm vi bỏ qua:";
        ignoreBox.appendChild(ignoreTitle);

        const ignoreOpts = document.createElement("div");
        ignoreOpts.className = "btn-group";

        const thisDocBtn = document.createElement("button");
        thisDocBtn.className = "btn-ignore";
        thisDocBtn.textContent = "📄 Bỏ qua cho văn bản này";
        thisDocBtn.onclick = () => {
          PCDT.addSessionIgnoredKey(PCDT.getIssueKey(item));
          card.remove();
          updateGroupCount();
        };

        const allDocBtn = document.createElement("button");
        allDocBtn.className = "btn-fix";
        allDocBtn.textContent = "🌐 Bỏ qua cho các văn bản khác";

        const reasonArea = document.createElement("div");
        reasonArea.className = "ignore-reason-area";
        reasonArea.style.display = "none";

        const reasonInput = document.createElement("input");
        reasonInput.type = "text";
        reasonInput.placeholder = "Nhập lý do (VD: Tên viết tắt ngành điện)...";

        const saveGlobalBtn = document.createElement("button");
        saveGlobalBtn.className = "btn-primary";
        saveGlobalBtn.style.padding = "6px";
        saveGlobalBtn.style.fontSize = "11.5px";
        saveGlobalBtn.textContent = "💾 Lưu lý do & Bỏ qua chung";
        saveGlobalBtn.onclick = () => {
          const reason = reasonInput.value.trim();
          if (!reason) return alert("Vui lòng nhập lý do để AI hiểu và áp dụng cho các văn bản sau.");
          PCDT.addGlobalIgnoredRule(item, reason);
          card.remove();
          updateGroupCount();
        };

        allDocBtn.onclick = () => {
          reasonArea.style.display = reasonArea.style.display === "block" ? "none" : "block";
          if (reasonArea.style.display === "block") reasonInput.focus();
        };

        reasonArea.appendChild(reasonInput);
        reasonArea.appendChild(saveGlobalBtn);
        ignoreOpts.appendChild(thisDocBtn);
        ignoreOpts.appendChild(allDocBtn);
        ignoreBox.appendChild(ignoreOpts);
        ignoreBox.appendChild(reasonArea);

        const ignoreBtn = document.createElement("button");
        ignoreBtn.className = "btn-ignore";
        ignoreBtn.textContent = "✖ Bỏ qua";
        ignoreBtn.onclick = () => {
          ignoreBox.style.display = ignoreBox.style.display === "block" ? "none" : "block";
        };
        btnGroup.appendChild(ignoreBtn);

        card.appendChild(btnGroup);
        card.appendChild(ignoreBox);
        card.appendChild(recheckMsg);
        listContainer.appendChild(card);
      });

      groupWrapper.appendChild(listContainer);
      container.appendChild(groupWrapper);
    });
  }

  // --- Đồng bộ giao diện với 2 file Danh mục CSV (config/danh-muc-don-vi.csv & danh-muc-loai-van-ban.csv) ---
  function populateDocTypesFromCatalog() {
    const types = PCDT.CATALOG_DOC_TYPES || [];
    if (types.length === 0) return;

    const docSel = document.getElementById("docTypeSelect");
    if (docSel) {
      const prev = docSel.value || "auto";
      docSel.innerHTML = '<option value="auto">⚡ Tự động nhận diện loại văn bản</option>';
      types.forEach((t) => {
        const opt = document.createElement("option");
        opt.value = t.ten_loai;
        opt.textContent = t.ma_viet_tat.length > 0 ? `${t.ten_loai} (${t.ma_viet_tat.join("/")})` : t.ten_loai;
        docSel.appendChild(opt);
      });
      if (Array.from(docSel.options).some((o) => o.value === prev)) docSel.value = prev;
    }

    const tplSel = document.getElementById("tplDocTypeSelect");
    if (tplSel) {
      const prevTpl = tplSel.value;
      tplSel.innerHTML = '<option value="3_CAN_CU">📌 3 Căn cứ nền tảng (Quy định hiện hành)</option>';
      types
        .filter((t) => t.ten_loai !== "Văn bản hành chính khác")
        .forEach((t, idx) => {
          const opt = document.createElement("option");
          opt.value = `TPL:${t.ten_loai}`;
          opt.textContent = `${idx + 1}. Khung ${t.ten_loai} đầy đủ`;
          tplSel.appendChild(opt);
        });
      types
        .filter((t) => t.co_ten_loai_tren_vb)
        .forEach((t) => {
          const opt = document.createElement("option");
          opt.value = `TITLE:${t.ten_loai}`;
          opt.textContent = `Chỉ chèn Tên loại: ${t.ten_loai.toUpperCase()}`;
          tplSel.appendChild(opt);
        });
      const optVv = document.createElement("option");
      optVv.value = "TITLE:Công văn";
      optVv.textContent = "Chỉ chèn Trích yếu: V/v ...";
      tplSel.appendChild(optVv);
      if (Array.from(tplSel.options).some((o) => o.value === prevTpl)) tplSel.value = prevTpl;
    }
  }

  async function refreshCatalogUI(forceReload = false) {
    if (!PCDT.loadOrgCatalog) return;
    const meta = await PCDT.loadOrgCatalog(forceReload);
    populateProfilesFromStandards();
    populateDocTypesFromCatalog();
    populateUrgencyMarksUI();
    loadProfileToUI(PCDT.getActiveProfileId());

    const stEl = document.getElementById("catalogStatusText");
    const resetBtn = document.getElementById("btnResetCsvOverride");
    if (stEl) {
      if (meta.source === "local-override") {
        stEl.textContent = `✅ Đang dùng CSV nạp tay (${meta.unitCount} đơn vị · ${meta.docTypeCount} loại văn bản).`;
      } else if (meta.source === "csv") {
        stEl.textContent = `✅ Đã nạp trực tiếp từ config/*.csv (${meta.unitCount} đơn vị · ${meta.docTypeCount} loại văn bản).`;
      } else {
        stEl.textContent = "ℹ️ Đang dùng danh mục tích hợp sẵn (không đọc được config/*.csv).";
      }
    }
    if (resetBtn) {
      resetBtn.style.display = meta.source === "local-override" ? "inline-flex" : "none";
    }
  }

  function populateProfilesFromStandards() {
    if (!PCDT.getAllStandards) return;
    const allStds = PCDT.getAllStandards();
    const icons = { pcdt: "⚡", dang: "🚩", doan: "🔵", congdoan: "🤝" };
    const ids = Object.keys(allStds);

    const profSel = document.getElementById("profileSelect");
    if (profSel) {
      const prev = profSel.value || PCDT.getActiveProfileId();
      profSel.innerHTML = "";
      ids.forEach((id) => {
        const s = allStds[id];
        const opt = document.createElement("option");
        opt.value = id;
        opt.textContent = `${icons[id] || "📌"} ${s.name}`;
        profSel.appendChild(opt);
      });
      if (ids.includes(prev)) profSel.value = prev;
    }

    const chkSel = document.getElementById("checkProfileSelect");
    if (chkSel) {
      const prevChk = chkSel.value || "auto";
      chkSel.innerHTML = '<option value="auto">⚡ Tự động nhận diện khối (PCĐT / Đảng / Đoàn / Công đoàn)</option>';
      ids.forEach((id) => {
        const s = allStds[id];
        const opt = document.createElement("option");
        opt.value = id;
        opt.textContent = `${icons[id] || "📌"} ${s.name}`;
        chkSel.appendChild(opt);
      });
      if (prevChk === "auto" || ids.includes(prevChk)) chkSel.value = prevChk;
    }
  }

  function populateUrgencyMarksUI() {
    if (!PCDT.getUrgencyMarks) return;
    const sel = document.getElementById("urgencyMarkSelect");
    if (!sel) return;
    const prev = sel.value;
    const marks = PCDT.getUrgencyMarks();
    sel.innerHTML = "";
    marks.forEach((m) => {
      const opt = document.createElement("option");
      opt.value = m.label;
      opt.textContent = m.note ? `${m.label} — ${m.note}` : m.label;
      sel.appendChild(opt);
    });
    if (Array.from(sel.options).some((o) => o.value === prev)) sel.value = prev;
  }

  function openPageSetupDialog() {
    try {
      const url = new URL("page-setup-dialog.html?v=37", window.location.href).href;
      Office.context.ui.displayDialogAsync(
        url,
        { height: 76, width: 68, displayInIframe: false },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            PCDT.setStatus("⚠️ Không mở được cửa sổ Căn lề A4: " + (asyncResult.error?.message || ""));
            return;
          }
          const dialog = asyncResult.value;
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}
            if (msg.type === "APPLY_PAGE_SETUP" && msg.config) {
              await PCDT.applyPageSetupConfig(msg.config);
              try { dialog.close(); } catch (_e) {}
            } else if (msg.type === "CLOSE_DIALOG") {
              try { dialog.close(); } catch (_e) {}
            }
          });
        }
      );
    } catch (err) {
      PCDT.setStatus("Lỗi mở cửa sổ Căn lề A4: " + err.message);
    }
  }

  function openTemplateGalleryDialog(mode = "gallery", isFull = false) {
    try {
      const safeMode = ["gallery", "internal", "approval", "header", "signature"].includes(mode) ? mode : "gallery";
      const baseSize = safeMode === "approval" || safeMode === "header" || safeMode === "signature" ? { height: 76, width: 64 } : { height: 84, width: 82 };
      const size = isFull ? { height: 100, width: 100 } : baseSize;
      const url = new URL(`template-gallery.html?mode=${safeMode}&fs=${isFull ? 1 : 0}&v=38`, window.location.href).href;
      Office.context.ui.displayDialogAsync(
        url,
        { ...size, displayInIframe: false },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            PCDT.setStatus("⚠️ Không mở được hộp thoại Mẫu / Thể thức: " + (asyncResult.error?.message || ""));
            return;
          }
          const dialog = asyncResult.value;
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}
            if (msg.type === "INSERT_QD739" && msg.code) {
              if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
              await PCDT.insertQd739Template(msg.code, msg.opts || {});
              try { dialog.close(); } catch (_e) {}
            } else if (msg.type === "INSERT_HEADER") {
              if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
              await PCDT.insertHeaderBlock(msg.profileId || PCDT.getActiveProfileId(), msg.docType || "Công văn", msg.infoOverride || null);
              try { dialog.close(); } catch (_e) {}
            } else if (msg.type === "INSERT_SIGNATURE") {
              if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
              await PCDT.insertSignatureAndRecipientBlock(msg.profileId || PCDT.getActiveProfileId(), msg.docType || "Công văn", msg.recipientsOverride || null, msg.signerOverride || null, null, msg.teamSigners || null);
              try { dialog.close(); } catch (_e) {}
            } else if (msg.type === "INSERT_APPROVAL" && Array.isArray(msg.approvers)) {
              if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
              await PCDT.insertMultiLeadershipApprovalBlocks(
                PCDT.getActiveProfileId(),
                msg.approvers,
                msg.blankLines || 11
              );
              try { dialog.close(); } catch (_e) {}
            } else if (msg.type === "TOGGLE_FULLSCREEN") {
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => openTemplateGalleryDialog(safeMode, !isFull), 220);
            } else if (msg.type === "CLOSE_DIALOG") {
              try { dialog.close(); } catch (_e) {}
            }
          });
        }
      );
    } catch (err) {
      PCDT.setStatus("Lỗi mở Thư viện Mẫu QĐ 739: " + err.message);
    }
  }

  function openPageNumberDialog() {
    try {
      const url = new URL("page-number-dialog.html?v=42", window.location.href).href;
      Office.context.ui.displayDialogAsync(url, { height: 70, width: 46, displayInIframe: false }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return;
        const dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
          let msg = {};
          try { msg = JSON.parse(arg.message || "{}"); } catch (_e) {}
          if (msg.type === "APPLY_PAGE_NUMBERS") {
            const out = PCDT.applyPageNumbersCustom
              ? await PCDT.applyPageNumbersCustom(msg.options || {})
              : { ok: false, error: "Chưa nạp applyPageNumbersCustom." };
            if (out && out.ok) {
              try { dlg.close(); } catch (_e) {}
            } else {
              try { localStorage.setItem("pcdt_pn_result", JSON.stringify(out)); } catch (_e) {}
            }
          } else if (msg.type === "REMOVE_PAGE_NUMBERS" && PCDT.removePageNumbers) {
            await PCDT.removePageNumbers();
            try { dlg.close(); } catch (_e) {}
          } else if (msg.type === "CLOSE_DIALOG") {
            try { dlg.close(); } catch (_e) {}
          }
        });
      });
    } catch (err) {
      PCDT.setStatus("Lỗi mở Thiết lập đánh số trang: " + err.message);
    }
  }

  async function openMoneyDialog() {
    try {
      let sel = "";
      if (PCDT.getWordSelectionText) sel = await PCDT.getWordSelectionText();
      const q = sel ? `&amount=${encodeURIComponent(sel)}` : "";
      const url = new URL(`money-dialog.html?v=41${q}`, window.location.href).href;
      Office.context.ui.displayDialogAsync(url, { height: 38, width: 42, displayInIframe: false }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return;
        const dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
          let msg = {};
          try { msg = JSON.parse(arg.message || "{}"); } catch (_e) {}
          if (msg.type === "APPLY_MONEY_TO_TEXT" && PCDT.convertSelectedVndToWords) {
            await PCDT.convertSelectedVndToWords(msg.mode || "append");
            try { dlg.close(); } catch (_e) {}
          } else if (msg.type === "CLOSE_DIALOG") {
            try { dlg.close(); } catch (_e) {}
          }
        });
      });
    } catch (err) {
      PCDT.setStatus("Lỗi mở Chuyển số tiền sang chữ: " + err.message);
    }
  }

  async function openQrCustomDialog() {
    try {
      let sel = "";
      if (PCDT.getWordSelectionText) sel = await PCDT.getWordSelectionText();
      const q = sel ? `&text=${encodeURIComponent(sel)}` : "";
      const url = new URL(`qr-dialog.html?v=41${q}`, window.location.href).href;
      Office.context.ui.displayDialogAsync(url, { height: 78, width: 64, displayInIframe: false }, (res) => {
        if (res.status !== Office.AsyncResultStatus.Succeeded) return;
        const dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
          let msg = {};
          try { msg = JSON.parse(arg.message || "{}"); } catch (_e) {}
          if (msg.type === "INSERT_CUSTOM_QR" && PCDT.insertCustomQrToWord) {
            await PCDT.insertCustomQrToWord({ dataUrl: msg.dataUrl, sizeCm: msg.sizeCm });
            try { dlg.close(); } catch (_e) {}
          } else if (msg.type === "CLOSE_DIALOG") {
            try { dlg.close(); } catch (_e) {}
          }
        });
      });
    } catch (err) {
      PCDT.setStatus("Lỗi mở Tạo mã QR tùy biến: " + err.message);
    }
  }

  function openSystemSettingsDialog(tabName = "general", opts = {}) {
    try {
      const safeTab = ["general", "theme", "org", "signers", "ai", "rules"].includes(tabName) ? tabName : "general";
      const isFull = Boolean(opts && opts.isFull);
      const url = new URL(`system-settings.html?tab=${safeTab}&fs=${isFull ? 1 : 0}&v=54`, window.location.href).href;
      let returned = false;
      let suppressReturn = false;
      const maybeReturnParent = () => {
        if (returned || suppressReturn) return;
        returned = true;
        if (opts && opts.returnTo === "ai-composer") {
          setTimeout(() => openAiComposerDialog(isFull), 220);
        }
      };
      const size = isFull ? { height: 100, width: 100 } : { height: 84, width: 82 };
      Office.context.ui.displayDialogAsync(
        url,
        { ...size, displayInIframe: false },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            PCDT.setStatus("⚠️ Không mở được Cài đặt Hệ thống: " + (asyncResult.error?.message || ""));
            return;
          }
          const dialog = asyncResult.value;
          if (Office.EventType && Office.EventType.DialogEventReceived && typeof dialog.addEventHandler === "function") {
            try {
              dialog.addEventHandler(Office.EventType.DialogEventReceived, () => maybeReturnParent());
            } catch (_e) {}
          }
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}
            if (msg.type === "SYSTEM_SETTINGS_SAVED") {
              await refreshCatalogUI(true);
              renderSignersDirectoryUI();
              applyHomeSignerAndApprovalToUI();
              renderTab3SummaryUI();
              PCDT.setStatus(
                msg.savedRulesToDisk
                  ? "✅ Đã đồng bộ Cài đặt Hệ thống & ghi config/quy-dinh-noi-bo.txt!"
                  : "✅ Đã cập nhật Cài đặt Hệ thống & Hồ sơ người dùng!"
              );
            } else if (msg.type === "TOGGLE_FULLSCREEN") {
              suppressReturn = true;
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => openSystemSettingsDialog(safeTab, { ...opts, isFull: !isFull }), 220);
            } else if (msg.type === "CLOSE_DIALOG") {
              try { dialog.close(); } catch (_e) {}
              maybeReturnParent();
            }
          });
        }
      );
    } catch (err) {
      PCDT.setStatus("Lỗi mở Cài đặt Hệ thống: " + err.message);
    }
  }

  function openSettingsStudioDialog() {
    try {
      const url = new URL("settings-studio.html?v=56", window.location.href).href;
      Office.context.ui.displayDialogAsync(
        url,
        { height: 85, width: 85, displayInIframe: false },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            PCDT.setStatus("⚠️ Không mở được Studio cài đặt: " + (asyncResult.error?.message || ""));
            return;
          }
          const dialog = asyncResult.value;
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}
            if (msg.type === "STUDIO_SAVED") {
              await refreshCatalogUI(true);
              renderSignersDirectoryUI();
              PCDT.setStatus(
                msg.savedToDisk
                  ? "✅ Đã đồng bộ cài đặt Studio & ghi xuống config/*.csv!"
                  : "✅ Đã cập nhật cài đặt Studio trên bảng điều khiển!"
              );
            } else if (msg.type === "CLOSE_DIALOG") {
              try { dialog.close(); } catch (_e) {}
            }
          });
        }
      );
    } catch (err) {
      PCDT.setStatus("Lỗi mở Studio cài đặt: " + err.message);
    }
  }

  async function openAiComposerDialog(isFull = false) {
    try {
      if (PCDT.AiComposerEngine && PCDT.AiComposerEngine.captureWordContextForComposer) {
        await PCDT.AiComposerEngine.captureWordContextForComposer();
      }
      const url = new URL(`ai-composer.html?fs=${isFull ? 1 : 0}&v=55`, window.location.href).href;
      const size = isFull ? { height: 100, width: 100 } : { height: 88, width: 90 };
      Office.context.ui.displayDialogAsync(
        url,
        { ...size, displayInIframe: false },
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            PCDT.setStatus("⚠️ Không mở được Trợ lý Soạn thảo AI: " + (asyncResult.error?.message || ""));
            return;
          }
          const dialog = asyncResult.value;
          const replyChild = (obj) => {
            try {
              if (dialog && typeof dialog.messageChild === "function") {
                dialog.messageChild(JSON.stringify(obj));
              }
            } catch (_e) {}
          };
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}
            if (msg.type === "CAPTURE_WORD_SELECTION" && PCDT.AiComposerEngine) {
              const ctx = await PCDT.AiComposerEngine.captureWordContextForComposer();
              replyChild({ type: "WORD_CONTEXT", ctx });
            } else if (
              (msg.type === "INSERT_COMPOSED_DOC" || msg.type === "REPLACE_SELECTION_OOXML" || msg.type === "APPLY_TABLE_FILL_PLAN") &&
              PCDT.AiComposerEngine
            ) {
              try {
                await PCDT.AiComposerEngine.handleComposerDialogMessage(msg);
                replyChild({ type: "ACTION_RESULT", ok: true, message: "✅ Đã cập nhật vào tài liệu Word!" });
              } catch (err) {
                replyChild({ type: "ACTION_RESULT", ok: false, message: "Lỗi khi ghi vào Word: " + err.message });
              }
            } else if (msg.type === "TOGGLE_FULLSCREEN") {
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => openAiComposerDialog(!isFull), 220);
            } else if (msg.type === "OPEN_SYSTEM_SETTINGS") {
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => openSystemSettingsDialog(msg.tab || "ai", { returnTo: msg.returnTo || "ai-composer", isFull }), 220);
            } else if (msg.type === "CLOSE_DIALOG") {
              try { dialog.close(); } catch (_e) {}
            }
          });
        }
      );
    } catch (err) {
      PCDT.setStatus("Lỗi mở Trợ lý Soạn thảo AI: " + err.message);
    }
  }
  // --- QUY TRÌNH KIỂM TRA 3 BƯỚC LINH HOẠT ---
  async function runSequentialCheck() {
    const { s1, s2, s3 } = getSelectedSteps();
    if (!s1 && !s2 && !s3) {
      PCDT.setStatus("⚠️ Vui lòng chọn ít nhất 1 bước (B1, B2 hoặc B3).");
      return;
    }

    const apiKey = (localStorage.getItem("gemini_api_key") || "").trim();
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };

    const runBtn = document.getElementById("runCheckBtn");
    const resultsDiv = document.getElementById("results");
    const checkProfileSelect = document.getElementById("checkProfileSelect");
    const docTypeSelect = document.getElementById("docTypeSelect");
    const docTypeHint = document.getElementById("docTypeHint");

    runBtn.disabled = true;
    resultsDiv.innerHTML = "";
    PCDT.resetStepsUI();
    updateNetworkModeBadge(false);

    try {
      // Tự tải lại danh mục CSV mới nhất mỗi khi chạy kiểm tra (sửa Excel xong bấm kiểm tra là ăn ngay!)
      if (PCDT.loadOrgCatalog) {
        await PCDT.loadOrgCatalog(true);
      }

      PCDT.setStatus("Đang đọc nội dung văn bản...");
      const rawText = await Word.run(async (context) => {
        return await PCDT.extractCleanDocumentText(context);
      });

      if (!rawText.trim()) {
        PCDT.setStatus("Văn bản đang trống.");
        runBtn.disabled = false;
        return;
      }

      // 1. Tự động nhận diện Hệ thống / Khối văn bản (PCĐT / Đoàn / Đảng / Công đoàn)
      const selectedCheckProfile = checkProfileSelect ? checkProfileSelect.value : "auto";
      let activeProfile = selectedCheckProfile;
      let autoProfileNote = "";
      if (selectedCheckProfile === "auto") {
        const detected = PCDT.detectProfileFromDocument
          ? PCDT.detectProfileFromDocument(rawText)
          : { profileId: "pcdt", reason: "" };
        activeProfile = detected.profileId;
        autoProfileNote = "tự nhận diện ";
      }
      const profileDef = PCDT.getProfileDefinition(activeProfile);
      const chkBadge = document.getElementById("checkProfileBadge");
      if (chkBadge) chkBadge.textContent = profileDef.shortName;

      // 2. Nhận diện Loại văn bản (từ CSV loại văn bản + dự phòng AI)
      let docType = docTypeSelect.value;
      if (docType === "auto") {
        docType = await PCDT.detectDocumentType(apiKey, rawText);
        if (Array.from(docTypeSelect.options).some((o) => o.value === docType)) {
          docTypeSelect.value = docType;
        }
        docTypeHint.innerHTML = `✅ Đã nhận diện: <strong>${PCDT.escapeHtml(docType)}</strong> · Khối (${autoProfileNote}<strong>${PCDT.escapeHtml(profileDef.shortName)}</strong>).`;
      } else {
        docTypeHint.innerHTML = `Đang kiểm tra: <strong>${PCDT.escapeHtml(docType)}</strong> · Khối (${autoProfileNote}<strong>${PCDT.escapeHtml(profileDef.shortName)}</strong>).`;
      }

      let fullText = rawText;
      let step1Issues = [];
      let step2Issues = [];
      let step3Issues = [];
      let usedOfflineStep2 = false;
      let offlineReason = "";
      let skippedStep3Note = "";

      if (s1) {
        PCDT.setStepState(1, "active");
        PCDT.setStatus(`Bước 1: Kiểm tra kỹ thuật (${profileDef.shortName})...`);
        const res1 = await PCDT.runStep1TechnicalAndHardRules(docType, activeProfile);
        fullText = res1.fullText || rawText;
        step1Issues = res1.step1Issues || [];
        PCDT.setStepState(1, "done");
      } else {
        PCDT.setStepState(1, "skipped");
        const p1 = document.getElementById("step1Pill");
        if (p1) p1.textContent = "B1. Đã tắt";
      }

      if (s2) {
        PCDT.setStepState(2, "active");
        const canCallAi =
          aiCfg.provider === "ollama" ||
          (aiCfg.provider === "openai_compat" && navigator.onLine) ||
          (aiCfg.provider === "gemini" && navigator.onLine && !!apiKey);

        if (aiCfg.provider === "offline") {
          usedOfflineStep2 = true;
          offlineReason = "📴 Chế độ Chỉ Offline: Bước 2 dùng Từ điển 3 lớp + tusai.";
        } else if (!canCallAi) {
          usedOfflineStep2 = true;
          offlineReason = !navigator.onLine
            ? "📴 Đang mất mạng: Bước 2 chạy Chính tả Offline (3 lớp)."
            : "🔑 Chưa nhập API Key: Bước 2 chạy Chính tả Offline (3 lớp).";
        } else {
          try {
            const [aiSpellIssues, localRuleIssues] = await Promise.all([
              PCDT.runStep2Spelling(apiKey, fullText),
              PCDT.runStep2OfflineSpelling(fullText, { rulesOnly: true })
            ]);
            const seenNormQuotes = new Set(aiSpellIssues.map((it) => PCDT.normalizeText(it.quote || "")));
            step2Issues = [...aiSpellIssues];
            for (const rIss of localRuleIssues) {
              const nq = PCDT.normalizeText(rIss.quote || "");
              if (nq && !seenNormQuotes.has(nq)) {
                seenNormQuotes.add(nq);
                step2Issues.push(rIss);
              }
            }
          } catch (aiErr) {
            usedOfflineStep2 = true;
            const engineName = aiCfg.provider === "ollama" ? "Ollama Cục bộ" : "Gemini AI";
            offlineReason = `⚠️ Lỗi ${engineName} (${aiErr.message}). Đã chuyển sang Chính tả Offline (3 lớp).`;
          }
        }

        if (usedOfflineStep2) {
          updateNetworkModeBadge(true, offlineReason);
          step2Issues = await PCDT.runStep2OfflineSpelling(fullText);
        }
        PCDT.setStepState(2, "done");
      } else {
        PCDT.setStepState(2, "skipped");
        const p2 = document.getElementById("step2Pill");
        if (p2) p2.textContent = "B2. Đã tắt";
      }

      if (s3) {
        const canRunStep3 =
          aiCfg.provider === "ollama" ||
          (aiCfg.provider === "openai_compat" && navigator.onLine) ||
          (aiCfg.provider === "gemini" && navigator.onLine && !!apiKey);

        if (aiCfg.provider === "offline" || !canRunStep3) {
          PCDT.setStepState(3, "skipped");
          const p3 = document.getElementById("step3Pill");
          if (p3) p3.textContent = "B3. Bỏ qua (Offline)";
          skippedStep3Note = "Bước 3 tạm bỏ qua (Offline/chưa có API Key).";
        } else {
          PCDT.setStepState(3, "active");
          try {
            step3Issues = await PCDT.runStep3FormatAndValidity(apiKey, fullText, docType, activeProfile);
            PCDT.setStepState(3, "done");
          } catch (step3Err) {
            PCDT.setStepState(3, "skipped");
            const p3 = document.getElementById("step3Pill");
            if (p3) p3.textContent = "B3. Lỗi kết nối";
            skippedStep3Note = `Bước 3 lỗi kết nối (${step3Err.message}).`;
            updateNetworkModeBadge(true, `⚠️ ${skippedStep3Note}`);
          }
        }
      } else {
        PCDT.setStepState(3, "skipped");
        const p3 = document.getElementById("step3Pill");
        if (p3) p3.textContent = "B3. Đã tắt";
      }

      const step2EngineTag = usedOfflineStep2
        ? "(Offline 3 lớp)"
        : aiCfg.provider === "ollama"
        ? `(Ollama: ${aiCfg.ollamaModel})`
        : aiCfg.provider === "openai_compat"
        ? `(${aiCfg.openaiModel || "OpenAI-compat"})`
        : "(Gemini AI)";

      PCDT.lastRawGroups = [
        {
          id: "group-tech",
          title: `📐 Nhóm 1: Kỹ thuật & Thể thức (${profileDef.shortName})`,
          headerClass: "group-tech",
          items: step1Issues
        },
        {
          id: "group-spell",
          title: `✍️ Nhóm 2: Chính tả & Ngôn ngữ ${step2EngineTag}`,
          headerClass: "group-spell",
          items: step2Issues
        },
        {
          id: "group-valid",
          title: `⚖️ Nhóm 3: Thể thức & Hợp lệ (${docType})`,
          headerClass: "group-valid",
          items: step3Issues
        }
      ];

      const ranNames = [s1 ? "B1" : null, s2 ? "B2" : null, s3 ? "B3" : null].filter(Boolean).join(", ");
      const totalUnfiltered = step1Issues.length + step2Issues.length + step3Issues.length;
      const customSummary = skippedStep3Note
        ? `Hoàn tất (${ranNames} — ${docType}). ${skippedStep3Note}`
        : totalUnfiltered === 0
        ? `✅ Hoàn tất (${ranNames} — ${docType})! Không phát hiện lỗi.`
        : `Hoàn tất (${ranNames} — ${docType})! Phát hiện lỗi cần rà soát.`;

      renderFilteredGroups(PCDT.lastRawGroups, docType, customSummary);
    } catch (err) {
      PCDT.setStatus("Có lỗi xảy ra: " + err.message);
    } finally {
      runBtn.disabled = false;
    }
  }

  Office.onReady(async (info) => {
    if (info.host === Office.HostType.Word) {
      initTabs();
      if (PCDT.loadOrgCatalog) {
        await PCDT.loadOrgCatalog(true);
      }
      if (PCDT.loadInternalRulesFromServer) {
        await PCDT.loadInternalRulesFromServer(false);
      }
      // Mỗi lần mở mới Word: tự áp dụng Phòng ban mặc định của người dùng (trong phiên vẫn đổi tạm sang phòng/khối khác được)
      try {
        if (!sessionStorage.getItem("pcdt_session_dept_initialized_v25")) {
          if (PCDT.applyUserDeptDefaultsForSession) {
            PCDT.applyUserDeptDefaultsForSession();
          }
          sessionStorage.setItem("pcdt_session_dept_initialized_v25", "1");
        }
      } catch (_e) {}

      await refreshCatalogUI(false);
      loadTemplateOptionsToUI();
      loadApprovalSettingsToUI();
      renderSignersDirectoryUI();
      applyHomeSignerAndApprovalToUI();
      loadPillsState();
      loadSelectedSteps();
      renderTab3SummaryUI();

      // --- Tab 3: Tóm tắt Cài đặt & Nút mở cửa sổ Hệ thống / Studio ---
      const bindClick = (id, fn) => { const el = document.getElementById(id); if (el) el.onclick = fn; };
      const bindEvent = (id, ev, fn) => { const el = document.getElementById(id); if (el) el[ev] = fn; };
      bindClick("btnOpenSysSettingsFromTab3", () => openSystemSettingsDialog("general"));
      bindClick("btnTab3SysGeneral", () => openSystemSettingsDialog("general"));
      bindClick("btnTab3SysAi", () => openSystemSettingsDialog("ai"));
      bindClick("btnTab3SysRules", () => openSystemSettingsDialog("rules"));
      bindClick("btnOpenStudioFromTab3", openSettingsStudioDialog);
      bindClick("btnReloadCsvCatalog", async () => {
        await refreshCatalogUI(true);
        renderTab3SummaryUI();
        PCDT.setStatus(`🔄 Đã nạp lại danh mục CSV (${PCDT.CATALOG_META.unitCount} đơn vị · ${PCDT.CATALOG_META.docTypeCount} loại văn bản)!`);
      });
      bindClick("btnResetCsvOverride", async () => {
        PCDT.clearCsvOverrides();
        await refreshCatalogUI(true);
        renderTab3SummaryUI();
        PCDT.setStatus("↺ Đã khôi phục đọc trực tiếp từ thư mục config/*.csv!");
      });
      document.getElementById("checkProfileSelect").onchange = (e) => {
        const v = e.target.value;
        const chkBadge = document.getElementById("checkProfileBadge");
        if (!chkBadge) return;
        if (v === "auto") {
          chkBadge.textContent = "Tự nhận diện";
        } else {
          chkBadge.textContent = PCDT.getProfileDefinition(v).shortName;
        }
      };

      PCDT.loadND30DefaultsToUI();
      updateConnectionBadge();
      window.addEventListener("online", updateConnectionBadge);
      window.addEventListener("offline", updateConnectionBadge);

      // Thanh mở nhanh Trợ lý Soạn thảo AI & Công tắc Bảo mật 7 lớp
      const btnOpenComposer = document.getElementById("btnOpenAiComposer");
      if (btnOpenComposer) btnOpenComposer.onclick = openAiComposerDialog;
      const btnShieldPill = document.getElementById("taskpaneShieldPill");
      if (btnShieldPill) {
        btnShieldPill.onclick = () => {
          if (!PCDT.PrivacyShield) return;
          const cur = PCDT.PrivacyShield.getShieldSettings();
          const next = PCDT.PrivacyShield.saveShieldSettings({ enabled: !cur.enabled });
          updateTaskpaneShieldPill();
          PCDT.setStatus(next.enabled ? "🛡️ Đã BẬT Bảo mật ẩn danh 7 lớp trước khi gửi Cloud AI." : "⚠️ Đã TẮT Bảo mật ẩn danh 7 lớp.");
        };
      }
      const userRoleSel = document.getElementById("taskpaneUserRoleSel");
      if (userRoleSel) {
        userRoleSel.onchange = async () => {
          const val = userRoleSel.value;
          if (PCDT.setActiveUserRole) PCDT.setActiveUserRole(val);
          renderTaskpaneUserRoleSwitcher();
          await refreshCatalogUI(false);
          applyHomeSignerAndApprovalToUI();
          renderTab3SummaryUI();
          if (val === "__other__") {
            const sigSel = document.getElementById("signerPresetSelect");
            if (sigSel) sigSel.value = "";
            PCDT.setStatus("✏️ Đã chuyển sang chế độ Với vai trò khác — bạn có thể chọn hoặc nhập tay chức danh ký.");
          } else {
            const active = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
            if (active) PCDT.setStatus(`👤 Đã chuyển sang vai trò: ${active.roleTitle}${active.saveCode ? ` (Lưu: ${active.saveCode})` : ""}`);
          }
        };
      }
      window.addEventListener("storage", async (ev) => {
        if (ev.key === "pcdt_privacy_shield_v30" || ev.key === "pcdt_ai_settings_v2" || ev.key === "gemini_api_key") {
          updateConnectionBadge();
        }
        if (ev.key === "pcdt_user_dept_profile_v25") {
          renderTaskpaneUserRoleSwitcher();
          await refreshCatalogUI(false);
          applyHomeSignerAndApprovalToUI();
          renderTab3SummaryUI();
        }
      });

      // --- Tab 1: Chuẩn hóa & Mẫu ---
      document.getElementById("profileSelect").onchange = (e) => loadProfileToUI(e.target.value);

      bindClick("btnOpenPageSetup", openPageSetupDialog);
      bindClick("btnOpenSettingsStudio", openSettingsStudioDialog);
      bindClick("toggleNd30ConfigBtn", () => {
        const panel = document.getElementById("nd30ParamsCollapsible");
        if (panel) panel.style.display = panel.style.display === "block" ? "none" : "block";
      });
      bindClick("toggleProfileEditorBtn", () => {
        const panel = document.getElementById("profileEditorPanel");
        if (panel) panel.style.display = panel.style.display === "block" ? "none" : "block";
      });

      // 10 Pill Toggle Chips + Tất cả / Mặc định / Bỏ chọn
      document.querySelectorAll("#formatPillGrid .pill-toggle").forEach((btn) => {
        btn.onclick = () => {
          btn.classList.toggle("active");
          savePillsState();
          updatePillFooterButton();
        };
      });
      document.getElementById("pillSelectAll").onclick = () => {
        const allOn = {};
        Object.keys(DEFAULT_PILLS).forEach((k) => (allOn[k] = true));
        applyPillsStateToUI(allOn);
        savePillsState();
      };
      document.getElementById("pillSelectDefault").onclick = () => {
        applyPillsStateToUI(DEFAULT_PILLS);
        savePillsState();
      };
      document.getElementById("pillSelectNone").onclick = () => {
        const allOff = {};
        Object.keys(DEFAULT_PILLS).forEach((k) => (allOff[k] = false));
        applyPillsStateToUI(allOff);
        savePillsState();
      };
      const btnQuickPage = document.getElementById("btnQuickPageNumNd30");
      if (btnQuickPage) btnQuickPage.onclick = () => openPageNumberDialog();
      const btnQuickPoint = document.getElementById("btnQuickPointNd30");
      if (btnQuickPoint) btnQuickPoint.onclick = () => PCDT.applyVietnamesePointNumbering && PCDT.applyVietnamesePointNumbering();

      // Sticky Footer Tab 1
      document.getElementById("runPillFormatBtn").onclick = async () => {
        const btn = document.getElementById("runPillFormatBtn");
        btn.disabled = true;
        try {
          await PCDT.applyPillFormatND30({
            profileId: PCDT.getActiveProfileId(),
            pills: getActivePills(),
            printLayout: document.getElementById("printLayoutSelect").value
          });
        } finally {
          btn.disabled = false;
        }
      };
      document.getElementById("btnFooterSel").onclick = PCDT.formatSelectionND30;
      document.getElementById("btnFooterScan").onclick = () => {
        document.getElementById("nd30ParamsCollapsible").style.display = "block";
        PCDT.scanFormatND30();
      };
      document.getElementById("btnFooterCleanAi").onclick = () => PCDT.cleanMarkdownAndBlankLines();

      // Khung Quét kỹ thuật NĐ 30 & Lưu mặc định
      document.getElementById("confirmFormatBtn").onclick = PCDT.applySelectedFormatND30;
      document.getElementById("saveFormatDefaultsBtn").onclick = PCDT.saveND30DefaultsFromUI;
      document.getElementById("closeFormatPanelBtn").onclick = () => {
        document.getElementById("formatReviewPanel").style.display = "none";
      };

      // Bộ chọn 2 cấp độ ban hành + 4 Hàng Chèn Thể thức
      const applySelectedLevelAndUnit = () => {
        const pid = PCDT.getActiveProfileId();
        const lvl = document.getElementById("issueLevelSelect").value;
        const unitId = document.getElementById("pcdtPresetSelect").value;
        const resolved = PCDT.resolveIssuingInfo(pid, lvl, unitId);
        PCDT.saveProfileUserInfo(pid, resolved);
        loadProfileToUI(pid);
        PCDT.setStatus(`✅ Đã chọn: ${resolved.agencyName} (Số: .../${resolved.codeSuffix})`);
      };

      bindEvent("issueLevelSelect", "onchange", () => {
        const pid = PCDT.getActiveProfileId();
        const lvl = document.getElementById("issueLevelSelect")?.value || "company";
        const prevUnit = document.getElementById("pcdtPresetSelect")?.value || "";
        // Ưu tiên khớp đúng cùng mã phòng đang chọn (hoặc Phòng của tôi) khi chuyển giữa Đi ra ngoài <-> Nội bộ
        let preferredUnitId = "";
        if (pid === "pcdt" && (lvl === "company" || lvl === "dept") && prevUnit && !prevUnit.startsWith("custom:")) {
          const slug = String(prevUnit).replace(/^dept_/i, "");
          preferredUnitId = lvl === "dept" ? `dept_${slug}` : slug;
        } else if (PCDT.findMatchingUnitIdForLevel && PCDT.getUserDeptProfile) {
          preferredUnitId = PCDT.findMatchingUnitIdForLevel(pid, lvl, PCDT.getUserDeptProfile());
        }
        populateLevelsAndUnitsUI(pid, lvl, preferredUnitId);
        applySelectedLevelAndUnit();
      });
      bindEvent("pcdtPresetSelect", "onchange", applySelectedLevelAndUnit);

      // Thông số chèn thể thức (tự lưu ngay khi đổi)
      ["tplDateModeSelect", "tplHeaderFontSelect", "tplHeaderRatioSelect", "tplSignBlanksSelect"].forEach((id) => {
        bindEvent(id, "onchange", saveTemplateOptionsFromUI);
      });

      bindClick("saveProfileInfoBtn", saveProfileFormFromUI);
      bindClick("btnSaveCustomPreset", () => {
        const fields = readProfileFormFields();
        const suggestedName = `${fields.agencyName || "Đơn vị"} (/${fields.codeSuffix || ""})`.trim();
        const label = window.prompt("Đặt tên cho mẫu đơn vị mới:", suggestedName);
        if (!label || !label.trim()) return;
        const pid = PCDT.getActiveProfileId();
        const created = PCDT.saveCustomUnitPreset(label.trim(), pid, fields);
        if (created) {
          PCDT.saveProfileUserInfo(pid, { ...fields, unitId: `custom:${created.id}` });
          loadProfileToUI(pid);
          PCDT.setStatus(`⭐ Đã lưu mẫu riêng "${created.label}"!`);
        }
      });
      bindClick("btnDeleteCustomPreset", () => {
        const unitVal = document.getElementById("pcdtPresetSelect")?.value || "";
        if (!String(unitVal).startsWith("custom:")) return;
        PCDT.removeCustomUnitPreset(unitVal);
        const pid = PCDT.getActiveProfileId();
        const lvl = document.getElementById("issueLevelSelect")?.value || "company";
        const fallback = PCDT.resolveIssuingInfo(pid, lvl, "");
        PCDT.saveProfileUserInfo(pid, fallback);
        loadProfileToUI(pid);
        PCDT.setStatus("🗑️ Đã xóa mẫu đơn vị tự lưu.");
      });

      // Danh bạ Người ký nhanh (Thêm mới hoặc Cập nhật mục đang sửa)
      bindClick("btnAddSigner", () => {
        const titleIn = document.getElementById("newSignerTitleInput");
        const nameIn = document.getElementById("newSignerNameInput");
        const rawTitle = (titleIn?.value || "").trim().replace(/\s*\|\s*/g, "\n");
        const rawName = (nameIn?.value || "").trim();
        if (!rawTitle) {
          alert("Vui lòng nhập Chức vụ ký (VD: KT. GIÁM ĐỐC|PHÓ GIÁM ĐỐC).");
          return;
        }
        if (editingTaskpaneSignerId) {
          const updated = PCDT.updateSignerInDirectory(editingTaskpaneSignerId, rawTitle, rawName);
          resetTaskpaneSignerEditMode();
          renderSignersDirectoryUI();
          if (updated) {
            const sigSel = document.getElementById("signerPresetSelect");
            if (sigSel) sigSel.value = updated.id;
            PCDT.setStatus(`✅ Đã cập nhật người ký "${updated.label}" trong danh bạ!`);
          }
        } else {
          const added = PCDT.addSignerToDirectory(rawTitle, rawName);
          if (added) {
            resetTaskpaneSignerEditMode();
            renderSignersDirectoryUI();
            const sigSel = document.getElementById("signerPresetSelect");
            if (sigSel) sigSel.value = added.id;
            PCDT.setStatus(`✅ Đã thêm người ký "${added.label}" vào danh bạ!`);
          }
        }
      });
      bindClick("btnCancelEditSigner", () => {
        resetTaskpaneSignerEditMode();
        renderSignersDirectoryUI();
      });

      // Tùy chọn Ý kiến phê duyệt của Giám đốc / Phó Giám đốc (văn bản nội bộ)
      bindEvent("chkIncludeApproval", "onchange", (e) => {
        const box = document.getElementById("approvalLeaderBox");
        if (box) box.style.display = e.target.checked ? "block" : "none";
      });
      bindEvent("approvalRoleSelect", "onchange", saveApprovalSettingsFromUI);
      bindEvent("approvalNameInput", "oninput", saveApprovalSettingsFromUI);
      bindEvent("approvalPresetSelect", "onchange", (e) => {
        const sigId = e.target.value;
        if (!sigId) return;
        const found = PCDT.getSignersDirectory().find((s) => s.id === sigId);
        if (!found) return;
        const titleUp = (found.title || "").toUpperCase();
        const role = titleUp.includes("PHÓ GIÁM ĐỐC") ? "Phó Giám đốc" : "Giám đốc";
        const rSel = document.getElementById("approvalRoleSelect");
        const nInp = document.getElementById("approvalNameInput");
        if (rSel) rSel.value = role;
        if (nInp) nInp.value = found.name || "";
        saveApprovalSettingsFromUI();
      });
      bindClick("btnInsertApprovalOnly", () => {
        const opts = getApprovalOptionsFromUI();
        PCDT.insertLeadershipApprovalBlock(PCDT.getActiveProfileId(), opts.role, opts.name);
      });

      // Xuất / Nhập cấu hình thể thức JSON
      bindClick("btnExportTplConfig", exportTemplateConfigJson);
      bindClick("btnImportTplConfig", () => {
        const inp = document.getElementById("importTplConfigInput");
        if (inp) inp.click();
      });
      bindEvent("importTplConfigInput", "onchange", handleImportTemplateConfigJson);

      bindClick("btnInsertHeader", () => PCDT.insertHeaderBlock(PCDT.getActiveProfileId(), "Công văn"));
      bindClick("btnInsertUrgency", () => PCDT.insertUrgencyOrSecurityMark(document.getElementById("urgencyMarkSelect").value));
      bindClick("btnOpenTemplateGallery", () => openTemplateGalleryDialog("gallery"));
      bindClick("btnOpenInternalProposal", () => openTemplateGalleryDialog("internal"));
      bindClick("btnInsertDocBlock", () => {
        const val = document.getElementById("tplDocTypeSelect").value;
        if (val === "3_CAN_CU") {
          PCDT.insertThreeFoundationalCanCu();
        } else if (val.startsWith("TPL:")) {
          PCDT.insertDocumentTemplate(PCDT.getActiveProfileId(), val.slice(4), getApprovalOptionsFromUI());
        } else if (val.startsWith("TITLE:")) {
          PCDT.insertDocTypeTitleBlock(val.slice(6));
        }
      });
      bindClick("btnInsertSignature", () => {
        const sigId = document.getElementById("signerPresetSelect").value;
        let signerObj = null;
        if (sigId) {
          signerObj = PCDT.getSignersDirectory().find((s) => s.id === sigId) || null;
        }
        PCDT.insertSignatureAndRecipientBlock(
          PCDT.getActiveProfileId(),
          "Công văn",
          null,
          signerObj,
          getApprovalOptionsFromUI()
        );
      });

      // Tiện ích Tham mưu (VND, QR, Comment) - giữ null-safe khi đã gỡ khỏi Taskpane
      bindEvent("vndQuickInput", "oninput", updateVndQuickPreview);
      bindClick("btnVndAppend", () => openMoneyDialog());
      bindClick("btnVndReplace", () => PCDT.convertSelectedVndToWords("replace"));
      bindEvent("qrTextInput", "oninput", updateQrPreview);
      bindEvent("qrColorSelect", "onchange", updateQrPreview);
      bindClick("btnInsertQr", () => {
        const text = document.getElementById("qrTextInput").value.trim();
        if (!text) return openQrCustomDialog();
        const sizeCm = parseFloat(document.getElementById("qrSizeSelect").value) || 3.0;
        const color = document.getElementById("qrColorSelect").value || "#000000";
        PCDT.insertQrCodeToWord(text, sizeCm, color);
      });
      bindClick("btnDelAddinCmt", () => PCDT.deleteCommentsInWord(true));
      bindClick("btnDelAllCmt", () => PCDT.deleteCommentsInWord(false));

      // --- Tab 2: Rà soát 3 bước linh hoạt ---
      ["chkStep1", "chkStep2", "chkStep3"].forEach((id) => {
        const el = document.getElementById(id);
        if (el) {
          el.onchange = () => {
            saveSelectedSteps();
            updateStepSelectorUI();
          };
        }
      });
      bindClick("runCheckBtn", runSequentialCheck);
      bindClick("restoreSessionBtn", PCDT.restoreSessionIgnored);
      bindClick("btnFooterGoFormat", () => switchTab("panelFormat"));
      bindClick("btnFooterDelAddin", () => PCDT.deleteCommentsInWord(true));
      bindClick("btnFooterSelCheck", PCDT.formatSelectionND30);

      // --- Tab 3: Chuyển nhanh chế độ AI ---
      document.getElementById("aiProviderSelect").onchange = (e) => {
        PCDT.saveAiSettings({ provider: e.target.value });
        renderTab3SummaryUI();
        PCDT.setStatus(`✅ Đã chuyển AI sang: ${e.target.options[e.target.selectedIndex].text}`);
      };

      initCustomTaskpaneSelects();
    }
  });

  function initCustomTaskpaneSelects() {
    let activeMenu = null;
    const closeAll = () => {
      if (activeMenu) {
        activeMenu.classList.remove("open");
        activeMenu = null;
      }
    };
    document.addEventListener("click", (e) => {
      if (!e.target.closest(".tp-select-wrap") && !e.target.closest(".tp-select-menu")) {
        closeAll();
      }
    });
    const scroller = document.querySelector(".main-scroll");
    if (scroller) scroller.addEventListener("scroll", closeAll, { passive: true });
    window.addEventListener("resize", closeAll);

    const enhance = (sel) => {
      if (!sel || sel.dataset.tpEnhanced === "1") return;
      sel.dataset.tpEnhanced = "1";

      const wrap = document.createElement("div");
      wrap.className = "tp-select-wrap";
      if (sel.style.marginTop) wrap.style.marginTop = sel.style.marginTop;
      sel.parentNode.insertBefore(wrap, sel);
      wrap.appendChild(sel);
      sel.style.display = "none";

      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tp-select-btn";
      btn.innerHTML = '<span class="tp-select-lbl"></span><span class="tp-select-arrow">▾</span>';
      wrap.appendChild(btn);

      const menu = document.createElement("div");
      menu.className = "tp-select-menu";
      document.body.appendChild(menu);

      const syncLabelAndItems = () => {
        const opt = sel.options[sel.selectedIndex] || sel.options[0];
        const lblEl = btn.querySelector(".tp-select-lbl");
        if (lblEl) lblEl.textContent = opt ? opt.textContent : "— Chọn —";
        btn.title = opt ? opt.textContent : "";

        menu.innerHTML = "";
        Array.from(sel.options).forEach((o, i) => {
          const item = document.createElement("button");
          item.type = "button";
          item.className = "tp-select-item" + (i === sel.selectedIndex ? " active" : "");
          item.textContent = o.textContent;
          item.onclick = (ev) => {
            ev.stopPropagation();
            sel.value = o.value;
            sel.dispatchEvent(new Event("change", { bubbles: true }));
            closeAll();
            syncLabelAndItems();
          };
          menu.appendChild(item);
        });
      };

      btn.onclick = (ev) => {
        ev.stopPropagation();
        const wasOpen = menu.classList.contains("open");
        closeAll();
        if (wasOpen) return;
        syncLabelAndItems();
        const rect = btn.getBoundingClientRect();
        const menuW = Math.max(rect.width, Math.min(window.innerWidth - 16, 300));
        const left = Math.max(8, Math.min(rect.left, window.innerWidth - menuW - 8));
        menu.style.width = `${menuW}px`;
        menu.style.left = `${left}px`;
        menu.classList.add("open");
        const spaceBelow = window.innerHeight - rect.bottom - 8;
        const menuH = Math.min(240, menu.scrollHeight || 200);
        if (spaceBelow < Math.min(160, menuH) && rect.top > spaceBelow) {
          menu.style.top = `${Math.max(8, rect.top - menuH - 4)}px`;
        } else {
          menu.style.top = `${Math.min(window.innerHeight - 60, rect.bottom + 4)}px`;
        }
        activeMenu = menu;
      };

      sel.addEventListener("change", syncLabelAndItems);
      const obs = new MutationObserver(syncLabelAndItems);
      obs.observe(sel, { childList: true, subtree: true, characterData: true });
      syncLabelAndItems();
    };

    document.querySelectorAll("#panelFormat select, #taskpaneUserRoleWrap select").forEach(enhance);
  }

  PCDT.renderFilteredGroups = renderFilteredGroups;
})(window.PCDT);
