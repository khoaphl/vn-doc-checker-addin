window.PCDT = window.PCDT || {};

(function (PCDT) {
  const STEP_SELECTION_KEY = "pcdt_selected_steps_v2";
  PCDT.lastRawGroups = null;

  function updateConnectionBadge() {
    const badge = document.getElementById("connBadge");
    if (!badge) return;
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    if (aiCfg.provider === "ollama") {
      badge.textContent = `Ollama: ${aiCfg.ollamaModel || "local"}`;
      badge.className = "conn-badge conn-ollama";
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

  // --- Quản lý 3 Tab giao diện ---
  function initTabs() {
    const tabBtns = document.querySelectorAll(".nav-tab");
    const panels = document.querySelectorAll(".tab-panel");
    tabBtns.forEach((btn) => {
      btn.onclick = () => {
        const target = btn.getAttribute("data-tab");
        tabBtns.forEach((b) => {
          const isAct = b === btn;
          b.classList.toggle("active", isAct);
          b.setAttribute("aria-selected", isAct ? "true" : "false");
        });
        panels.forEach((p) => {
          p.classList.toggle("active", p.id === target);
        });
      };
    });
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

  // --- Quản lý 4 Khối Văn bản (Profiles) & Preset PCĐT ---
  function populatePcdtPresets() {
    const select = document.getElementById("pcdtPresetSelect");
    if (!select || !PCDT.PCDT_UNIT_PRESETS) return;
    select.innerHTML = "";

    const groups = {};
    PCDT.PCDT_UNIT_PRESETS.forEach((p) => {
      if (!groups[p.group]) groups[p.group] = [];
      groups[p.group].push(p);
    });

    Object.keys(groups).forEach((grpName) => {
      const optGroup = document.createElement("optgroup");
      optGroup.label = grpName;
      groups[grpName].forEach((p) => {
        const opt = document.createElement("option");
        opt.value = p.id;
        opt.textContent = p.label;
        optGroup.appendChild(opt);
      });
      select.appendChild(optGroup);
    });
  }

  function loadProfileToUI(profileId) {
    const id = profileId || PCDT.getActiveProfileId();
    PCDT.setActiveProfileId(id);
    const def = PCDT.getProfileDefinition(id);
    const info = PCDT.getProfileUserInfo(id);

    const sel1 = document.getElementById("profileSelect");
    const sel2 = document.getElementById("profileSelectTools");
    if (sel1) sel1.value = id;
    if (sel2) sel2.value = id;

    const hint = document.getElementById("profileHint");
    if (hint) hint.textContent = `Đang áp dụng: ${def.regulation}.`;

    const tag = document.getElementById("toolsProfileTag");
    if (tag) tag.textContent = def.shortName;

    const presetBox = document.getElementById("pcdtPresetBox");
    if (presetBox) presetBox.style.display = id === "pcdt" ? "block" : "none";

    const btn3CC = document.getElementById("btnInsert3CanCu");
    if (btn3CC) btn3CC.style.display = id === "pcdt" ? "inline-flex" : "none";

    const presetSel = document.getElementById("pcdtPresetSelect");
    if (presetSel && info.presetId && id === "pcdt") {
      presetSel.value = info.presetId;
    }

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

  function saveProfileFormFromUI() {
    const id = PCDT.getActiveProfileId();
    const getVal = (elId) => (document.getElementById(elId)?.value || "").trim();
    PCDT.saveProfileUserInfo(id, {
      parentAgency: getVal("profParentAgency"),
      agencyName: getVal("profAgencyName"),
      location: getVal("profLocation"),
      codeSuffix: getVal("profCodeSuffix"),
      decisionSuffix: getVal("profDecisionSuffix"),
      authorityTitle: getVal("profAuthorityTitle"),
      signerTitle: getVal("profSignerTitle"),
      signerName: getVal("profSignerName"),
      recipients: getVal("profRecipients")
    });
    PCDT.setStatus("✅ Đã lưu thông tin cơ quan, ký hiệu & người ký cho khối văn bản hiện tại!");
  }

  // --- Quản lý Cấu hình AI (Gemini / Ollama / Offline) ---
  function syncAiSettingsUI() {
    const cfg = PCDT.getAiSettings();
    const provSel = document.getElementById("aiProviderSelect");
    if (provSel) provSel.value = cfg.provider || "gemini";

    const urlInput = document.getElementById("ollamaUrlInput");
    if (urlInput) urlInput.value = cfg.ollamaUrl || "http://127.0.0.1:11434";

    const modelSel = document.getElementById("ollamaModelSelect");
    if (modelSel && cfg.ollamaModel) {
      const exists = Array.from(modelSel.options).some((o) => o.value === cfg.ollamaModel);
      if (!exists) {
        const opt = document.createElement("option");
        opt.value = cfg.ollamaModel;
        opt.textContent = cfg.ollamaModel;
        modelSel.appendChild(opt);
      }
      modelSel.value = cfg.ollamaModel;
    }

    toggleAiProviderBoxes();
    updateConnectionBadge();
  }

  function toggleAiProviderBoxes() {
    const provider = document.getElementById("aiProviderSelect")?.value || "gemini";
    const gemBox = document.getElementById("geminiConfigBox");
    const ollBox = document.getElementById("ollamaConfigBox");
    if (gemBox) gemBox.style.display = provider === "gemini" ? "block" : "none";
    if (ollBox) ollBox.style.display = provider === "ollama" ? "block" : "none";
  }

  async function handleFetchOllamaModels() {
    const url = (document.getElementById("ollamaUrlInput")?.value || "http://127.0.0.1:11434").trim();
    const btn = document.getElementById("btnFetchOllamaModels");
    const sel = document.getElementById("ollamaModelSelect");
    if (!btn || !sel) return;

    btn.disabled = true;
    btn.textContent = "⏳...";
    try {
      const models = await PCDT.fetchOllamaModels(url);
      if (models.length === 0) {
        PCDT.setStatus("⚠️ Đã kết nối Ollama nhưng chưa thấy model nào. Hãy chạy: ollama pull qwen3:4b");
      } else {
        const prev = sel.value;
        sel.innerHTML = "";
        models.forEach((m) => {
          const opt = document.createElement("option");
          opt.value = m;
          opt.textContent = m;
          sel.appendChild(opt);
        });
        if (models.includes(prev)) sel.value = prev;
        PCDT.saveAiSettings({ ollamaUrl: url, ollamaModel: sel.value });
        updateConnectionBadge();
        PCDT.setStatus(`✅ Đã tải ${models.length} model từ Ollama (${models.join(", ")}).`);
      }
    } catch (err) {
      PCDT.setStatus("❌ " + err.message);
    } finally {
      btn.disabled = false;
      btn.textContent = "🔄 Quét";
    }
  }

  // --- Preview QR & Đọc tiền nhanh trong Tab 2 ---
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
            ? `Hoàn tất kiểm tra (${docTypeLabel})! Không có lỗi mới cần rà soát.`
            : "Không có lỗi nào cần rà soát.")
      );
    } else {
      PCDT.setStatus(
        statusOverride ||
          (docTypeLabel
            ? `Hoàn tất kiểm tra (${docTypeLabel})! Còn ${totalVisible} lỗi cần rà soát:`
            : `Còn ${totalVisible} lỗi cần rà soát:`)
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
      quickBar.style.cssText = "margin-bottom: 10px; gap: 6px;";

      const highlightBtn = document.createElement("button");
      highlightBtn.className = "btn-secondary";
      highlightBtn.style.cssText = "font-size: 11.5px; padding: 6px 8px;";
      highlightBtn.textContent = "🖍 Đánh dấu lỗi trên Word";
      highlightBtn.onclick = () => PCDT.toggleHighlightIssuesInWord(allVisibleItems, highlightBtn);
      quickBar.appendChild(highlightBtn);

      const fixableCount = allVisibleItems.filter((it) => it.replacement && it.replacement !== it.quote).length;
      if (fixableCount > 0) {
        const fixAllBtn = document.createElement("button");
        fixAllBtn.className = "btn-fix";
        fixAllBtn.style.cssText = "font-size: 11.5px; padding: 6px 8px; margin-top: 0;";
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
        PCDT.setStatus(`Còn lại ${remainingTotal} lỗi chưa xử lý:`);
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
        reasonInput.placeholder = "Nhập lý do (VD: Tên viết tắt ngành điện, không phải lỗi)...";

        const saveGlobalBtn = document.createElement("button");
        saveGlobalBtn.className = "btn-primary";
        saveGlobalBtn.style.padding = "6px";
        saveGlobalBtn.style.fontSize = "12px";
        saveGlobalBtn.textContent = "💾 Lưu lý do & Bỏ qua cho các văn bản sau";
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

  // --- QUY TRÌNH KIỂM TRA 3 BƯỚC LINH HOẠT ---
  async function runSequentialCheck() {
    const { s1, s2, s3 } = getSelectedSteps();
    if (!s1 && !s2 && !s3) {
      PCDT.setStatus("⚠️ Vui lòng chọn ít nhất 1 bước (B1, B2 hoặc B3) trước khi kiểm tra.");
      return;
    }

    const apiKey = (localStorage.getItem("gemini_api_key") || "").trim();
    const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
    const activeProfile = PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
    const profileDef = PCDT.getProfileDefinition(activeProfile);

    const runBtn = document.getElementById("runCheckBtn");
    const resultsDiv = document.getElementById("results");
    const docTypeSelect = document.getElementById("docTypeSelect");
    const docTypeHint = document.getElementById("docTypeHint");

    runBtn.disabled = true;
    resultsDiv.innerHTML = "";
    PCDT.resetStepsUI();
    updateNetworkModeBadge(false);

    try {
      PCDT.setStatus("Đang đọc nội dung văn bản...");
      const rawText = await Word.run(async (context) => {
        return await PCDT.extractCleanDocumentText(context);
      });

      if (!rawText.trim()) {
        PCDT.setStatus("Văn bản đang trống.");
        runBtn.disabled = false;
        return;
      }

      let docType = docTypeSelect.value;
      if (docType === "auto") {
        docType = await PCDT.detectDocumentType(apiKey, rawText);
        docTypeSelect.value = docType;
        docTypeHint.innerHTML = `✅ Đã tự động nhận diện: <strong>${PCDT.escapeHtml(docType)}</strong> (${PCDT.escapeHtml(profileDef.shortName)}).`;
      } else {
        docTypeHint.innerHTML = `Đang kiểm tra: <strong>${PCDT.escapeHtml(docType)}</strong> (${PCDT.escapeHtml(profileDef.shortName)}).`;
      }

      let fullText = rawText;
      let step1Issues = [];
      let step2Issues = [];
      let step3Issues = [];
      let usedOfflineStep2 = false;
      let offlineReason = "";
      let skippedStep3Note = "";

      // --- BƯỚC 1: Kỹ thuật & Thể thức cứng (100% cục bộ) ---
      if (s1) {
        PCDT.setStepState(1, "active");
        PCDT.setStatus(`Bước 1: Đang kiểm tra kỹ thuật (${profileDef.shortName})...`);
        const res1 = await PCDT.runStep1TechnicalAndHardRules(docType, activeProfile);
        fullText = res1.fullText || rawText;
        step1Issues = res1.step1Issues || [];
        PCDT.setStepState(1, "done");
      } else {
        PCDT.setStepState(1, "skipped");
        const p1 = document.getElementById("step1Pill");
        if (p1) p1.textContent = "B1. Đã tắt";
      }

      // --- BƯỚC 2: Chính tả & Ngôn ngữ ---
      if (s2) {
        PCDT.setStepState(2, "active");
        const canCallAi =
          aiCfg.provider === "ollama" ||
          (aiCfg.provider === "gemini" && navigator.onLine && !!apiKey);

        if (aiCfg.provider === "offline") {
          usedOfflineStep2 = true;
          offlineReason = "📴 Chế độ Chỉ Offline: Bước 2 dùng Từ điển 3 lớp + tusai + kiểm tra nâng cao.";
        } else if (!canCallAi) {
          usedOfflineStep2 = true;
          offlineReason = !navigator.onLine
            ? "📴 Đang mất kết nối mạng: Bước 2 tự động chạy Chính tả Offline (3 lớp)."
            : "🔑 Chưa nhập Gemini API Key: Bước 2 tự động chạy Chính tả Offline (3 lớp).";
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
            offlineReason = `⚠️ Không kết nối được ${engineName} (${aiErr.message}). Đã tự động chuyển sang Chính tả Offline (3 lớp).`;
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

      // --- BƯỚC 3: Thể thức & Hợp lệ AI ---
      if (s3) {
        const canRunStep3 =
          aiCfg.provider === "ollama" ||
          (aiCfg.provider === "gemini" && navigator.onLine && !!apiKey);

        if (aiCfg.provider === "offline" || !canRunStep3) {
          PCDT.setStepState(3, "skipped");
          const p3 = document.getElementById("step3Pill");
          if (p3) p3.textContent = "B3. Bỏ qua (Offline)";
          skippedStep3Note = "Bước 3 tạm bỏ qua (đang ở chế độ Offline hoặc thiếu API Key).";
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
        : "(Gemini AI)";

      PCDT.lastRawGroups = [
        {
          id: "group-tech",
          title: `📐 Nhóm 1: Kỹ thuật & Thể thức cứng (${profileDef.shortName})`,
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
        ? `✅ Hoàn tất (${ranNames} — ${docType})! Không phát hiện lỗi nào.`
        : `Hoàn tất (${ranNames} — ${docType})! Phát hiện các lỗi cần rà soát:`;

      renderFilteredGroups(PCDT.lastRawGroups, docType, customSummary);
    } catch (err) {
      PCDT.setStatus("Có lỗi xảy ra: " + err.message);
    } finally {
      runBtn.disabled = false;
    }
  }

  Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
      initTabs();
      populatePcdtPresets();
      loadProfileToUI(PCDT.getActiveProfileId());
      loadSelectedSteps();
      syncAiSettingsUI();

      const savedKey = localStorage.getItem("gemini_api_key");
      if (savedKey) document.getElementById("apiKey").value = savedKey;

      PCDT.updateRulesStatusUI();
      PCDT.renderGlobalIgnoreManager();
      PCDT.renderCustomDictManager();
      PCDT.renderCustomWrongDictManager();
      PCDT.loadND30DefaultsToUI();
      updateConnectionBadge();
      window.addEventListener("online", updateConnectionBadge);
      window.addEventListener("offline", updateConnectionBadge);

      // --- Tab 1 Events ---
      ["chkStep1", "chkStep2", "chkStep3"].forEach((id) => {
        const el = document.getElementById(id);
        if (el) {
          el.onchange = () => {
            saveSelectedSteps();
            updateStepSelectorUI();
          };
        }
      });

      document.getElementById("profileSelect").onchange = (e) => loadProfileToUI(e.target.value);
      document.getElementById("profileSelectTools").onchange = (e) => loadProfileToUI(e.target.value);
      document.getElementById("runCheckBtn").onclick = runSequentialCheck;

      // Kiểm tra & Chuẩn hóa NĐ 30 (2 bước + Vùng đang chọn + Lưu mặc định)
      document.getElementById("autoFormatBtn").onclick = PCDT.scanFormatND30;
      document.getElementById("formatSelectionBtn").onclick = PCDT.formatSelectionND30;
      document.getElementById("confirmFormatBtn").onclick = PCDT.applySelectedFormatND30;
      document.getElementById("saveFormatDefaultsBtn").onclick = PCDT.saveND30DefaultsFromUI;
      document.getElementById("closeFormatPanelBtn").onclick = () => {
        document.getElementById("formatReviewPanel").style.display = "none";
      };
      document.getElementById("restoreSessionBtn").onclick = PCDT.restoreSessionIgnored;

      // --- Tab 2 Events (Thể thức & Tiện ích) ---
      document.getElementById("pcdtPresetSelect").onchange = (e) => {
        const preset = PCDT.getPcdtPresetById(e.target.value);
        if (!preset) return;
        PCDT.saveProfileUserInfo("pcdt", {
          presetId: preset.id,
          parentAgency: preset.parentAgency,
          agencyName: preset.agencyName,
          codeSuffix: preset.codeSuffix,
          decisionSuffix: preset.decisionSuffix,
          authorityTitle: preset.authorityTitle,
          signerTitle: preset.signerTitle,
          recipients: preset.recipients
        });
        loadProfileToUI("pcdt");
        PCDT.setStatus(`✅ Đã áp dụng đơn vị: ${preset.label}`);
      };

      document.getElementById("saveProfileInfoBtn").onclick = saveProfileFormFromUI;
      document.getElementById("btnInsertHeader").onclick = () =>
        PCDT.insertHeaderBlock(PCDT.getActiveProfileId(), document.getElementById("tplDocTypeSelect").value);
      document.getElementById("btnInsertSignature").onclick = () =>
        PCDT.insertSignatureAndRecipientBlock(PCDT.getActiveProfileId(), document.getElementById("tplDocTypeSelect").value);
      document.getElementById("btnInsert3CanCu").onclick = () => PCDT.insertThreeFoundationalCanCu();
      document.getElementById("btnInsertTemplate").onclick = () =>
        PCDT.insertDocumentTemplate(PCDT.getActiveProfileId(), document.getElementById("tplDocTypeSelect").value);

      // VND Reader
      document.getElementById("vndQuickInput").oninput = updateVndQuickPreview;
      document.getElementById("btnVndAppend").onclick = () => PCDT.convertSelectedVndToWords("append");
      document.getElementById("btnVndReplace").onclick = () => PCDT.convertSelectedVndToWords("replace");

      // Text / Font / Comment tools
      document.getElementById("btnCleanMd").onclick = () => PCDT.cleanMarkdownAndBlankLines();
      document.getElementById("btnPageNum").onclick = () => PCDT.applyPageNumbersND30();
      document.getElementById("btnLegacyFont").onclick = () => PCDT.convertDocumentLegacyFonts();
      document.getElementById("btnCondenseLine").onclick = () => PCDT.condenseSelectedParagraph(-0.2);
      document.getElementById("btnDelAddinCmt").onclick = () => PCDT.deleteCommentsInWord(true);
      document.getElementById("btnDelAllCmt").onclick = () => PCDT.deleteCommentsInWord(false);

      // QR Code Offline
      document.getElementById("qrTextInput").oninput = updateQrPreview;
      document.getElementById("qrColorSelect").onchange = updateQrPreview;
      document.getElementById("btnInsertQr").onclick = () => {
        const text = document.getElementById("qrTextInput").value;
        const sizeCm = parseFloat(document.getElementById("qrSizeSelect").value) || 3.0;
        const color = document.getElementById("qrColorSelect").value || "#000000";
        PCDT.insertQrCodeToWord(text, sizeCm, color);
      };

      // --- Tab 3 Events (Cài đặt & AI) ---
      document.getElementById("aiProviderSelect").onchange = (e) => {
        PCDT.saveAiSettings({ provider: e.target.value });
        toggleAiProviderBoxes();
        updateConnectionBadge();
        PCDT.setStatus(`✅ Đã chuyển chế độ AI sang: ${e.target.options[e.target.selectedIndex].text}`);
      };
      document.getElementById("saveKeyBtn").onclick = PCDT.saveApiKey;
      document.getElementById("btnFetchOllamaModels").onclick = handleFetchOllamaModels;
      document.getElementById("btnSaveAiSettings").onclick = () => {
        const provider = document.getElementById("aiProviderSelect").value;
        const ollamaUrl = (document.getElementById("ollamaUrlInput").value || "http://127.0.0.1:11434").trim();
        const ollamaModel = (document.getElementById("ollamaModelSelect").value || "qwen3:4b").trim();
        PCDT.saveAiSettings({ provider, ollamaUrl, ollamaModel });
        updateConnectionBadge();
        PCDT.setStatus(`✅ Đã lưu cấu hình AI Cục bộ (${ollamaModel} @ ${ollamaUrl}).`);
      };

      // Quy định & Bỏ qua chung
      document.getElementById("rulesFileInput").onchange = PCDT.handleRulesFileUpload;
      document.getElementById("clearRulesBtn").onclick = PCDT.clearCustomRules;
      document.getElementById("toggleGlobalIgnoreBtn").onclick = () => {
        const panel = document.getElementById("globalIgnorePanel");
        panel.style.display = panel.style.display === "block" ? "none" : "block";
      };
      document.getElementById("exportGlobalIgnoreBtn").onclick = PCDT.exportGlobalIgnoreTxt;
      document.getElementById("importGlobalIgnoreBtn").onclick = () => {
        document.getElementById("importGlobalIgnoreInput").click();
      };
      document.getElementById("importGlobalIgnoreInput").onchange = PCDT.handleImportGlobalIgnoreTxt;

      // Từ điển riêng tudung & tusai
      document.getElementById("toggleCustomDictBtn").onclick = () => {
        const panel = document.getElementById("customDictPanel");
        panel.style.display = panel.style.display === "block" ? "none" : "block";
      };
      document.getElementById("addCustomDictBtn").onclick = () => {
        const input = document.getElementById("customDictInput");
        if (PCDT.addCustomDictWord(input.value)) {
          input.value = "";
          PCDT.setStatus("Đã thêm từ vào từ điển Từ Đúng (tudung).");
        } else {
          alert("Vui lòng nhập từ hợp lệ (hoặc từ đã tồn tại).");
        }
      };
      document.getElementById("addCustomWrongBtn").onclick = () => {
        const wIn = document.getElementById("customWrongInput");
        const rIn = document.getElementById("customRightInput");
        if (PCDT.addCustomWrongPair(wIn.value, rIn.value)) {
          wIn.value = "";
          rIn.value = "";
          PCDT.setStatus("Đã thêm cặp từ sai cố định vào danh sách tusai.");
        } else {
          alert("Vui lòng nhập đủ cả Từ sai và Từ chuẩn (khác nhau).");
        }
      };
    }
  });

  PCDT.renderFilteredGroups = renderFilteredGroups;
})(window.PCDT);
