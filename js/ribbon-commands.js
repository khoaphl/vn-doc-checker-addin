window.PCDT = window.PCDT || {};

(function (PCDT) {
  function finishEvent(event) {
    try {
      if (event && typeof event.completed === "function") {
        event.completed();
      }
    } catch (_e) {}
  }

  function ensureSessionHomeDeptApplied() {
    try {
      if (!sessionStorage.getItem("pcdt_session_dept_initialized_v25")) {
        if (PCDT.applyUserDeptDefaultsForSession) {
          PCDT.applyUserDeptDefaultsForSession();
        }
        sessionStorage.setItem("pcdt_session_dept_initialized_v25", "1");
      }
    } catch (_e) {}
  }

  function runRibbonAction(event, fn) {
    Promise.resolve()
      .then(() => (PCDT.loadOrgCatalog ? PCDT.loadOrgCatalog(true) : null))
      .then(() => ensureSessionHomeDeptApplied())
      .then(fn)
      .catch((err) => {
        console.error("[PCĐT Ribbon]", err);
      })
      .finally(() => finishEvent(event));
  }

  function activeProfile() {
    return PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
  }

  // --- Helper mở Dialog Office.js (gọi event.completed() ngay khi mở để tránh lỗi timeout 60s của Word) ---
  function openRibbonDialog(event, relativeUrl, options, onMessage, autoCloseOnSaved = false, isFull = false, onClosed = null) {
    let completed = false;
    const done = () => {
      if (!completed) {
        completed = true;
        finishEvent(event);
      }
    };

    try {
      const u = new URL(relativeUrl, window.location.href);
      u.searchParams.set("fs", isFull ? "1" : "0");
      try {
        const cb = localStorage.getItem("pcdt_cache_bust");
        if (cb) u.searchParams.set("_cb", cb);
      } catch (_e) {}
      const fullUrl = u.href;
      const dialogOpts = Object.assign({ displayInIframe: false }, options || {}, isFull ? { height: 100, width: 100 } : {});
      Office.context.ui.displayDialogAsync(
        fullUrl,
        dialogOpts,
        (asyncResult) => {
          if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
            console.error("[PCĐT Dialog]", asyncResult.error);
            done();
            return;
          }
          const dialog = asyncResult.value;
          let closedHandled = false;
          const fireClosed = (reason) => {
            if (closedHandled) return;
            closedHandled = true;
            if (typeof onClosed === "function") onClosed(reason);
          };
          if (Office.EventType && Office.EventType.DialogEventReceived && typeof dialog.addEventHandler === "function") {
            try {
              dialog.addEventHandler(Office.EventType.DialogEventReceived, () => fireClosed("event"));
            } catch (_e) {}
          }
          dialog.addEventHandler(Office.EventType.DialogMessageReceived, async (arg) => {
            let msg = {};
            try {
              msg = JSON.parse(arg.message || "{}");
            } catch (_e) {}

            if (msg.type === "FORCE_UPDATE_RELOAD") {
              closedHandled = true;
              try { if (msg.ts) localStorage.setItem("pcdt_cache_bust", String(msg.ts)); } catch (_e) {}
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => {
                try {
                  const u = new URL(window.location.href);
                  u.searchParams.set("_cb", String(msg.ts || Date.now()));
                  window.location.replace(u.href);
                } catch (_e) {
                  window.location.reload();
                }
              }, 120);
              return;
            }

            if (msg.type === "TOGGLE_FULLSCREEN") {
              closedHandled = true;
              try { dialog.close(); } catch (_e) {}
              setTimeout(() => openRibbonDialog(null, relativeUrl, options, onMessage, autoCloseOnSaved, !isFull, onClosed), 220);
              return;
            }

            let handlerRes;
            try {
              if (typeof onMessage === "function") {
                handlerRes = await onMessage(msg, dialog, isFull);
              }
            } catch (err) {
              console.error("[PCĐT Dialog Handler]", err);
            }

            if (
              handlerRes !== false && (
              msg.type === "CLOSE_DIALOG" ||
              msg.type === "APPLY_PAGE_SETUP" ||
              msg.type === "SAVE_ND30_DEFAULTS" ||
              msg.type === "APPLY_PAGE_NUMBERS" ||
              msg.type === "REMOVE_PAGE_NUMBERS" ||
              msg.type === "APPLY_MONEY_TO_TEXT" ||
              msg.type === "INSERT_CUSTOM_QR" ||
              msg.type === "INSERT_URGENCY" ||
              msg.type === "INSERT_QD739" ||
              msg.type === "INSERT_APPROVAL" ||
              msg.type === "INSERT_HEADER" ||
              msg.type === "INSERT_SIGNATURE" ||
              (autoCloseOnSaved && msg.type === "STUDIO_SAVED")
              )
            ) {
              try {
                dialog.close();
              } catch (_e) {}
              if (msg.type === "CLOSE_DIALOG") fireClosed("message");
            }
          });

          // Gọi event.completed() ngay khi Dialog đã mở và gắn xong listener -> không bao giờ bị Word báo UI-less command timed out!
          done();
        }
      );
    } catch (err) {
      console.error("[PCĐT Dialog Open]", err);
      done();
    }
  }

  // =========================================================================
  // NHÓM 2: CHUẨN HÓA NĐ 30 & CĂN LỀ A4
  // =========================================================================
  function cmdFormatAllDefault(event) {
    runRibbonAction(event, () =>
      PCDT.applyPillFormatND30({
        profileId: activeProfile(),
        pills: {
          margins: true,
          font: true,
          spacing: true,
          align: true,
          punctuation: true,
          pageNum: true,
          cleanBlank: true
        }
      })
    );
  }
  function cmdFormatSelection(event) {
    runRibbonAction(event, () => PCDT.formatSelectionND30());
  }
  function cmdFormatPunctuationFont(event) {
    runRibbonAction(event, () => PCDT.formatPunctuationAndFontOnly());
  }
  function cmdConvertLegacyFonts(event) {
    runRibbonAction(event, () => PCDT.convertDocumentLegacyFonts());
  }
  function cmdCondenseLine(event) {
    runRibbonAction(event, () => PCDT.condenseSelectedParagraph(-0.2));
  }
  function cmdOpenNd30Settings(event) {
    openRibbonDialog(event, "nd30-settings-dialog.html?v=40", { height: 62, width: 48 }, async (msg) => {
      if (msg.type === "SAVE_ND30_DEFAULTS" && msg.settings && PCDT.saveND30Defaults) {
        PCDT.saveND30Defaults(msg.settings);
      }
    });
  }
  function cmdQuickMarginsA4(event) {
    runRibbonAction(event, () => PCDT.applyQuickStandardMargins(activeProfile()));
  }
  function cmdOpenPageSetupDialog(event) {
    openRibbonDialog(event, "page-setup-dialog.html?v=37", { height: 76, width: 68 }, async (msg) => {
      if (msg.type === "APPLY_PAGE_SETUP" && msg.config) {
        await PCDT.applyPageSetupConfig(msg.config);
      }
    });
  }

  // =========================================================================
  // NHÓM 3: CHÈN THỂ THỨC & TẠO MẪU VĂN BẢN (QĐ 739/EVN)
  // =========================================================================
  function cmdInsertHeader(event) {
    openRibbonDialog(event, "template-gallery.html?mode=header&v=46", { height: 74, width: 64 }, async (msg) => {
      if (msg.type === "INSERT_HEADER") {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertHeaderBlock(msg.profileId || activeProfile(), msg.docType || "Công văn", msg.infoOverride || null);
      }
    });
  }
  function cmdInsertThreeCanCu(event) {
    runRibbonAction(event, () => PCDT.insertThreeFoundationalCanCu());
  }
  function cmdInsertSignature(event) {
    openRibbonDialog(event, "template-gallery.html?mode=signature&v=46", { height: 78, width: 66 }, async (msg) => {
      if (msg.type === "INSERT_SIGNATURE") {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertSignatureAndRecipientBlock(
          msg.profileId || activeProfile(),
          msg.docType || "Công văn",
          msg.recipientsOverride || null,
          msg.signerOverride || null,
          null,
          msg.teamSigners || null
        );
      }
    });
  }
  function cmdOpenApprovalPicker(event) {
    openRibbonDialog(event, "template-gallery.html?mode=approval&v=46", { height: 72, width: 60 }, async (msg) => {
      if (msg.type === "INSERT_APPROVAL" && Array.isArray(msg.approvers)) {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertMultiLeadershipApprovalBlocks(activeProfile(), msg.approvers, msg.blankLines || 11);
      }
    });
  }
  function cmdOpenUrgencyPicker(event) {
    openRibbonDialog(event, "urgency-dialog.html?v=48", { height: 42, width: 42 }, async (msg) => {
      if (msg.type === "INSERT_URGENCY" && msg.mark && PCDT.insertUrgencyOrSecurityMark) {
        await PCDT.insertUrgencyOrSecurityMark(msg.mark);
      }
    });
  }
  function openSingleTemplateDialog(event, tplCode) {
    openRibbonDialog(event, `template-gallery.html?mode=single&tpl=${tplCode}&v=46`, { height: 82, width: 68 }, async (msg) => {
      if (msg.type === "INSERT_QD739" && msg.code) {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertQd739Template(msg.code, msg.opts || { profileId: activeProfile() });
      }
    });
  }
  function cmdInsertTemplateQD(event) {
    openSingleTemplateDialog(event, "BM1");
  }
  function cmdInsertTemplateCV(event) {
    openSingleTemplateDialog(event, "BM2");
  }
  function cmdInsertTemplateTTr(event) {
    openSingleTemplateDialog(event, "BM3");
  }
  function cmdInsertTemplateBC(event) {
    openSingleTemplateDialog(event, "BM4");
  }
  function cmdInsertTemplateTB(event) {
    openSingleTemplateDialog(event, "BM17");
  }
  function cmdInsertTemplateGM(event) {
    openSingleTemplateDialog(event, "BM8");
  }
  function cmdInsertTemplateBB(event) {
    openSingleTemplateDialog(event, "BM12");
  }
  function openGalleryModeDialog(event, mode) {
    openRibbonDialog(event, `template-gallery.html?mode=${mode}&v=46`, { height: 84, width: 82 }, async (msg) => {
      if (msg.type === "INSERT_QD739" && msg.code) {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertQd739Template(msg.code, msg.opts || { profileId: activeProfile() });
      } else if (msg.type === "INSERT_APPROVAL" && Array.isArray(msg.approvers)) {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        await PCDT.insertMultiLeadershipApprovalBlocks(activeProfile(), msg.approvers, msg.blankLines || 11);
      }
    });
  }
  function cmdOpenInternalProposal(event) {
    openGalleryModeDialog(event, "internal");
  }
  function cmdOpenTemplateGallery(event) {
    openGalleryModeDialog(event, "gallery");
  }
  function cmdAddLandscapePage(event) {
    runRibbonAction(event, () => PCDT.insertOrientationBreak("landscape"));
  }
  function cmdAddPortraitPage(event) {
    runRibbonAction(event, () => PCDT.insertOrientationBreak("portrait"));
  }
  function cmdOpenSettingsStudio(event) {
    openRibbonDialog(event, "settings-studio.html?v=37", { height: 85, width: 85 }, async (msg) => {
      if (msg.type === "STUDIO_SAVED" && PCDT.loadOrgCatalog) {
        await PCDT.loadOrgCatalog(true);
      }
    });
  }

  // =========================================================================
  // NHÓM 6: HỆ THỐNG — CÀI ĐẶT CHUNG, AI/API & QUY ĐỊNH NỘI BỘ (v2.5)
  // =========================================================================
  function openSystemSettingsAtTab(event, tabName, opts = {}) {
    openRibbonDialog(
      event,
      `system-settings.html?tab=${tabName}&v=54`,
      { height: 84, width: 82 },
      async (msg) => {
        if (msg.type === "SYSTEM_SETTINGS_SAVED") {
          if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
          if (PCDT.applyUserDeptDefaultsForSession) PCDT.applyUserDeptDefaultsForSession();
        }
      },
      false,
      Boolean(opts && opts.isFull),
      () => {
        if (opts && opts.returnTo === "ai-composer") {
          setTimeout(() => cmdOpenAiComposer(null, Boolean(opts.isFull)), 220);
        }
      }
    );
  }
  function cmdOpenSysGeneral(event) {
    openSystemSettingsAtTab(event, "general");
  }
  function cmdOpenSysAi(event) {
    openSystemSettingsAtTab(event, "ai");
  }
  function cmdOpenSysRules(event) {
    openSystemSettingsAtTab(event, "rules");
  }
  function cmdOpenAboutVersion(event) {
    openRibbonDialog(event, "about-dialog.html?v=55", { height: 42, width: 44 }, async () => {});
  }

  // =========================================================================
  // NHÓM 4: TRỢ LÝ SOẠN THẢO AI & KIỂM TRA TRỰC TIẾP TRÊN WORD
  // =========================================================================
  function cmdOpenAiComposer(event, isFull = false) {
    const startAndOpen = async () => {
      try {
        if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
        ensureSessionHomeDeptApplied();
        if (PCDT.AiComposerEngine && PCDT.AiComposerEngine.captureWordContextForComposer) {
          await PCDT.AiComposerEngine.captureWordContextForComposer();
        }
      } catch (_e) {}

      openRibbonDialog(event, "ai-composer.html?v=55", { height: 88, width: 90 }, async (msg, dialog, curFull) => {
        const replyChild = (obj) => {
          try {
            if (dialog && typeof dialog.messageChild === "function") {
              dialog.messageChild(JSON.stringify(obj));
            }
          } catch (_e) {}
        };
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
        } else if (msg.type === "OPEN_SYSTEM_SETTINGS") {
          try { dialog.close(); } catch (_e) {}
          setTimeout(() => openSystemSettingsAtTab(null, msg.tab || "ai", { returnTo: msg.returnTo || "ai-composer", isFull: curFull }), 220);
        }
      }, false, isFull);
    };
    startAndOpen();
  }

  function cmdRibbonQuickSpellCheck(event) {
    runRibbonAction(event, async () => {
      const rawText = await Word.run(async (context) => {
        return await PCDT.extractCleanDocumentText(context);
      });
      if (!rawText || !rawText.trim()) return;

      const apiKey = (localStorage.getItem("gemini_api_key") || "").trim();
      const aiCfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "offline" };
      const canCallAi =
        aiCfg.provider === "ollama" ||
        (aiCfg.provider === "openai_compat" && navigator.onLine) ||
        (aiCfg.provider === "gemini" && navigator.onLine && !!apiKey);

      let issues = [];
      let label = "Chính tả Offline";

      if (aiCfg.provider !== "offline" && canCallAi && PCDT.runStep2Spelling) {
        try {
          const [aiSpell, localRules] = await Promise.all([
            PCDT.runStep2Spelling(apiKey, rawText),
            PCDT.runStep2OfflineSpelling(rawText, { rulesOnly: true })
          ]);
          const seen = new Set(aiSpell.map((it) => PCDT.normalizeText(it.quote || "")));
          issues = [...aiSpell];
          for (const r of localRules) {
            const nq = PCDT.normalizeText(r.quote || "");
            if (nq && !seen.has(nq)) {
              seen.add(nq);
              issues.push(r);
            }
          }
          label = aiCfg.provider === "ollama" ? `Chính tả AI (${aiCfg.ollamaModel || "Ollama"})` : "Chính tả Gemini AI";
        } catch (_err) {
          issues = await PCDT.runStep2OfflineSpelling(rawText);
          label = "Chính tả Offline (dự phòng)";
        }
      } else {
        issues = await PCDT.runStep2OfflineSpelling(rawText);
      }

      const filtered = PCDT.isIssueIgnored ? issues.filter((it) => !PCDT.isIssueIgnored(it)) : issues;
      await PCDT.highlightAndCommentIssuesInWord(filtered, label);
    });
  }

  function cmdRibbonQuickStep1Check(event) {
    runRibbonAction(event, async () => {
      const rawText = await Word.run(async (context) => {
        return await PCDT.extractCleanDocumentText(context);
      });
      if (!rawText || !rawText.trim()) return;

      const detected = PCDT.detectProfileFromDocument
        ? PCDT.detectProfileFromDocument(rawText)
        : { profileId: activeProfile() };
      const pid = detected.profileId || activeProfile();
      const docType = PCDT.detectDocTypeFromCatalog
        ? PCDT.detectDocTypeFromCatalog(rawText) || "Công văn"
        : "Công văn";

      const res1 = await PCDT.runStep1TechnicalAndHardRules(docType, pid);
      const issues = res1 && res1.step1Issues ? res1.step1Issues : [];
      const filtered = PCDT.isIssueIgnored ? issues.filter((it) => !PCDT.isIssueIgnored(it)) : issues;
      const def = PCDT.getProfileDefinition ? PCDT.getProfileDefinition(pid) : { shortName: pid };
      await PCDT.highlightAndCommentIssuesInWord(filtered, `Thể thức Bước 1 (${def.shortName})`);
    });
  }

  function cmdRibbonClearHighlights(event) {
    runRibbonAction(event, () => PCDT.clearAllIssueHighlightsInWord());
  }

  // =========================================================================
  // NHÓM 5: TIỆN ÍCH THAM MƯU
  // =========================================================================
  async function cmdReadVndAppend(event) {
    let sel = "";
    try {
      if (PCDT.getWordSelectionText) sel = await PCDT.getWordSelectionText();
    } catch (_e) {}
    const q = sel ? `&amount=${encodeURIComponent(sel)}` : "";
    openRibbonDialog(event, `money-dialog.html?v=41${q}`, { height: 38, width: 42 }, async (msg) => {
      if (msg.type === "APPLY_MONEY_TO_TEXT" && PCDT.convertSelectedVndToWords) {
        await PCDT.convertSelectedVndToWords(msg.mode || "append");
      }
    });
  }
  function cmdPageNumbers(event) {
    openRibbonDialog(event, "page-number-dialog.html?v=42", { height: 70, width: 46 }, async (msg, dialog) => {
      if (msg.type === "APPLY_PAGE_NUMBERS") {
        const res = PCDT.applyPageNumbersCustom
          ? await PCDT.applyPageNumbersCustom(msg.options || {})
          : { ok: false, error: "Chưa nạp applyPageNumbersCustom (hãy khởi động lại Word)." };
        if (res && !res.ok) {
          try { localStorage.setItem("pcdt_pn_result", JSON.stringify(res)); } catch (_e) {}
          return false;
        }
      } else if (msg.type === "REMOVE_PAGE_NUMBERS" && PCDT.removePageNumbers) {
        await PCDT.removePageNumbers();
      }
    });
  }
  function cmdPointNumbering(event) {
    runRibbonAction(event, () => PCDT.applyVietnamesePointNumbering());
  }
  function cmdCleanMarkdown(event) {
    runRibbonAction(event, () => PCDT.cleanMarkdownAndBlankLines());
  }
  function cmdDeleteAddinComments(event) {
    runRibbonAction(event, () => PCDT.deleteCommentsInWord(true));
  }
  function cmdDeleteAllComments(event) {
    runRibbonAction(event, () => PCDT.deleteCommentsInWord(false));
  }
  async function cmdQuickQrFromSelection(event) {
    let sel = "";
    try {
      if (PCDT.getWordSelectionText) sel = await PCDT.getWordSelectionText();
    } catch (_e) {}
    const q = sel ? `&text=${encodeURIComponent(sel)}` : "";
    openRibbonDialog(event, `qr-dialog.html?v=41${q}`, { height: 78, width: 64 }, async (msg) => {
      if (msg.type === "INSERT_CUSTOM_QR" && PCDT.insertCustomQrToWord) {
        await PCDT.insertCustomQrToWord({ dataUrl: msg.dataUrl, sizeCm: msg.sizeCm });
      }
    });
  }

  const actionsMap = {
    cmdFormatAllDefault,
    cmdFormatSelection,
    cmdFormatPunctuationFont,
    cmdConvertLegacyFonts,
    cmdCondenseLine,
    cmdOpenNd30Settings,
    cmdQuickMarginsA4,
    cmdOpenPageSetupDialog,
    cmdInsertHeader,
    cmdInsertThreeCanCu,
    cmdInsertSignature,
    cmdOpenApprovalPicker,
    cmdOpenUrgencyPicker,
    cmdInsertTemplateQD,
    cmdInsertTemplateCV,
    cmdInsertTemplateTTr,
    cmdInsertTemplateBC,
    cmdInsertTemplateTB,
    cmdInsertTemplateGM,
    cmdInsertTemplateBB,
    cmdOpenInternalProposal,
    cmdOpenTemplateGallery,
    cmdAddLandscapePage,
    cmdAddPortraitPage,
    cmdOpenSettingsStudio,
    cmdOpenSysGeneral,
    cmdOpenSysAi,
    cmdOpenSysRules,
    cmdOpenAboutVersion,
    cmdOpenAiComposer,
    cmdRibbonQuickSpellCheck,
    cmdRibbonQuickStep1Check,
    cmdRibbonClearHighlights,
    cmdReadVndAppend,
    cmdPageNumbers,
    cmdPointNumbering,
    cmdCleanMarkdown,
    cmdDeleteAddinComments,
    cmdDeleteAllComments,
    cmdQuickQrFromSelection
  };

  Object.keys(actionsMap).forEach((name) => {
    window[name] = actionsMap[name];
  });

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(() => {
      if (Office.actions && typeof Office.actions.associate === "function") {
        Object.keys(actionsMap).forEach((name) => {
          Office.actions.associate(name, actionsMap[name]);
        });
      }
    });
  }
})(window.PCDT);
