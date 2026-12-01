window.PCDT = window.PCDT || {};

(function (PCDT) {
  function runRibbonAction(event, fn) {
    Promise.resolve()
      .then(fn)
      .catch((err) => {
        console.error("[PCĐT Ribbon]", err);
      })
      .finally(() => {
        try {
          if (event && typeof event.completed === "function") {
            event.completed();
          }
        } catch (_e) {}
      });
  }

  function activeProfile() {
    return PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
  }

  // --- Nhóm 2: Chuẩn hóa NĐ 30 ---
  function cmdFormatSelection(event) {
    runRibbonAction(event, () => PCDT.formatSelectionND30());
  }
  function cmdCleanMarkdown(event) {
    runRibbonAction(event, () => PCDT.cleanMarkdownAndBlankLines());
  }
  function cmdPageNumbers(event) {
    runRibbonAction(event, () => PCDT.applyPageNumbersND30());
  }
  function cmdConvertLegacyFonts(event) {
    runRibbonAction(event, () => PCDT.convertDocumentLegacyFonts());
  }
  function cmdCondenseLine(event) {
    runRibbonAction(event, () => PCDT.condenseSelectedParagraph(-0.2));
  }

  // --- Nhóm 3: Thể thức & Mẫu ---
  function cmdInsertHeader(event) {
    runRibbonAction(event, () => PCDT.insertHeaderBlock(activeProfile(), "Công văn"));
  }
  function cmdInsertThreeCanCu(event) {
    runRibbonAction(event, () => PCDT.insertThreeFoundationalCanCu());
  }
  function cmdInsertSignature(event) {
    runRibbonAction(event, () => PCDT.insertSignatureAndRecipientBlock(activeProfile(), "Công văn"));
  }
  function cmdInsertTemplateQD(event) {
    runRibbonAction(event, () => PCDT.insertDocumentTemplate(activeProfile(), "Quyết định"));
  }
  function cmdInsertTemplateCV(event) {
    runRibbonAction(event, () => PCDT.insertDocumentTemplate(activeProfile(), "Công văn"));
  }
  function cmdInsertTemplateTTr(event) {
    runRibbonAction(event, () => PCDT.insertDocumentTemplate(activeProfile(), "Tờ trình"));
  }
  function cmdInsertTemplateBC(event) {
    runRibbonAction(event, () => PCDT.insertDocumentTemplate(activeProfile(), "Báo cáo"));
  }

  // --- Nhóm 4: Tiện ích Tham mưu ---
  function cmdReadVndAppend(event) {
    runRibbonAction(event, () => PCDT.convertSelectedVndToWords("append"));
  }
  function cmdDeleteAddinComments(event) {
    runRibbonAction(event, () => PCDT.deleteCommentsInWord(true));
  }
  function cmdDeleteAllComments(event) {
    runRibbonAction(event, () => PCDT.deleteCommentsInWord(false));
  }
  function cmdQuickQrFromSelection(event) {
    runRibbonAction(event, () => PCDT.insertQrCodeToWord("", 3.0, "#000000"));
  }

  const actionsMap = {
    cmdFormatSelection,
    cmdCleanMarkdown,
    cmdPageNumbers,
    cmdConvertLegacyFonts,
    cmdCondenseLine,
    cmdInsertHeader,
    cmdInsertThreeCanCu,
    cmdInsertSignature,
    cmdInsertTemplateQD,
    cmdInsertTemplateCV,
    cmdInsertTemplateTTr,
    cmdInsertTemplateBC,
    cmdReadVndAppend,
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
