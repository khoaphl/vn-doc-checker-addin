(function () {
  "use strict";

  function sendToParent(payload) {
    try {
      if (window.Office && Office.context && Office.context.ui && Office.context.ui.messageParent) {
        Office.context.ui.messageParent(JSON.stringify(payload));
        return;
      }
    } catch (_e) {}
    try {
      if (window.opener) window.opener.postMessage(JSON.stringify(payload), "*");
    } catch (_e2) {}
  }

  function applyToUi(cfg) {
    const d = cfg || (window.PCDT && PCDT.DEFAULT_ND30_SETTINGS) || {};
    document.getElementById("ndFontSize").value = String(d.fontSize ?? 13);
    document.getElementById("ndIndent").value = String(d.indent ?? 1.27);
    document.getElementById("ndLineSpacing").value = String(d.lineSpacing ?? 1.15);
    document.getElementById("ndSpaceAfter").value = String(d.spaceBeforeAfter ?? 6);
    document.getElementById("ndMarginTop").value = String(d.marginTop ?? 20);
    document.getElementById("ndMarginBottom").value = String(d.marginBottom ?? 20);
    document.getElementById("ndMarginLeft").value = String(d.marginLeft ?? 30);
    document.getElementById("ndMarginRight").value = String(d.marginRight ?? 15);
  }

  function readFromUi() {
    return {
      fontSize: parseInt(document.getElementById("ndFontSize").value, 10) || 13,
      indent: parseFloat(document.getElementById("ndIndent").value) || 1.27,
      lineSpacing: parseFloat(document.getElementById("ndLineSpacing").value) || 1.15,
      spaceBeforeAfter: parseInt(document.getElementById("ndSpaceAfter").value, 10) || 0,
      marginTop: parseInt(document.getElementById("ndMarginTop").value, 10) || 20,
      marginBottom: parseInt(document.getElementById("ndMarginBottom").value, 10) || 20,
      marginLeft: parseInt(document.getElementById("ndMarginLeft").value, 10) || 30,
      marginRight: parseInt(document.getElementById("ndMarginRight").value, 10) || 15
    };
  }

  function init() {
    if (window.PCDT && PCDT.applyUiThemeToDocument) PCDT.applyUiThemeToDocument();
    const current = window.PCDT && PCDT.getND30Defaults ? PCDT.getND30Defaults() : {};
    applyToUi(current);

    document.getElementById("btnNdReset").onclick = () => {
      const def = (window.PCDT && PCDT.DEFAULT_ND30_SETTINGS) || {};
      applyToUi(def);
    };

    document.getElementById("btnNdSave").onclick = () => {
      const settings = readFromUi();
      if (window.PCDT && PCDT.saveND30Defaults) {
        PCDT.saveND30Defaults(settings);
      }
      sendToParent({ type: "SAVE_ND30_DEFAULTS", settings });
    };

    document.getElementById("btnNdClose").onclick = () => {
      sendToParent({ type: "CLOSE_DIALOG" });
    };
  }

  if (window.Office && Office.onReady) {
    Office.onReady(init);
  } else {
    document.addEventListener("DOMContentLoaded", init);
  }
})();
