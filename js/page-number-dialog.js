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

  function syncModeUi() {
    const mode = document.querySelector('input[name="pnMode"]:checked')?.value || "from_start";
    const isStart = mode === "from_start";
    document.getElementById("cardFromStart").classList.toggle("active", isStart);
    document.getElementById("cardFromPage").classList.toggle("active", !isStart);
    document.getElementById("subFromStart").classList.toggle("disabled", !isStart);
    document.getElementById("subFromPage").classList.toggle("disabled", isStart);

    const matchOrder = document.getElementById("chkMatchPageOrder").checked;
    const inpStartNum = document.getElementById("inpStartNum");
    const inpStartPage = document.getElementById("inpStartPage");
    if (matchOrder) {
      inpStartNum.value = Math.max(1, parseInt(inpStartPage.value, 10) || 1);
      inpStartNum.disabled = true;
    } else {
      inpStartNum.disabled = false;
    }
  }

  let inited = false;
  function init() {
    if (inited) return;
    inited = true;
    if (window.PCDT && PCDT.applyUiThemeToDocument) PCDT.applyUiThemeToDocument();

    document.querySelectorAll('input[name="pnMode"]').forEach((r) => {
      r.onchange = syncModeUi;
    });
    document.getElementById("chkMatchPageOrder").onchange = syncModeUi;
    document.getElementById("inpStartPage").oninput = syncModeUi;

    document.getElementById("btnPnApply").onclick = () => {
      const mode = document.querySelector('input[name="pnMode"]:checked')?.value || "from_start";
      const hideFirstPage = document.getElementById("chkHideFirstPage").checked;
      const startPage = Math.max(1, parseInt(document.getElementById("inpStartPage").value, 10) || 2);
      const matchPageOrder = document.getElementById("chkMatchPageOrder").checked;
      const startNum = matchPageOrder
        ? startPage
        : Math.max(1, parseInt(document.getElementById("inpStartNum").value, 10) || 1);
      const position = document.querySelector('input[name="pnPos"]:checked')?.value || "top_center";

      const stEl = document.getElementById("pnDlgStatus");
      if (stEl) {
        stEl.style.color = "#1d5bd6";
        stEl.textContent = "⏳ Đang áp dụng vào Word...";
      }
      try { localStorage.removeItem("pcdt_pn_result"); } catch (_e) {}

      sendToParent({
        type: "APPLY_PAGE_NUMBERS",
        options: { mode, hideFirstPage, startPage, startNum, matchPageOrder, position }
      });

      let tries = 0;
      const timer = setInterval(() => {
        tries++;
        try {
          const raw = localStorage.getItem("pcdt_pn_result");
          if (raw) {
            clearInterval(timer);
            const res = JSON.parse(raw);
            if (!res.ok && stEl) {
              stEl.style.color = "#dc2626";
              stEl.textContent = "❌ " + (res.error || "Không áp dụng được số trang.");
            }
            return;
          }
        } catch (_e2) {}
        if (tries >= 25) {
          clearInterval(timer);
          if (stEl && stEl.textContent.includes("Đang áp dụng")) {
            stEl.style.color = "#b45309";
            stEl.textContent = "⚠️ Word chưa phản hồi (hãy thử khởi động lại Word nếu bấm từ Ribbon).";
          }
        }
      }, 160);
    };

    document.getElementById("btnPnRemove").onclick = () => {
      sendToParent({ type: "REMOVE_PAGE_NUMBERS" });
    };

    document.getElementById("btnPnClose").onclick = () => {
      sendToParent({ type: "CLOSE_DIALOG" });
    };

    syncModeUi();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }
  if (window.Office && Office.onReady) {
    Office.onReady(init);
  }
})();
