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

  function init() {
    if (window.PCDT && PCDT.applyUiThemeToDocument) PCDT.applyUiThemeToDocument();

    const qs = new URLSearchParams(window.location.search);
    const rawAmount = (qs.get("amount") || "").trim();
    const words = rawAmount && window.PCDT && PCDT.readVndAmountToWords
      ? PCDT.readVndAmountToWords(rawAmount)
      : "";

    const emptyPane = document.getElementById("moneyEmptyPane");
    const resultPane = document.getElementById("moneyResultPane");
    const btnCopy = document.getElementById("btnMoneyCopy");
    const btnReplace = document.getElementById("btnMoneyReplace");
    const btnAppend = document.getElementById("btnMoneyAppend");
    const btnClose = document.getElementById("btnMoneyClose");

    if (!words) {
      emptyPane.style.display = "block";
      resultPane.style.display = "none";
      btnClose.className = "btn btn-primary";
    } else {
      emptyPane.style.display = "none";
      resultPane.style.display = "block";
      document.getElementById("moneyRawDisplay").textContent = rawAmount;
      document.getElementById("moneyWordsDisplay").textContent = words;
      btnCopy.style.display = "inline-block";
      btnReplace.style.display = "inline-block";
      btnAppend.style.display = "inline-block";
      btnClose.className = "btn";

      btnCopy.onclick = async () => {
        try {
          if (navigator.clipboard && navigator.clipboard.writeText) {
            await navigator.clipboard.writeText(words);
          } else {
            const ta = document.createElement("textarea");
            ta.value = words;
            document.body.appendChild(ta);
            ta.select();
            document.execCommand("copy");
            ta.remove();
          }
          document.getElementById("moneyCopyNote").textContent = "✅ Đã sao chép chữ vào Clipboard!";
        } catch (_e) {
          document.getElementById("moneyCopyNote").textContent = "⚠️ Không thể copy tự động, hãy bôi đen dòng chữ ở trên và nhấn Ctrl+C.";
        }
      };

      btnAppend.onclick = () => {
        sendToParent({ type: "APPLY_MONEY_TO_TEXT", mode: "append", raw: rawAmount, words });
      };
      btnReplace.onclick = () => {
        sendToParent({ type: "APPLY_MONEY_TO_TEXT", mode: "replace", raw: rawAmount, words });
      };
    }

    btnClose.onclick = () => sendToParent({ type: "CLOSE_DIALOG" });
  }

  if (window.Office && Office.onReady) {
    Office.onReady(init);
  } else {
    document.addEventListener("DOMContentLoaded", init);
  }
})();
