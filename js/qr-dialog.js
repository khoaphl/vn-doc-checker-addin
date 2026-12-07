(function () {
  "use strict";

  let pixelStyle = "square";
  let eyeStyle = "square";
  let lastDataUrl = "";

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

  function updatePreview() {
    const text = document.getElementById("qrContentInput").value.trim();
    document.getElementById("qrCharCount").textContent = `${text.length} ký tự`;
    const ecc = document.getElementById("qrEccSel").value || "M";
    document.getElementById("qrEccBadge").textContent = `ECC ${ecc}`;

    const fgColor = document.getElementById("qrFgHex").value.trim() || "#003366";
    const bgColor = document.getElementById("qrBgHex").value.trim() || "#ffffff";
    const transparentBg = document.getElementById("chkQrTransparent").checked;
    const frame = document.getElementById("qrPreviewFrame");
    const errEl = document.getElementById("qrErrMsg");
    const imgEl = document.getElementById("qrPreviewImg");
    const metaEl = document.getElementById("qrResMeta");

    frame.classList.toggle("checker", transparentBg);

    const payloadText = text || "https://example.com";
    try {
      const info = window.PCDT && PCDT.renderQrCustomInfo
        ? PCDT.renderQrCustomInfo(payloadText, { ecc, fgColor, bgColor, transparentBg, pixelStyle, eyeStyle, scale: 12 })
        : { dataUrl: "", width: 0, height: 0 };
      lastDataUrl = info.dataUrl;
      imgEl.src = info.dataUrl;
      metaEl.textContent = `${info.width} × ${info.height} px • PNG`;
      errEl.textContent = text ? "" : "Đang hiển thị mã mẫu (hãy nhập nội dung cần tạo QR).";
      errEl.style.color = text ? "#16a34a" : "#64748b";
    } catch (err) {
      lastDataUrl = "";
      errEl.style.color = "#dc2626";
      errEl.textContent = err.message || "Không thể tạo mã QR cho nội dung này.";
    }
  }

  function wireColorPair(pickerId, hexId, swatchesId) {
    const picker = document.getElementById(pickerId);
    const hex = document.getElementById(hexId);
    const swWrap = document.getElementById(swatchesId);

    picker.oninput = () => {
      hex.value = picker.value.toUpperCase();
      swWrap.querySelectorAll(".swatch").forEach((s) => s.classList.toggle("active", s.dataset.color.toLowerCase() === picker.value.toLowerCase()));
      updatePreview();
    };
    hex.oninput = () => {
      const v = hex.value.trim();
      if (/^#[0-9a-f]{6}$/i.test(v)) {
        picker.value = v;
        swWrap.querySelectorAll(".swatch").forEach((s) => s.classList.toggle("active", s.dataset.color.toLowerCase() === v.toLowerCase()));
        updatePreview();
      }
    };
    swWrap.querySelectorAll(".swatch").forEach((btn) => {
      btn.onclick = () => {
        const c = btn.dataset.color;
        picker.value = c;
        hex.value = c.toUpperCase();
        swWrap.querySelectorAll(".swatch").forEach((s) => s.classList.toggle("active", s === btn));
        updatePreview();
      };
    });
  }

  function init() {
    if (window.PCDT && PCDT.applyUiThemeToDocument) PCDT.applyUiThemeToDocument();

    const qs = new URLSearchParams(window.location.search);
    const initText = (qs.get("text") || "").trim();
    const inp = document.getElementById("qrContentInput");
    inp.value = initText || "ĐƠN VỊ MẪU";
    inp.oninput = updatePreview;

    wireColorPair("qrFgPicker", "qrFgHex", "qrFgSwatches");
    wireColorPair("qrBgPicker", "qrBgHex", "qrBgSwatches");
    document.getElementById("chkQrTransparent").onchange = updatePreview;
    document.getElementById("qrEccSel").onchange = updatePreview;

    document.querySelectorAll("#qrPixelGroup .seg-btn").forEach((b) => {
      b.onclick = () => {
        pixelStyle = b.dataset.val;
        document.querySelectorAll("#qrPixelGroup .seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        updatePreview();
      };
    });
    document.querySelectorAll("#qrEyeGroup .seg-btn").forEach((b) => {
      b.onclick = () => {
        eyeStyle = b.dataset.val;
        document.querySelectorAll("#qrEyeGroup .seg-btn").forEach((x) => x.classList.toggle("active", x === b));
        updatePreview();
      };
    });

    document.getElementById("btnQrPaste").onclick = async () => {
      try {
        if (navigator.clipboard && navigator.clipboard.readText) {
          const clip = await navigator.clipboard.readText();
          if (clip) {
            inp.value = clip.trim();
            updatePreview();
          }
        }
      } catch (_e) {
        document.getElementById("qrErrMsg").textContent = "Trình duyệt chặn đọc Clipboard tự động, hãy bấm Ctrl+V vào ô nhập.";
      }
    };
    document.getElementById("btnQrClear").onclick = () => {
      inp.value = "";
      updatePreview();
      inp.focus();
    };

    document.getElementById("btnQrInsert").onclick = () => {
      if (!lastDataUrl) return;
      const sizeCm = parseFloat(document.getElementById("qrSizeSel").value) || 2.5;
      sendToParent({ type: "INSERT_CUSTOM_QR", dataUrl: lastDataUrl, sizeCm });
    };

    document.getElementById("btnQrCopyImg").onclick = async () => {
      if (!lastDataUrl) return;
      try {
        const res = await fetch(lastDataUrl);
        const blob = await res.blob();
        await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
        const errEl = document.getElementById("qrErrMsg");
        errEl.style.color = "#16a34a";
        errEl.textContent = "✅ Đã sao chép ảnh QR vào Clipboard!";
      } catch (_e) {
        const errEl = document.getElementById("qrErrMsg");
        errEl.style.color = "#dc2626";
        errEl.textContent = "⚠️ Trình duyệt không hỗ trợ copy ảnh trực tiếp, hãy dùng Lưu tệp ảnh.";
      }
    };

    document.getElementById("btnQrSaveFile").onclick = () => {
      if (!lastDataUrl) return;
      const a = document.createElement("a");
      a.href = lastDataUrl;
      a.download = `qr-pcdt-${Date.now()}.png`;
      document.body.appendChild(a);
      a.click();
      a.remove();
    };

    document.getElementById("btnQrClose").onclick = () => sendToParent({ type: "CLOSE_DIALOG" });

    updatePreview();
  }

  if (window.Office && Office.onReady) {
    Office.onReady(init);
  } else {
    document.addEventListener("DOMContentLoaded", init);
  }
})();
