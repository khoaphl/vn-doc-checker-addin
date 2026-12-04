(function () {
  const PAPER_MM = {
    A4: { w: 210, h: 297 },
    A5: { w: 148, h: 210 },
    A3: { w: 297, h: 420 },
    Letter: { w: 215.9, h: 279.4 }
  };

  function getSelectedOrientation() {
    const checked = document.querySelector('input[name="psOrientation"]:checked');
    return checked ? checked.value : "portrait";
  }

  function setOrientation(val) {
    const r = document.querySelector(`input[name="psOrientation"][value="${val === "landscape" ? "landscape" : "portrait"}"]`);
    if (r) r.checked = true;
  }

  function readFormConfig() {
    return {
      paperSize: document.getElementById("psPaperSize").value || "A4",
      orientation: getSelectedOrientation(),
      marginTop: Number(document.getElementById("psTop").value) || 20,
      marginBottom: Number(document.getElementById("psBottom").value) || 20,
      marginLeft: Number(document.getElementById("psLeft").value) || 30,
      marginRight: Number(document.getElementById("psRight").value) || 15,
      gutterMm: Number(document.getElementById("psGutter").value) || 0,
      gutterPos: document.getElementById("psGutterPos").value || "left",
      headerDistMm: Number(document.getElementById("psHeaderDist").value) || 10,
      footerDistMm: Number(document.getElementById("psFooterDist").value) || 10,
      mirrorMargins: Boolean(document.getElementById("psMirror").checked),
      scope: document.getElementById("psScope").value || "whole"
    };
  }

  function loadStandardToForm() {
    const PCDT = window.PCDT || {};
    const pid = PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
    const std = PCDT.getStandardConfig ? PCDT.getStandardConfig(pid) : null;
    if (!std) return;

    const sub = document.getElementById("activeStdSub");
    if (sub) sub.textContent = `PC Đồng Tháp • Quy chuẩn hiện tại: ${std.name}`;

    document.getElementById("psPaperSize").value = std.paperSize || "A4";
    setOrientation(std.orientation || "portrait");
    document.getElementById("psTop").value = std.marginTop ?? 20;
    document.getElementById("psBottom").value = std.marginBottom ?? 20;
    document.getElementById("psLeft").value = std.marginLeft ?? 30;
    document.getElementById("psRight").value = std.marginRight ?? 15;
    document.getElementById("psGutter").value = std.gutterMm ?? 0;
    document.getElementById("psGutterPos").value = std.gutterPos || "left";
    document.getElementById("psHeaderDist").value = std.headerDistMm ?? 10;
    document.getElementById("psFooterDist").value = std.footerDistMm ?? 10;
    document.getElementById("psMirror").checked = Boolean(std.mirrorMargins);
    renderSvgPreview();
  }

  function renderSvgPreview() {
    const cfg = readFormConfig();
    const base = PAPER_MM[cfg.paperSize] || PAPER_MM.A4;
    const wMm = cfg.orientation === "landscape" ? base.h : base.w;
    const hMm = cfg.orientation === "landscape" ? base.w : base.h;

    const maxBox = 156;
    const scale = Math.min(maxBox / wMm, maxBox / hMm);
    const pw = Math.round(wMm * scale);
    const ph = Math.round(hMm * scale);
    const px = Math.round((180 - pw) / 2);
    const py = Math.round((180 - ph) / 2);

    const gLeft = cfg.gutterPos === "left" ? cfg.gutterMm : 0;
    const gTop = cfg.gutterPos === "top" ? cfg.gutterMm : 0;

    const ml = Math.max(4, Math.round((cfg.marginLeft + gLeft) * scale));
    const mr = Math.max(4, Math.round(cfg.marginRight * scale));
    const mt = Math.max(4, Math.round((cfg.marginTop + gTop) * scale));
    const mb = Math.max(4, Math.round(cfg.marginBottom * scale));

    const cw = Math.max(12, pw - ml - mr);
    const ch = Math.max(12, ph - mt - mb);
    const cx = px + ml;
    const cy = py + mt;

    const gutterRect =
      cfg.gutterMm > 0
        ? cfg.gutterPos === "left"
          ? `<rect x="${px}" y="${py}" width="${Math.max(3, Math.round(cfg.gutterMm * scale))}" height="${ph}" fill="#dbeafe" />`
          : `<rect x="${px}" y="${py}" width="${pw}" height="${Math.max(3, Math.round(cfg.gutterMm * scale))}" fill="#dbeafe" />`
        : "";

    const svg = document.getElementById("pagePreviewSvg");
    if (svg) {
      svg.innerHTML = `
        <rect x="${px + 2}" y="${py + 3}" width="${pw}" height="${ph}" rx="3" fill="#cbd5e1" opacity="0.45" />
        <rect x="${px}" y="${py}" width="${pw}" height="${ph}" rx="2" fill="#eff6ff" stroke="#1d5bd6" stroke-width="1.5" />
        ${gutterRect}
        <rect x="${cx}" y="${cy}" width="${cw}" height="${ch}" fill="#ffffff" stroke="#3b82f6" stroke-width="1" />
        <rect x="${cx + 5}" y="${cy + 7}" width="${Math.max(10, Math.round(cw * 0.52))}" height="3.5" rx="1" fill="#64748b" />
        <rect x="${cx + 5}" y="${cy + 14}" width="${Math.max(10, Math.round(cw * 0.85))}" height="2.5" rx="1" fill="#cbd5e1" />
        <rect x="${cx + 5}" y="${cy + 20}" width="${Math.max(10, Math.round(cw * 0.78))}" height="2.5" rx="1" fill="#cbd5e1" />
        <rect x="${cx + 5}" y="${cy + 26}" width="${Math.max(10, Math.round(cw * 0.65))}" height="2.5" rx="1" fill="#cbd5e1" />
      `;
    }

    const dirTxt = cfg.orientation === "landscape" ? "Ngang" : "Đứng";
    const cap = document.getElementById("previewCaption");
    if (cap) {
      cap.textContent = `${cfg.paperSize} ${dirTxt} · ${cfg.marginTop}-${cfg.marginBottom}-${cfg.marginLeft}-${cfg.marginRight} mm`;
    }
  }

  function sendToParent(msgObj) {
    const str = JSON.stringify(msgObj);
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
      Office.context.ui.messageParent(str);
    } else {
      window.close();
    }
  }

  function initDialog() {
    loadStandardToForm();

    ["psPaperSize", "psTop", "psBottom", "psLeft", "psRight", "psGutter", "psGutterPos", "psHeaderDist", "psFooterDist", "psMirror"].forEach(
      (id) => {
        const el = document.getElementById(id);
        if (el) {
          el.oninput = renderSvgPreview;
          el.onchange = renderSvgPreview;
        }
      }
    );
    document.querySelectorAll('input[name="psOrientation"]').forEach((r) => {
      r.onchange = renderSvgPreview;
    });

    document.querySelectorAll(".preset-btn").forEach((btn) => {
      btn.onclick = () => {
        const parts = (btn.getAttribute("data-preset") || "20,20,30,15").split(",").map(Number);
        document.getElementById("psTop").value = parts[0];
        document.getElementById("psBottom").value = parts[1];
        document.getElementById("psLeft").value = parts[2];
        document.getElementById("psRight").value = parts[3];
        renderSvgPreview();
      };
    });

    document.getElementById("btnResetStd").onclick = loadStandardToForm;
    document.getElementById("btnApplyMargins").onclick = () => {
      const cfg = readFormConfig();
      // Cũng cập nhật vào quy chuẩn hiện tại nếu người dùng bấm áp dụng cho toàn bộ
      sendToParent({ type: "APPLY_PAGE_SETUP", config: cfg });
    };
    document.getElementById("btnCloseDlg").onclick = () => {
      sendToParent({ type: "CLOSE_DIALOG" });
    };
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(initDialog);
  } else {
    window.addEventListener("DOMContentLoaded", initDialog);
  }
})();
