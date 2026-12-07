window.PCDT = window.PCDT || {};

(function (PCDT) {
  function setStatus(msg) {
    const el = document.getElementById("status");
    if (el) el.textContent = msg;
  }

  function setStepState(stepNumber, state) {
    const bar = document.getElementById("stepsBar");
    if (bar) bar.style.display = "flex";
    const pill = document.getElementById(`step${stepNumber}Pill`);
    if (!pill) return;
    pill.classList.remove("active", "done", "skipped");
    if (state === "active") pill.classList.add("active");
    if (state === "done") pill.classList.add("done");
    if (state === "skipped") pill.classList.add("skipped");
  }

  function resetStepsUI() {
    [1, 2, 3].forEach((n) => setStepState(n, ""));
    const labels = { 1: "B1. Kỹ thuật", 2: "B2. Chính tả", 3: "B3. Hợp lệ" };
    [1, 2, 3].forEach((n) => {
      const pill = document.getElementById(`step${n}Pill`);
      if (pill) pill.textContent = labels[n];
    });
  }

  function escapeHtml(str) {
    return (str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function ptToMm(pt) {
    return Math.round((pt / 2.83465) * 10) / 10;
  }

  function mmToPt(mm) {
    return mm * 2.83465;
  }

  function cmToPt(cm) {
    return cm * 28.3465;
  }

  function normalizeText(str) {
    return (str || "").replace(/[\s\u00A0\u200B\v\f\r\n]+/g, " ").trim().toLowerCase();
  }

  /**
   * Đọc văn bản sạch từ Word, chuyển mọi ngắt dòng mềm (Shift+Enter, \v, \r)
   * thành \n để tránh lỗi dính chữ trong bảng hoặc tiêu đề.
   */
  async function extractCleanDocumentText(context) {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    const lines = paragraphs.items.map((p) =>
      (p.text || "").replace(/[\v\u000b\r]/g, "\n").trim()
    );
    return lines.filter((l) => l.length > 0).join("\n");
  }

  /**
   * Tìm kiếm thông minh trong Word (hỗ trợ cả ngoài bảng lẫn sâu trong ô Table).
   */
  async function findTargetInWord(context, quoteText) {
    if (!quoteText || !quoteText.trim()) return null;

    const parts = quoteText
      .split(/[\r\n\t\v\f\u000b]+/)
      .map((s) => s.trim())
      .filter((s) => s.length >= 2)
      .sort((a, b) => b.length - a.length);

    if (parts.length === 0) return null;

    const mainPart = parts[0];
    const candidates = [];
    if (mainPart.length <= 255) candidates.push(mainPart);
    if (mainPart.length > 80) candidates.push(mainPart.slice(0, 80).trim());
    if (mainPart.length > 35) candidates.push(mainPart.slice(0, 35).trim());
    if (mainPart.length > 18) candidates.push(mainPart.slice(0, 18).trim());

    for (const cand of candidates) {
      if (!cand) continue;
      try {
        const results = context.document.body.search(cand, {
          matchCase: false,
          matchWholeWord: false
        });
        results.load("items");
        await context.sync();
        if (results.items.length > 0) return results.items[0];

        const nfdCand = cand.normalize("NFD");
        if (nfdCand !== cand) {
          const nfdRes = context.document.body.search(nfdCand, {
            matchCase: false,
            matchWholeWord: false
          });
          nfdRes.load("items");
          await context.sync();
          if (nfdRes.items.length > 0) return nfdRes.items[0];
        }
      } catch (e) {}
    }

    const targetNorm = normalizeText(mainPart.slice(0, 40));
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();

    for (const table of tables.items) {
      for (const cand of candidates) {
        if (!cand) continue;
        try {
          const tRes = table.search(cand, { matchCase: false, matchWholeWord: false });
          tRes.load("items");
          await context.sync();
          if (tRes.items.length > 0) return tRes.items[0];
        } catch (e) {}
      }

      const rows = table.rows;
      rows.load("items");
      await context.sync();
      for (const row of rows.items) {
        const cells = row.cells;
        cells.load("items/body/text");
        await context.sync();
        for (const cell of cells.items) {
          if (normalizeText(cell.body.text).includes(targetNorm)) {
            return cell.body;
          }
        }
      }
    }

    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    for (const p of paragraphs.items) {
      if (normalizeText(p.text).includes(targetNorm)) {
        return p;
      }
    }

    return null;
  }

  async function navigateToIssue(quoteText) {
    try {
      await Word.run(async (context) => {
        const target = await findTargetInWord(context, quoteText);
        if (target) {
          target.select();
          await context.sync();
        } else {
          alert("Không tìm thấy vị trí đoạn trích dẫn này (có thể bạn đã sửa hoặc xóa nội dung này).");
        }
      });
    } catch (err) {
      alert("Lỗi khi di chuyển đến vị trí lỗi: " + err.message);
    }
  }

  async function insertWordComment(quoteText, commentBody) {
    try {
      await Word.run(async (context) => {
        const target = await findTargetInWord(context, quoteText);
        if (target) {
          const range = typeof target.getRange === "function" ? target.getRange() : target;
          const taggedComment = commentBody.startsWith("[PCĐT]") ? commentBody : `[PCĐT] ${commentBody}`;
          range.insertComment(taggedComment);
          target.select();
          await context.sync();
        } else {
          alert("Không tìm thấy chính xác đoạn trích dẫn này trong văn bản.");
        }
      });
    } catch (err) {
      alert("Lỗi khi chèn Comment: " + err.message);
    }
  }

  function stripVnDiacritics(str) {
    return (str || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/Đ/g, "D")
      .toLowerCase();
  }

  /**
   * Khôi phục chuỗi thay thế đầy đủ nếu AI lỡ chỉ trả về 1 từ sửa ngắn hơn cụm quote
   * (VD: quote="móng bê tông cốt thép đỗ tại chỗ", replacement="đổ" -> "móng bê tông cốt thép đổ tại chỗ").
   */
  function resolveSafeReplacement(quoteText, replacementText) {
    const q = (quoteText || "").trim();
    const r = (replacementText || "").trim();
    if (!q || !r) return { safeText: r, needsConfirm: false };

    const qWords = q.split(/\s+/);
    const rWords = r.split(/\s+/);

    if (qWords.length >= 2 && rWords.length === 1 && r.length < q.length * 0.6) {
      const rBase = stripVnDiacritics(r);
      const matchIdx = qWords.findIndex((w) => {
        const cleanW = w.replace(/[.,;:!?()"'“”]/g, "");
        return stripVnDiacritics(cleanW) === rBase && cleanW !== r;
      });
      if (matchIdx !== -1) {
        const updatedWords = [...qWords];
        const orig = updatedWords[matchIdx];
        const prefix = orig.match(/^[("'“]*/)?.[0] || "";
        const suffix = orig.match(/[.,;:!?)"'”]*$/)?.[0] || "";
        updatedWords[matchIdx] = prefix + r + suffix;
        return { safeText: updatedWords.join(" "), needsConfirm: false };
      }
      return { safeText: r, needsConfirm: true };
    }

    if (q.length >= 15 && r.length < q.length * 0.55) {
      return { safeText: r, needsConfirm: true };
    }

    return { safeText: r, needsConfirm: false };
  }

  /**
   * Thu hẹp cặp (quote, replacement) về đúng đoạn khác biệt + 1-2 từ ngữ cảnh hai bên
   * để tìm & thay thế chính xác trong Word mà không bị cắt ngắn ở 80 ký tự hay ghi đè lặp chữ.
   */
  function narrowDiffSpan(q, r) {
    if (!q || !r || q === r) return { searchQuote: q, replaceText: r };
    const qWords = q.split(/\s+/);
    const rWords = r.split(/\s+/);
    let prefix = 0;
    while (prefix < qWords.length && prefix < rWords.length && qWords[prefix] === rWords[prefix]) {
      prefix++;
    }
    let suffix = 0;
    while (
      suffix < qWords.length - prefix &&
      suffix < rWords.length - prefix &&
      qWords[qWords.length - 1 - suffix] === rWords[rWords.length - 1 - suffix]
    ) {
      suffix++;
    }
    if (prefix === 0 && suffix === 0) return { searchQuote: q, replaceText: r };

    const startIdx = Math.max(0, prefix - 2);
    const qEndIdx = Math.min(qWords.length, qWords.length - suffix + 2);
    const rEndIdx = Math.min(rWords.length, rWords.length - suffix + 2);
    const narrowedQ = qWords.slice(startIdx, qEndIdx).join(" ");
    const narrowedR = rWords.slice(startIdx, rEndIdx).join(" ");
    if (narrowedQ.length >= 4 && narrowedQ.length <= 240) {
      return { searchQuote: narrowedQ, replaceText: narrowedR };
    }
    return { searchQuote: q, replaceText: r };
  }

  async function applyAutoFix(quoteText, replacementText, btnElement, onFixedCallback) {
    try {
      const { safeText, needsConfirm } = resolveSafeReplacement(quoteText, replacementText);
      if (needsConfirm) {
        const ok = confirm(
          `Cảnh báo: Chuỗi thay thế "${safeText}" ngắn hơn nhiều so với đoạn gốc "${quoteText}".\nBạn có chắc chắn muốn thay thế toàn bộ đoạn gốc không?`
        );
        if (!ok) return;
      }

      const { searchQuote, replaceText } = narrowDiffSpan((quoteText || "").trim(), safeText);

      await Word.run(async (context) => {
        const target = await findTargetInWord(context, searchQuote);
        if (target && typeof target.insertText === "function") {
          target.load("text");
          await context.sync();
          const foundNorm = normalizeText(target.text || "");
          const expectedNorm = normalizeText(searchQuote);
          if (expectedNorm.length > 20 && foundNorm.length < expectedNorm.length * 0.75) {
            alert("Không khớp trọn vẹn đoạn trích dẫn trong Word nên đã hủy sửa tự động để tránh lặp chữ. Vui lòng sửa thủ công tại vị trí đã tô.");
            target.select();
            await context.sync();
            return;
          }

          if (typeof target.font !== "undefined") {
            target.font.highlightColor = null;
          }
          target.insertText(replaceText, Word.InsertLocation.replace);
          target.select();
          await context.sync();

          btnElement.textContent = "✅ Đã sửa";
          btnElement.disabled = true;
          btnElement.style.background = "#16a34a";
          if (onFixedCallback) onFixedCallback();
        } else {
          alert("Không tìm thấy chính xác cụm từ lỗi để thay thế.");
        }
      });
    } catch (err) {
      alert("Lỗi khi sửa tự động: " + err.message);
    }
  }

  let activeHighlightQuotes = [];

  async function toggleHighlightIssuesInWord(issues, btnEl) {
    try {
      await Word.run(async (context) => {
        if (activeHighlightQuotes.length > 0) {
          for (const q of activeHighlightQuotes) {
            try {
              const target = await findTargetInWord(context, q);
              if (target && target.font) {
                target.font.highlightColor = null;
              }
            } catch (_e) {}
          }
          await context.sync();
          activeHighlightQuotes = [];
          if (btnEl) {
            btnEl.textContent = "🖍 Đánh dấu lỗi trên Word";
            btnEl.dataset.active = "0";
          }
          setStatus("Đã xóa màu đánh dấu lỗi trên tài liệu Word.");
          return;
        }

        const quotesToHighlight = [];
        let count = 0;
        for (const item of issues || []) {
          if (!item || !item.quote) continue;
          const { searchQuote } = narrowDiffSpan(item.quote.trim(), (item.replacement || "").trim());
          const q = (searchQuote || item.quote).trim();
          if (!q) continue;
          try {
            const target = await findTargetInWord(context, q);
            if (target && target.font) {
              target.font.highlightColor = item.category === "Chính tả" ? "Yellow" : "Turquoise";
              quotesToHighlight.push(q);
              count++;
            }
          } catch (_e) {}
        }
        await context.sync();
        activeHighlightQuotes = quotesToHighlight;
        if (btnEl) {
          btnEl.textContent = `🧹 Bỏ đánh dấu (${count})`;
          btnEl.dataset.active = "1";
        }
        setStatus(`Đã tô màu đánh dấu ${count} vị trí lỗi trực tiếp trên trang Word.`);
      });
    } catch (err) {
      alert("Lỗi khi đánh dấu trên Word: " + err.message);
    }
  }

  /**
   * Cách A cho nút Kiểm tra AI trực tiếp từ Ribbon:
   * Tô vàng/xanh ngọc các vị trí lỗi + tự động gắn Comment [PCĐT] ngay trên văn bản Word
   */
  async function highlightAndCommentIssuesInWord(issues, labelPrefix = "Kiểm tra nhanh") {
    const list = Array.isArray(issues) ? issues : [];
    if (list.length === 0) {
      setStatus(`✅ ${labelPrefix}: Không phát hiện lỗi nào!`);
      return { highlighted: 0, commented: 0 };
    }
    let highlighted = 0;
    let commented = 0;
    try {
      await Word.run(async (context) => {
        const supportsComment = Office.context.requirements.isSetSupported("WordApi", "1.4");
        const firstPara = context.document.body.paragraphs.getFirst();
        const capped = list.slice(0, 40);

        for (const item of capped) {
          const textMsg = `[PCĐT] [${item.category || labelPrefix}] ${item.issue || ""}${item.suggestion ? "\n👉 Đề xuất: " + item.suggestion : ""}`;
          let target = null;
          if (item.quote) {
            const { searchQuote } = narrowDiffSpan(item.quote.trim(), (item.replacement || "").trim());
            const q = (searchQuote || item.quote).trim();
            if (q) {
              try {
                target = await findTargetInWord(context, q);
              } catch (_e) {}
            }
          }
          if (target) {
            if (target.font) {
              target.font.highlightColor = item.category === "Chính tả" ? "Yellow" : "Turquoise";
              highlighted++;
            }
            if (supportsComment && typeof target.insertComment === "function") {
              try {
                target.insertComment(textMsg);
                commented++;
              } catch (_e) {}
            }
          } else if (supportsComment && typeof firstPara.insertComment === "function") {
            try {
              firstPara.insertComment(textMsg);
              commented++;
            } catch (_e) {}
          }
        }
        await context.sync();
      });
      setStatus(`✅ ${labelPrefix}: Đã đánh dấu ${highlighted} vị trí & gắn ${commented} Comment [PCĐT].`);
    } catch (err) {
      setStatus(`Lỗi khi gắn đánh dấu/Comment: ${err.message}`);
    }
    return { highlighted, commented };
  }

  async function clearAllIssueHighlightsInWord() {
    try {
      await Word.run(async (context) => {
        const paras = context.document.body.paragraphs;
        paras.load("items");
        await context.sync();
        paras.items.forEach((p) => {
          try {
            p.font.highlightColor = null;
          } catch (_e) {}
        });
        await context.sync();
        activeHighlightQuotes = [];
        setStatus("✅ Đã xóa toàn bộ màu đánh dấu lỗi trên tài liệu Word.");
      });
    } catch (err) {
      setStatus("Lỗi khi xóa đánh dấu màu: " + err.message);
    }
  }

  function isLocalOfflineServer() {
    const h = ((window.location && window.location.hostname) || "").toLowerCase();
    return h === "localhost" || h === "127.0.0.1" || h === "[::1]";
  }

  function base64ToUint8Array(b64) {
    const bin = atob(String(b64 || ""));
    const len = bin.length;
    const out = new Uint8Array(len);
    for (let i = 0; i < len; i++) out[i] = bin.charCodeAt(i);
    return out;
  }

  async function unzipEntries(bytes, filterFn) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let eocdOffset = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdOffset = i;
        break;
      }
    }
    if (eocdOffset < 0) throw new Error("Tệp ZIP/Office không hợp lệ.");
    const cdSize = view.getUint32(eocdOffset + 12, true);
    const cdOffset = view.getUint32(eocdOffset + 16, true);
    const dec = new TextDecoder("utf-8");
    const out = {};
    let pos = cdOffset;
    const cdEnd = cdOffset + cdSize;
    while (pos + 46 <= cdEnd && pos + 46 <= bytes.length) {
      if (view.getUint32(pos, true) !== 0x02014b50) break;
      const method = view.getUint16(pos + 10, true);
      const compSize = view.getUint32(pos + 20, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const localOffset = view.getUint32(pos + 42, true);
      const name = dec.decode(bytes.subarray(pos + 46, pos + 46 + nameLen));
      pos += 46 + nameLen + extraLen + commentLen;
      if (filterFn && !filterFn(name)) continue;
      if (localOffset + 30 > bytes.length || view.getUint32(localOffset, true) !== 0x04034b50) continue;
      const lNameLen = view.getUint16(localOffset + 26, true);
      const lExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const compSlice = bytes.subarray(dataStart, dataStart + compSize);
      if (method === 0) {
        out[name] = compSlice;
      } else if (method === 8 && typeof DecompressionStream === "function") {
        const ab = await new Response(new Blob([compSlice]).stream().pipeThrough(new DecompressionStream("deflate-raw"))).arrayBuffer();
        out[name] = new Uint8Array(ab);
      }
    }
    return out;
  }

  function extractTextFromWordXml(xmlStr) {
    const doc = new DOMParser().parseFromString(xmlStr, "application/xml");
    const lines = [];
    const paras = doc.getElementsByTagNameNS("*", "p");
    for (let i = 0; i < paras.length; i++) {
      const p = paras[i];
      const texts = p.getElementsByTagNameNS("*", "t");
      let line = "";
      for (let j = 0; j < texts.length; j++) {
        line += texts[j].textContent || "";
      }
      if (line.trim()) lines.push(line.replace(/\s+/g, " ").trim());
    }
    return lines.join("\n");
  }

  function extractTextFromXlsxEntries(entries, dec) {
    const shared = [];
    if (entries["xl/sharedStrings.xml"]) {
      const ssDoc = new DOMParser().parseFromString(dec.decode(entries["xl/sharedStrings.xml"]), "application/xml");
      const sis = ssDoc.getElementsByTagNameNS("*", "si");
      for (let i = 0; i < sis.length; i++) {
        const ts = sis[i].getElementsByTagNameNS("*", "t");
        let s = "";
        for (let j = 0; j < ts.length; j++) s += ts[j].textContent || "";
        shared.push(s);
      }
    }
    const sheetNames = Object.keys(entries)
      .filter((k) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))
      .sort();
    const parts = [];
    for (const sName of sheetNames) {
      const sDoc = new DOMParser().parseFromString(dec.decode(entries[sName]), "application/xml");
      const rows = sDoc.getElementsByTagNameNS("*", "row");
      const rowLines = [];
      for (let r = 0; r < rows.length; r++) {
        const cells = rows[r].getElementsByTagNameNS("*", "c");
        const vals = [];
        for (let c = 0; c < cells.length; c++) {
          const cell = cells[c];
          const t = cell.getAttribute("t");
          let val = "";
          if (t === "s") {
            const vEl = cell.getElementsByTagNameNS("*", "v")[0];
            val = vEl ? (shared[Number(vEl.textContent)] || "") : "";
          } else if (t === "inlineStr") {
            const ts = cell.getElementsByTagNameNS("*", "t");
            for (let k = 0; k < ts.length; k++) val += ts[k].textContent || "";
          } else {
            const vEl = cell.getElementsByTagNameNS("*", "v")[0];
            val = vEl ? (vEl.textContent || "") : "";
          }
          if (val.trim()) vals.push(val.trim());
        }
        if (vals.length) rowLines.push(vals.join("\t"));
      }
      if (rowLines.length) parts.push(rowLines.join("\n"));
    }
    return parts.join("\n\n");
  }

  async function extractDocClientSide({ name, base64 }) {
    const lower = String(name || "").toLowerCase();
    const bytes = base64ToUint8Array(base64);
    const dec = new TextDecoder("utf-8");
    if (/\.(txt|md|csv|json|xml|html?|log)$/i.test(lower)) {
      return { text: dec.decode(bytes).replace(/^\uFEFF/, "").trim() };
    }
    if (/\.docx$/i.test(lower)) {
      const entries = await unzipEntries(bytes, (n) => /^word\/(document|header\d+|footer\d+)\.xml$/i.test(n));
      const order = ["word/document.xml", ...Object.keys(entries).filter((k) => k !== "word/document.xml").sort()];
      const chunks = order.filter((k) => entries[k]).map((k) => extractTextFromWordXml(dec.decode(entries[k])));
      return { text: chunks.filter(Boolean).join("\n\n").trim() };
    }
    if (/\.xlsx$/i.test(lower)) {
      const entries = await unzipEntries(bytes, (n) => n === "xl/sharedStrings.xml" || /^xl\/worksheets\/sheet\d+\.xml$/i.test(n));
      return { text: extractTextFromXlsxEntries(entries, dec).trim() };
    }
    if (/\.doc$/i.test(lower)) {
      throw new Error("Định dạng .doc cũ cần offline-server hoặc đổi sang .docx.");
    }
    if (/\.(pdf|png|jpe?g|webp|bmp|tiff?)$/i.test(lower)) {
      return {
        text: "",
        needsOcr: true,
        warning: "Bản Online: tệp PDF/ảnh chưa trích xuất tự động — hãy dùng Gemini AI Vision hoặc dán nội dung."
      };
    }
    throw new Error(`Chưa hỗ trợ trích xuất trực tiếp tệp "${name}" trên bản Online.`);
  }

  PCDT.isLocalOfflineServer = isLocalOfflineServer;
  PCDT.extractDocClientSide = extractDocClientSide;
  PCDT.setStatus = setStatus;
  PCDT.setStepState = setStepState;
  PCDT.resetStepsUI = resetStepsUI;
  PCDT.escapeHtml = escapeHtml;
  PCDT.ptToMm = ptToMm;
  PCDT.mmToPt = mmToPt;
  PCDT.cmToPt = cmToPt;
  PCDT.normalizeText = normalizeText;
  PCDT.extractCleanDocumentText = extractCleanDocumentText;
  PCDT.findTargetInWord = findTargetInWord;
  PCDT.navigateToIssue = navigateToIssue;
  PCDT.insertWordComment = insertWordComment;
  PCDT.applyAutoFix = applyAutoFix;
  PCDT.toggleHighlightIssuesInWord = toggleHighlightIssuesInWord;
  PCDT.highlightAndCommentIssuesInWord = highlightAndCommentIssuesInWord;
  PCDT.clearAllIssueHighlightsInWord = clearAllIssueHighlightsInWord;
})(window.PCDT);
