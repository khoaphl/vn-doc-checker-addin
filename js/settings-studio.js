(function () {
  const PCDT = (window.PCDT = window.PCDT || {});

  let standardsMap = {};
  let activeStdId = "pcdt";
  let unitsDraft = [];
  let activeUnitIdx = 0;
  let docTypesDraft = [];
  let activeDocTypeIdx = 0;
  let signersDraft = [];
  let editingSignerIdx = -1;
  let urgencyDraft = [];

  function setStatus(msg) {
    const el = document.getElementById("studioStatus");
    if (el) el.textContent = msg;
  }

  function esc(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function updateSidebarCounts() {
    document.getElementById("cntStandards").textContent = `${Object.keys(standardsMap).length} quy chuẩn`;
    document.getElementById("cntUnits").textContent = `${unitsDraft.length} mẫu`;
    document.getElementById("cntDocTypes").textContent = `${docTypesDraft.length} mẫu`;
    document.getElementById("cntSigners").textContent = `${signersDraft.length} mẫu`;
    document.getElementById("cntUrgency").textContent = `${urgencyDraft.length} mẫu`;
  }

  // =========================================================================
  // MỤC 1: CẤU HÌNH QUY CHUẨN CHI TIẾT
  // =========================================================================
  function renderStandardsList() {
    const container = document.getElementById("standardsList");
    container.innerHTML = "";
    const ids = Object.keys(standardsMap);
    if (!standardsMap[activeStdId] && ids.length > 0) activeStdId = ids[0];

    ids.forEach((id) => {
      const s = standardsMap[id];
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "list-card" + (id === activeStdId ? " active" : "");
      btn.innerHTML = `<div class="list-card-title">${esc(s.name)}</div><div class="list-card-sub">${esc(s.regulation)}</div>`;
      btn.onclick = () => {
        commitCurrentStandardFromForm();
        activeStdId = id;
        renderStandardsList();
        loadStandardToForm(id);
      };
      container.appendChild(btn);
    });
    updateSidebarCounts();
  }

  function updateStandardSummary(s) {
    const el = document.getElementById("stdSummaryLine");
    if (!el || !s) return;
    const sepTxt = s.separatorType === "***" ? "+ '***'" : s.separatorType === "*" ? "+ '*'" : "+ gạch liền";
    el.textContent = `${s.paperSize || "A4"} (lề ${s.marginTop}-${s.marginBottom}-${s.marginLeft}-${s.marginRight}mm); ${s.fontName || "Times New Roman"} ${s.bodySize}pt; Tiêu đề ${s.mottoTopSize}pt; CQ ban hành ${s.agencySize}pt ${sepTxt}; Địa danh ${s.dateSize}pt; Tên loại ${s.docTypeTitleSize}pt; Nơi nhận ${s.recipientsTitleSize}pt, mục ${s.recipientsItemSize}pt.`;
  }

  function loadStandardToForm(id) {
    const s = standardsMap[id];
    if (!s) return;
    const setV = (elId, v) => {
      const el = document.getElementById(elId);
      if (el) el.value = v === undefined || v === null ? "" : String(v);
    };
    const setC = (elId, v) => {
      const el = document.getElementById(elId);
      if (el) el.checked = Boolean(v);
    };

    setV("stdName", s.name);
    setV("stdBaseType", s.baseType || "pcdt");
    setV("stdRegulation", s.regulation);
    setV("stdMottoTop", s.mottoTop);
    setV("stdMottoTopSize", s.mottoTopSize);
    setC("stdMottoTopBold", s.mottoTopBold);
    setC("stdMottoTopItalic", s.mottoTopItalic);
    setC("stdMottoTopUnderline", s.mottoTopUnderline);
    setC("stdShowMottoSub", s.showMottoSub);
    setV("stdMottoSub", s.mottoSub);
    setV("stdMottoSubSize", s.mottoSubSize);
    setC("stdMottoSubBold", s.mottoSubBold);
    setC("stdMottoSubItalic", s.mottoSubItalic);
    setV("stdMottoRuleStyle", s.mottoRuleStyle || "line");

    setV("stdParentSize", s.parentSize);
    setC("stdParentBold", s.parentBold);
    setC("stdParentItalic", s.parentItalic);
    setC("stdParentUpper", s.parentUpper);
    setV("stdAgencySize", s.agencySize);
    setC("stdAgencyBold", s.agencyBold);
    setC("stdAgencyItalic", s.agencyItalic);
    setC("stdAgencyUpper", s.agencyUpper);
    setV("stdSeparatorType", s.separatorType || "line");
    setV("stdSoSize", s.soSize);
    setV("stdDateSize", s.dateSize);
    setC("stdSoHasColon", s.soHasColon);
    setC("stdDateItalic", s.dateItalic);
    setV("stdHeaderLeftRatio", s.headerLeftRatio || 41.5);

    setV("stdMarginTop", s.marginTop);
    setV("stdMarginBottom", s.marginBottom);
    setV("stdMarginLeft", s.marginLeft);
    setV("stdMarginRight", s.marginRight);
    setV("stdBodySize", s.bodySize);
    setV("stdDocTypeTitleSize", s.docTypeTitleSize);
    setV("stdIndentCm", s.indentCm);
    setV("stdLineSpacing", s.lineSpacing);

    setV("stdRecTitleSize", s.recipientsTitleSize);
    setV("stdRecItemSize", s.recipientsItemSize);
    setV("stdSignerTitleSize", s.signerTitleSize);
    setV("stdSignBlanks", s.signatureBlankLines);
    setC("stdRecTitleBold", s.recipientsTitleBold);
    setC("stdRecTitleItalic", s.recipientsTitleItalic);

    document.getElementById("stdMottoSubRow").style.opacity = s.showMottoSub ? "1" : "0.5";
    const delBtn = document.getElementById("btnDelStandard");
    if (delBtn) delBtn.disabled = Boolean(PCDT.DEFAULT_STANDARDS && PCDT.DEFAULT_STANDARDS[id]);
    updateStandardSummary(s);
  }

  function commitCurrentStandardFromForm() {
    const s = standardsMap[activeStdId];
    if (!s) return;
    const getV = (elId) => (document.getElementById(elId)?.value || "").trim();
    const getN = (elId, fb) => {
      const n = Number(document.getElementById(elId)?.value);
      return Number.isFinite(n) && n > 0 ? n : fb;
    };
    const getC = (elId) => Boolean(document.getElementById(elId)?.checked);

    s.name = getV("stdName") || s.name;
    s.baseType = getV("stdBaseType") || "pcdt";
    s.regulation = getV("stdRegulation");
    s.mottoTop = getV("stdMottoTop");
    s.mottoTopSize = getN("stdMottoTopSize", 12);
    s.mottoTopBold = getC("stdMottoTopBold");
    s.mottoTopItalic = getC("stdMottoTopItalic");
    s.mottoTopUnderline = getC("stdMottoTopUnderline");
    s.showMottoSub = getC("stdShowMottoSub");
    s.mottoSub = getV("stdMottoSub");
    s.mottoSubSize = getN("stdMottoSubSize", 13);
    s.mottoSubBold = getC("stdMottoSubBold");
    s.mottoSubItalic = getC("stdMottoSubItalic");
    s.mottoRuleStyle = getV("stdMottoRuleStyle") || "line";

    s.parentSize = getN("stdParentSize", 12);
    s.parentBold = getC("stdParentBold");
    s.parentItalic = getC("stdParentItalic");
    s.parentUpper = getC("stdParentUpper");
    s.agencySize = getN("stdAgencySize", 12);
    s.agencyBold = getC("stdAgencyBold");
    s.agencyItalic = getC("stdAgencyItalic");
    s.agencyUpper = getC("stdAgencyUpper");
    s.separatorType = getV("stdSeparatorType") || "line";
    s.soSize = getN("stdSoSize", 13);
    s.dateSize = getN("stdDateSize", 13);
    s.soHasColon = getC("stdSoHasColon");
    s.dateItalic = getC("stdDateItalic");
    s.headerLeftRatio = getN("stdHeaderLeftRatio", 41.5);

    s.marginTop = getN("stdMarginTop", 20);
    s.marginBottom = getN("stdMarginBottom", 20);
    s.marginLeft = getN("stdMarginLeft", 30);
    s.marginRight = getN("stdMarginRight", 15);
    s.bodySize = getN("stdBodySize", 13);
    s.docTypeTitleSize = getN("stdDocTypeTitleSize", 14);
    s.indentCm = getN("stdIndentCm", 1.27);
    s.lineSpacing = getN("stdLineSpacing", 1.15);

    s.recipientsTitleSize = getN("stdRecTitleSize", 12);
    s.recipientsItemSize = getN("stdRecItemSize", 11);
    s.signerTitleSize = getN("stdSignerTitleSize", 13);
    s.signerNameSize = s.signerTitleSize;
    s.signatureBlankLines = getN("stdSignBlanks", 4);
    s.recipientsTitleBold = getC("stdRecTitleBold");
    s.recipientsTitleItalic = getC("stdRecTitleItalic");

    document.getElementById("stdMottoSubRow").style.opacity = s.showMottoSub ? "1" : "0.5";
    updateStandardSummary(s);
  }

  // =========================================================================
  // MỤC 2: QUỐC HIỆU & CƠ QUAN (UNITS CSV)
  // =========================================================================
  function renderUnitsList() {
    const container = document.getElementById("unitsList");
    const filterProfile = document.getElementById("unitFilterProfile").value;
    const query = (document.getElementById("unitSearchInput").value || "").trim().toLowerCase();
    container.innerHTML = "";

    unitsDraft.forEach((u, idx) => {
      if (filterProfile !== "all" && u.khoi !== filterProfile) return;
      if (query) {
        const hay = `${u.don_vi_ban_hanh} ${u.co_quan_cap_tren} ${u.ma_don_vi} ${u.ky_hieu_cong_van} ${u.ghi_chu}`.toLowerCase();
        if (!hay.includes(query)) return;
      }
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "list-card" + (idx === activeUnitIdx ? " active" : "");
      btn.innerHTML = `<div class="list-card-title">${esc(u.don_vi_ban_hanh || "(Chưa đặt tên)")}</div><div class="list-card-sub">[${esc(u.khoi)}] /${esc(u.ky_hieu_cong_van || u.ky_hieu_co_ten_loai)} · ${esc(u.dia_danh)}</div>`;
      btn.onclick = () => {
        commitCurrentUnitFromForm();
        activeUnitIdx = idx;
        renderUnitsList();
        loadUnitToForm(idx);
      };
      container.appendChild(btn);
    });
    updateSidebarCounts();
  }

  function loadUnitToForm(idx) {
    const u = unitsDraft[idx];
    if (!u) return;
    document.getElementById("uKhoi").value = u.khoi || "pcdt";
    document.getElementById("uCap").value = u.cap || "company";
    document.getElementById("uMa").value = u.ma_don_vi || "";
    document.getElementById("uParent").value = u.co_quan_cap_tren || "";
    document.getElementById("uAgency").value = u.don_vi_ban_hanh || "";
    document.getElementById("uDiaDanh").value = u.dia_danh || "Đồng Tháp";
    document.getElementById("uSep").value = u.dau_phan_cach || "line";
    document.getElementById("uCodeCv").value = u.ky_hieu_cong_van || "";
    document.getElementById("uCodeLoai").value = u.ky_hieu_co_ten_loai || "";
    document.getElementById("uAuthority").value = u.tham_quyen_ban_hanh || "";
    document.getElementById("uSignerDefault").value = u.chuc_vu_ky_mac_dinh || "";
    document.getElementById("uValidSigners").value = Array.isArray(u.quyen_han_ky_hop_le)
      ? u.quyen_han_ky_hop_le.join("|")
      : u.quyen_han_ky_hop_le || "";
    document.getElementById("uRecipients").value = u.noi_nhan_mac_dinh || "";
    document.getElementById("uNote").value = u.ghi_chu || "";
  }

  function commitCurrentUnitFromForm() {
    const u = unitsDraft[activeUnitIdx];
    if (!u) return;
    u.khoi = document.getElementById("uKhoi").value;
    u.cap = document.getElementById("uCap").value;
    u.ma_don_vi = document.getElementById("uMa").value.trim();
    u.co_quan_cap_tren = document.getElementById("uParent").value.trim();
    u.don_vi_ban_hanh = document.getElementById("uAgency").value.trim();
    u.dia_danh = document.getElementById("uDiaDanh").value.trim() || "Đồng Tháp";
    u.dau_phan_cach = document.getElementById("uSep").value || "line";
    u.ky_hieu_cong_van = document.getElementById("uCodeCv").value.trim();
    u.ky_hieu_co_ten_loai = document.getElementById("uCodeLoai").value.trim();
    u.tham_quyen_ban_hanh = document.getElementById("uAuthority").value.trim();
    u.chuc_vu_ky_mac_dinh = document.getElementById("uSignerDefault").value.trim();
    u.quyen_han_ky_hop_le = document
      .getElementById("uValidSigners")
      .value.split("|")
      .map((s) => s.trim())
      .filter(Boolean);
    u.noi_nhan_mac_dinh = document.getElementById("uRecipients").value.trim();
    u.ghi_chu = document.getElementById("uNote").value.trim();
  }

  // =========================================================================
  // MỤC 3: TÊN LOẠI & TRÍCH YẾU (DOCTYPES CSV)
  // =========================================================================
  function renderDocTypesList() {
    const container = document.getElementById("docTypesList");
    container.innerHTML = "";
    docTypesDraft.forEach((d, idx) => {
      const abbr = Array.isArray(d.ma_viet_tat) ? d.ma_viet_tat.join("/") : d.ma_viet_tat || "";
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "list-card" + (idx === activeDocTypeIdx ? " active" : "");
      btn.innerHTML = `<div class="list-card-title">${esc(d.ten_loai)}</div><div class="list-card-sub">Mã: ${esc(abbr || "(không)")}</div>`;
      btn.onclick = () => {
        commitCurrentDocTypeFromForm();
        activeDocTypeIdx = idx;
        renderDocTypesList();
        loadDocTypeToForm(idx);
      };
      container.appendChild(btn);
    });
    updateSidebarCounts();
  }

  function loadDocTypeToForm(idx) {
    const d = docTypesDraft[idx];
    if (!d) return;
    document.getElementById("dtName").value = d.ten_loai || "";
    document.getElementById("dtAbbr").value = Array.isArray(d.ma_viet_tat) ? d.ma_viet_tat.join("|") : d.ma_viet_tat || "";
    document.getElementById("dtHasTitle").checked = Boolean(d.co_ten_loai_tren_vb);
    document.getElementById("dtKeywords").value = Array.isArray(d.tu_khoa_nhan_dien)
      ? d.tu_khoa_nhan_dien.join("|")
      : d.tu_khoa_nhan_dien || "";
    document.getElementById("dtProfiles").value = Array.isArray(d.khoi_ap_dung)
      ? d.khoi_ap_dung.join("|")
      : d.khoi_ap_dung || "pcdt|dang|doan|congdoan";
    document.getElementById("dtNote").value = d.ghi_chu || "";
  }

  function commitCurrentDocTypeFromForm() {
    const d = docTypesDraft[activeDocTypeIdx];
    if (!d) return;
    d.ten_loai = document.getElementById("dtName").value.trim();
    d.ma_viet_tat = document
      .getElementById("dtAbbr")
      .value.split("|")
      .map((s) => s.trim())
      .filter(Boolean);
    d.co_ten_loai_tren_vb = Boolean(document.getElementById("dtHasTitle").checked);
    d.tu_khoa_nhan_dien = document
      .getElementById("dtKeywords")
      .value.split("|")
      .map((s) => s.trim())
      .filter(Boolean);
    d.khoi_ap_dung = document
      .getElementById("dtProfiles")
      .value.split("|")
      .map((s) => s.trim().toLowerCase())
      .filter(Boolean);
    d.ghi_chu = document.getElementById("dtNote").value.trim();
  }

  // =========================================================================
  // MỤC 4: DANH BẠ NGƯỜI KÝ & MỤC 5: KÝ HIỆU MẬT/KHẨN
  // =========================================================================
  function resetSignerEditMode() {
    editingSignerIdx = -1;
    const titleEl = document.getElementById("stNewSigTitle");
    const nameEl = document.getElementById("stNewSigName");
    const addBtn = document.getElementById("btnStAddSigner");
    const cancelBtn = document.getElementById("btnStCancelEditSigner");
    if (titleEl) titleEl.value = "";
    if (nameEl) nameEl.value = "";
    if (addBtn) addBtn.textContent = "+ Thêm vào danh bạ";
    if (cancelBtn) cancelBtn.style.display = "none";
  }

  function renderSignersSection() {
    const div = document.getElementById("stSignersList");
    div.innerHTML = "";
    signersDraft.forEach((s, idx) => {
      const row = document.createElement("div");
      row.className = "row-card";
      if (idx === editingSignerIdx) {
        row.style.borderColor = "#1d5bd6";
        row.style.background = "#eff6ff";
      }
      row.innerHTML = `<div><strong>${esc(s.label)}</strong><div style="font-size:11px;color:#64748b;">Chức vụ: ${esc((s.title || "").replace(/\n/g, " / "))}${s.name ? " · Họ tên: " + esc(s.name) : ""}</div></div>`;

      const actions = document.createElement("div");
      actions.style.display = "flex";
      actions.style.gap = "6px";
      actions.style.flexShrink = "0";

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn";
      editBtn.style.padding = "5px 10px";
      editBtn.textContent = "✏️ Sửa";
      editBtn.onclick = () => {
        editingSignerIdx = idx;
        document.getElementById("stNewSigTitle").value = (s.title || "").replace(/\r?\n/g, "|");
        document.getElementById("stNewSigName").value = s.name || "";
        document.getElementById("btnStAddSigner").textContent = "💾 Cập nhật";
        document.getElementById("btnStCancelEditSigner").style.display = "inline-flex";
        document.getElementById("stNewSigTitle").focus();
        renderSignersSection();
      };

      const del = document.createElement("button");
      del.type = "button";
      del.className = "btn btn-danger-icon";
      del.textContent = "🗑️ Xóa";
      del.onclick = () => {
        signersDraft.splice(idx, 1);
        if (editingSignerIdx === idx) {
          resetSignerEditMode();
        } else if (editingSignerIdx > idx) {
          editingSignerIdx--;
        }
        renderSignersSection();
        updateSidebarCounts();
      };

      actions.appendChild(editBtn);
      actions.appendChild(del);
      row.appendChild(actions);
      div.appendChild(row);
    });
    updateSidebarCounts();
  }

  function renderUrgencySection() {
    const div = document.getElementById("stUrgencyList");
    div.innerHTML = "";
    urgencyDraft.forEach((m, idx) => {
      const row = document.createElement("div");
      row.className = "row-card";
      row.innerHTML = `<div style="display:flex;align-items:center;gap:12px;"><span class="stamp-preview" style="border-color:${esc(m.color)};color:${esc(m.color)};">${esc(m.label)}</span><span style="font-size:12px;color:#475569;">${esc(m.note || "")}</span></div>`;
      const del = document.createElement("button");
      del.type = "button";
      del.className = "btn btn-danger-icon";
      del.textContent = "🗑️ Xóa";
      del.onclick = () => {
        urgencyDraft.splice(idx, 1);
        renderUrgencySection();
        updateSidebarCounts();
      };
      row.appendChild(del);
      div.appendChild(row);
    });
    updateSidebarCounts();
  }

  function sendToParent(obj) {
    const str = JSON.stringify(obj);
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
      Office.context.ui.messageParent(str);
    } else {
      window.close();
    }
  }

  async function saveEverything() {
    const saveBtn = document.getElementById("btnStudioSave");
    if (saveBtn) saveBtn.disabled = true;
    try {
      commitCurrentStandardFromForm();
      commitCurrentUnitFromForm();
      commitCurrentDocTypeFromForm();

      setStatus("⏳ Đang lưu quy chuẩn & đồng bộ file config/*.csv...");
      // 1. Lưu toàn bộ quy chuẩn
      Object.keys(standardsMap).forEach((id) => {
        PCDT.saveStandardConfig(id, standardsMap[id]);
      });
      // Xóa các quy chuẩn tùy chỉnh đã bị remove
      Object.keys(PCDT.getAllStandards()).forEach((id) => {
        if (!standardsMap[id]) PCDT.deleteCustomStandard(id);
      });

      // 2. Lưu danh bạ người ký (đồng bộ config/danh-ba-nguoi-ky.csv) & dấu mật/khẩn
      if (typeof PCDT.persistSignersDirectory === "function") {
        await PCDT.persistSignersDirectory(signersDraft);
      } else if (typeof PCDT.saveSignersDirectory === "function") {
        PCDT.saveSignersDirectory(signersDraft);
      }
      if (typeof PCDT.saveUrgencyMarks === "function") {
        PCDT.saveUrgencyMarks(urgencyDraft);
      }

      // 3. Đồng bộ ngược xuống config/danh-muc-don-vi.csv & config/danh-muc-loai-van-ban.csv
      const r1 = await PCDT.persistCatalogCsv("units", unitsDraft);
      const r2 = await PCDT.persistCatalogCsv("doctypes", docTypesDraft);

      const diskNote = r1.savedToDisk && r2.savedToDisk
        ? "✅ Đã lưu cài đặt & ghi đồng bộ thẳng xuống config/*.csv!"
        : "✅ Đã lưu cài đặt vào trình duyệt (không kết nối được offline-server để ghi đĩa).";
      setStatus(diskNote);

      sendToParent({ type: "STUDIO_SAVED", savedToDisk: r1.savedToDisk && r2.savedToDisk });
    } catch (err) {
      console.error("[PCĐT Studio Save]", err);
      setStatus("❌ Lỗi khi lưu cài đặt: " + (err && err.message ? err.message : String(err)));
    } finally {
      if (saveBtn) saveBtn.disabled = false;
    }
  }

  async function initStudio() {
    await PCDT.loadOrgCatalog(true);

    standardsMap = PCDT.getAllStandards();
    activeStdId = PCDT.getActiveProfileId ? PCDT.getActiveProfileId() : "pcdt";
    unitsDraft = (PCDT.CATALOG_UNITS || []).map((u) => ({ ...u, quyen_han_ky_hop_le: [...(u.quyen_han_ky_hop_le || [])] }));
    docTypesDraft = (PCDT.CATALOG_DOC_TYPES || []).map((d) => ({
      ...d,
      ma_viet_tat: [...(d.ma_viet_tat || [])],
      khoi_ap_dung: [...(d.khoi_ap_dung || [])],
      tu_khoa_nhan_dien: [...(d.tu_khoa_nhan_dien || [])]
    }));
    signersDraft = PCDT.getSignersDirectory().map((s) => ({ ...s }));
    urgencyDraft = PCDT.getUrgencyMarks().map((m) => ({ ...m }));

    // Sidebar navigation
    document.querySelectorAll(".sidebar .nav-item").forEach((btn) => {
      btn.onclick = () => {
        commitCurrentStandardFromForm();
        commitCurrentUnitFromForm();
        commitCurrentDocTypeFromForm();
        document.querySelectorAll(".sidebar .nav-item").forEach((b) => b.classList.toggle("active", b === btn));
        const secId = btn.getAttribute("data-sec");
        document.querySelectorAll(".section-view").forEach((s) => s.classList.toggle("active", s.id === secId));
      };
    });

    // Live form updates for Standards
    document.querySelectorAll("#secStandards input, #secStandards select").forEach((el) => {
      el.oninput = commitCurrentStandardFromForm;
      el.onchange = commitCurrentStandardFromForm;
    });

    document.getElementById("btnAddStandard").onclick = () => {
      commitCurrentStandardFromForm();
      const newId = "custom_" + Date.now().toString(36);
      standardsMap[newId] = {
        ...PCDT.DEFAULT_STANDARDS.pcdt,
        id: newId,
        name: "Quy chuẩn tùy chỉnh mới",
        shortName: "Tùy chỉnh",
        regulation: "Quy định nội bộ tùy chỉnh"
      };
      activeStdId = newId;
      renderStandardsList();
      loadStandardToForm(newId);
    };

    document.getElementById("btnCloneStandard").onclick = () => {
      commitCurrentStandardFromForm();
      const src = standardsMap[activeStdId];
      if (!src) return;
      const newId = "custom_" + Date.now().toString(36);
      standardsMap[newId] = { ...src, id: newId, name: `${src.name} (Bản sao)` };
      activeStdId = newId;
      renderStandardsList();
      loadStandardToForm(newId);
    };

    document.getElementById("btnDelStandard").onclick = () => {
      if (PCDT.DEFAULT_STANDARDS[activeStdId]) return;
      delete standardsMap[activeStdId];
      activeStdId = "pcdt";
      renderStandardsList();
      loadStandardToForm(activeStdId);
    };

    document.getElementById("btnResetOneStd").onclick = () => {
      if (PCDT.DEFAULT_STANDARDS[activeStdId]) {
        standardsMap[activeStdId] = { ...PCDT.DEFAULT_STANDARDS[activeStdId] };
        loadStandardToForm(activeStdId);
        renderStandardsList();
        setStatus("↺ Đã khôi phục thông số hợp chuẩn cho quy chuẩn đang chọn.");
      }
    };

    // Units events
    document.getElementById("unitFilterProfile").onchange = renderUnitsList;
    document.getElementById("unitSearchInput").oninput = renderUnitsList;
    document.getElementById("btnAddUnit").onclick = () => {
      commitCurrentUnitFromForm();
      const filterP = document.getElementById("unitFilterProfile").value;
      const khoi = filterP === "all" ? "pcdt" : filterP;
      unitsDraft.unshift({
        khoi,
        cap: khoi === "pcdt" ? "unit" : "branch",
        ma_don_vi: "dv_" + Date.now().toString(36),
        co_quan_cap_tren: khoi === "pcdt" ? "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP" : "",
        don_vi_ban_hanh: "ĐƠN VỊ MỚI",
        dia_danh: "Đồng Tháp",
        dau_phan_cach: khoi === "doan" ? "***" : khoi === "dang" ? "*" : "line",
        ky_hieu_cong_van: "",
        ky_hieu_co_ten_loai: "",
        tham_quyen_ban_hanh: "",
        chuc_vu_ky_mac_dinh: "",
        quyen_han_ky_hop_le: [],
        noi_nhan_mac_dinh: "- Như trên;\n- Lưu: VT.",
        ghi_chu: ""
      });
      activeUnitIdx = 0;
      renderUnitsList();
      loadUnitToForm(0);
    };
    document.getElementById("btnCloneUnit").onclick = () => {
      commitCurrentUnitFromForm();
      const src = unitsDraft[activeUnitIdx];
      if (!src) return;
      const copy = {
        ...src,
        ma_don_vi: `${src.ma_don_vi || "dv"}_${Date.now().toString(36).slice(-3)}`,
        don_vi_ban_hanh: `${src.don_vi_ban_hanh} (Mới)`,
        quyen_han_ky_hop_le: [...(src.quyen_han_ky_hop_le || [])]
      };
      unitsDraft.splice(activeUnitIdx + 1, 0, copy);
      activeUnitIdx = activeUnitIdx + 1;
      renderUnitsList();
      loadUnitToForm(activeUnitIdx);
    };
    document.getElementById("btnDelUnit").onclick = () => {
      if (unitsDraft.length <= 1) return;
      unitsDraft.splice(activeUnitIdx, 1);
      activeUnitIdx = Math.max(0, activeUnitIdx - 1);
      renderUnitsList();
      loadUnitToForm(activeUnitIdx);
    };

    // DocTypes events
    document.getElementById("btnAddDocType").onclick = () => {
      commitCurrentDocTypeFromForm();
      docTypesDraft.push({
        ten_loai: "Loại văn bản mới",
        ma_viet_tat: ["VB"],
        khoi_ap_dung: ["pcdt", "dang", "doan", "congdoan"],
        co_ten_loai_tren_vb: true,
        tu_khoa_nhan_dien: ["LOẠI VĂN BẢN MỚI"],
        ghi_chu: ""
      });
      activeDocTypeIdx = docTypesDraft.length - 1;
      renderDocTypesList();
      loadDocTypeToForm(activeDocTypeIdx);
    };
    document.getElementById("btnDelDocType").onclick = () => {
      if (docTypesDraft.length <= 1) return;
      docTypesDraft.splice(activeDocTypeIdx, 1);
      activeDocTypeIdx = Math.max(0, activeDocTypeIdx - 1);
      renderDocTypesList();
      loadDocTypeToForm(activeDocTypeIdx);
    };

    // Signers events (Thêm mới hoặc Cập nhật mục đang sửa)
    document.getElementById("btnStAddSigner").onclick = () => {
      const t = document.getElementById("stNewSigTitle").value.trim().replace(/\s*\|\s*/g, "\n");
      const n = document.getElementById("stNewSigName").value.trim();
      if (!t) return alert("Vui lòng nhập chức vụ ký.");
      const single = t.replace(/\n/g, " / ");
      const label = n ? `${single} — ${n}` : single;

      if (editingSignerIdx >= 0 && signersDraft[editingSignerIdx]) {
        signersDraft[editingSignerIdx] = {
          ...signersDraft[editingSignerIdx],
          label,
          title: t,
          name: n
        };
        resetSignerEditMode();
        renderSignersSection();
        setStatus("✅ Đã cập nhật mục người ký. Bấm 'Lưu cài đặt' để lưu vĩnh viễn.");
      } else {
        signersDraft.push({
          id: "sig_" + Date.now().toString(36),
          label,
          title: t,
          name: n
        });
        resetSignerEditMode();
        renderSignersSection();
      }
    };
    document.getElementById("btnStCancelEditSigner").onclick = () => {
      resetSignerEditMode();
      renderSignersSection();
    };

    // Urgency events
    document.getElementById("btnUrgAdd").onclick = () => {
      const lbl = document.getElementById("urgNewLabel").value.trim().toUpperCase();
      const color = document.getElementById("urgNewColor").value || "#dc2626";
      const note = document.getElementById("urgNewNote").value.trim();
      if (!lbl) return alert("Vui lòng nhập nội dung dấu (VD: HỎA TỐC).");
      urgencyDraft.push({ id: "urg_" + Date.now().toString(36), label: lbl, color, note });
      document.getElementById("urgNewLabel").value = "";
      document.getElementById("urgNewNote").value = "";
      renderUrgencySection();
    };

    // Footer events
    document.getElementById("btnStudioResetAll").onclick = () => {
      if (!confirm("Khôi phục toàn bộ 4 quy chuẩn & dấu khẩn/mật về mặc định ban đầu?")) return;
      Object.keys(PCDT.DEFAULT_STANDARDS).forEach((k) => {
        standardsMap[k] = { ...PCDT.DEFAULT_STANDARDS[k] };
      });
      urgencyDraft = PCDT.DEFAULT_URGENCY_MARKS.map((m) => ({ ...m }));
      renderStandardsList();
      loadStandardToForm(activeStdId);
      renderUrgencySection();
      setStatus("↺ Đã nạp lại thông số mặc định. Bấm 'Lưu cài đặt' để áp dụng.");
    };

    document.getElementById("btnStudioExport").onclick = () => {
      commitCurrentStandardFromForm();
      const bundle = PCDT.exportTemplateConfigBundle();
      bundle.standardsConfig = standardsMap;
      bundle.urgencyMarks = urgencyDraft;
      bundle.signersDirectory = signersDraft;
      const blob = new Blob([JSON.stringify(bundle, null, 2)], { type: "application/json;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "pcdt_cai_dat_he_thong_v24.json";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setStatus("📤 Đã xuất tệp cài đặt hệ thống (.json)!");
    };

    document.getElementById("btnStudioImport").onclick = () => {
      document.getElementById("studioImportInput").click();
    };
    document.getElementById("studioImportInput").onchange = (ev) => {
      const f = ev.target.files?.[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const parsed = JSON.parse(e.target.result || "{}");
          PCDT.importTemplateConfigBundle(parsed);
          standardsMap = PCDT.getAllStandards();
          signersDraft = PCDT.getSignersDirectory();
          urgencyDraft = PCDT.getUrgencyMarks();
          renderStandardsList();
          loadStandardToForm(activeStdId);
          renderSignersSection();
          renderUrgencySection();
          setStatus("✅ Đã nhập thành công tệp cài đặt (.json)!");
        } catch (err) {
          alert("Lỗi nhập tệp JSON: " + err.message);
        } finally {
          ev.target.value = "";
        }
      };
      reader.readAsText(f, "utf-8");
    };

    document.getElementById("btnStudioSave").onclick = saveEverything;
    document.getElementById("btnStudioClose").onclick = () => sendToParent({ type: "CLOSE_DIALOG" });

    // Initial render
    renderStandardsList();
    loadStandardToForm(activeStdId);
    renderUnitsList();
    if (unitsDraft.length > 0) loadUnitToForm(0);
    renderDocTypesList();
    if (docTypesDraft.length > 0) loadDocTypeToForm(0);
    renderSignersSection();
    renderUrgencySection();
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(initStudio);
  } else {
    window.addEventListener("DOMContentLoaded", initStudio);
  }
})();
