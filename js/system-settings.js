(function () {
  const PCDT = (window.PCDT = window.PCDT || {});

  const OPT_MANUAL = "__MANUAL__";

  let hierarchyDraft = [];
  let unitsDraft = [];
  let signersDraft = [];

  let activeOrgTab = "pcdt"; // pcdt | dang | congdoan | doan | team
  let editingLevelIdx = -1;
  let editingChildUnitIdx = -1;
  let editingTeamIdx = -1;
  let activeTeamId = "";
  let editingTeamMemberIdx = -1;
  let editingSysSignerIdx = -1;
  let tmWordLabelTouched = false;
  let isDirty = false;
  let activeModalResolve = null;

  function markDirty() {
    isDirty = true;
  }

  function closeSysModal(val = null) {
    const bd = document.getElementById("sysModalBackdrop");
    if (bd) bd.classList.remove("open");
    const fn = activeModalResolve;
    activeModalResolve = null;
    if (fn) fn(val);
  }

  function openSysModal({ title = "Xác nhận", message = "", buttons = [] }) {
    return new Promise((resolve) => {
      const bd = document.getElementById("sysModalBackdrop");
      const tEl = document.getElementById("sysModalTitle");
      const mEl = document.getElementById("sysModalMsg");
      const aEl = document.getElementById("sysModalActions");
      if (!bd || !tEl || !mEl || !aEl) {
        resolve(null);
        return;
      }
      activeModalResolve = resolve;
      tEl.textContent = title;
      mEl.textContent = message;
      aEl.innerHTML = "";
      buttons.forEach((b) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = b.className || "btn";
        btn.textContent = b.label;
        btn.onclick = () => closeSysModal(b.value);
        aEl.appendChild(btn);
      });
      bd.classList.add("open");
    });
  }

  async function confirmDelete(itemDesc, detail = "") {
    const res = await openSysModal({
      title: "⚠️ Xác nhận xóa",
      message: `Bạn có chắc chắn muốn xóa "${itemDesc}" không?${detail ? "\n" + detail : ""}`,
      buttons: [
        { label: "↩️ Hủy", value: false, className: "btn" },
        { label: "🗑️ Xác nhận xóa", value: true, className: "btn btn-danger" }
      ]
    });
    return res === true;
  }

  async function requestCloseDialog() {
    if (!isDirty) {
      sendToParent({ type: "CLOSE_DIALOG" });
      return;
    }
    const choice = await openSysModal({
      title: "⚠️ Bạn có thay đổi chưa lưu",
      message: "Các thay đổi về phân cấp, phòng ban, tổ trực thuộc, danh bạ hoặc quy định chưa được lưu xuống file cấu hình.\nBạn muốn xử lý thế nào trước khi thoát?",
      buttons: [
        { label: "↩️ Ở lại chỉnh tiếp", value: "stay", className: "btn" },
        { label: "🚪 Thoát không lưu", value: "discard", className: "btn btn-danger" },
        { label: "💾 Lưu & Thoát", value: "save", className: "btn btn-primary" }
      ]
    });
    if (choice === "save") {
      const ok = await saveAllSystemSettings();
      if (ok) sendToParent({ type: "CLOSE_DIALOG" });
    } else if (choice === "discard") {
      isDirty = false;
      sendToParent({ type: "CLOSE_DIALOG" });
    }
  }

  function setStatus(msg, isError = false) {
    const el = document.getElementById("sysStatus");
    if (!el) return;
    el.textContent = msg;
    el.style.color = isError ? "#dc2626" : "#0f766e";
  }

  function esc(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normCmp(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/uỷ/g, "ủy")
      .replace(/Uỷ/g, "Ủy")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function slugifyVietnamese(str) {
    return String(str || "")
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/Đ/g, "D")
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, "_")
      .replace(/^_+|_+$/g, "")
      .slice(0, 26);
  }

  function syncDraftToRuntime() {
    PCDT.CATALOG_HIERARCHY = hierarchyDraft.map((h) => ({ ...h }));
    PCDT.CATALOG_UNITS = unitsDraft.map((u) => ({ ...u }));
    PCDT.CATALOG_SIGNERS = signersDraft.map((s) => ({ ...s }));
  }

  function switchSection(secId) {
    document.querySelectorAll(".sidebar .nav-btn").forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-sec") === secId);
    });
    document.querySelectorAll(".tab-sec").forEach((s) => {
      s.classList.toggle("active", s.id === secId);
    });
    if (secId === "secSigners") {
      syncDraftToRuntime();
      populateSigUnitSelect();
      populateSigRoleDatalist();
      renderSysSignersList();
    } else if (secId === "secOrg" && activeOrgTab === "team") {
      syncDraftToRuntime();
      populateTeamMemberDeptSelect();
      renderTeamsList();
      renderTeamMembersList();
    }
  }

  function sendToParent(obj) {
    const str = JSON.stringify(obj);
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
      Office.context.ui.messageParent(str);
    } else if (obj && obj.type === "CLOSE_DIALOG") {
      window.close();
    }
  }

  // =========================================================================
  // TAB 1: CÀI ĐẶT CHUNG (PHÒNG BAN MẶC ĐỊNH)
  // =========================================================================
  function populateGeneralProfiles(selectedProfileId) {
    const sel = document.getElementById("sysDefProfile");
    const allStds = PCDT.getAllStandards ? PCDT.getAllStandards() : {};
    const icons = { pcdt: "⚡", dang: "🚩", doan: "🔵", congdoan: "🤝" };
    sel.innerHTML = "";
    Object.keys(allStds).forEach((id) => {
      const opt = document.createElement("option");
      opt.value = id;
      opt.textContent = `${icons[id] || "📌"} ${allStds[id].name}`;
      sel.appendChild(opt);
    });
    if (allStds[selectedProfileId]) sel.value = selectedProfileId;
  }

  function populateGeneralLevels(profileId, selectedLevelId) {
    const def = PCDT.getProfileDefinition(profileId);
    const levels = def.levels || [{ id: "company", label: def.name }];
    const sel = document.getElementById("sysDefLevel");
    sel.innerHTML = "";
    levels.forEach((l) => {
      const opt = document.createElement("option");
      opt.value = l.id;
      opt.textContent = l.label;
      sel.appendChild(opt);
    });
    if (levels.some((l) => l.id === selectedLevelId)) {
      sel.value = selectedLevelId;
    } else if (levels.length > 0) {
      sel.value = levels[0].id;
    }
  }

  function populateGeneralUnits(profileId, levelId, selectedUnitId) {
    const sel = document.getElementById("sysDefUnit");
    sel.innerHTML = "";
    const options = PCDT.getUnitOptionsForLevel(profileId, levelId);
    options.forEach((o) => {
      const opt = document.createElement("option");
      opt.value = o.id;
      opt.textContent = String(o.label || "").replace(/^⭐\s*/, "");
      sel.appendChild(opt);
    });
    if (options.some((o) => o.id === selectedUnitId)) {
      sel.value = selectedUnitId;
    } else if (options.length > 0) {
      sel.value = options[0].id;
    }
  }

  function updateDeptPreview() {
    const pid = document.getElementById("sysDefProfile").value || "pcdt";
    const lvl = document.getElementById("sysDefLevel").value || "company";
    const uid = document.getElementById("sysDefUnit").value || "";
    const info = PCDT.resolveIssuingInfo(pid, lvl, uid);

    document.getElementById("sysPreviewAgency").textContent = `${info.parentAgency ? info.parentAgency + " / " : ""}${info.agencyName}`;
    document.getElementById("sysPreviewCode").textContent = `Số: .../${info.codeSuffix || ""}`;

    const internalEl = document.getElementById("sysPreviewInternal");
    if (pid === "pcdt" && (lvl === "company" || lvl === "dept")) {
      const slug = String(uid || "").replace(/^dept_/i, "");
      const altLvl = lvl === "company" ? "dept" : "company";
      const altUid = altLvl === "dept" ? `dept_${slug}` : slug;
      const altInfo = PCDT.resolveIssuingInfo("pcdt", altLvl, altUid);
      internalEl.textContent = `${altInfo.agencyName} (Số: .../${altInfo.codeSuffix})`;
    } else {
      internalEl.textContent = "Áp dụng theo đúng khối/đơn vị đã chọn";
    }

    document.getElementById("sbGeneralSub").textContent = `/${info.codeSuffix || pid.toUpperCase()}`;
  }

  function loadGeneralSection() {
    const prof = PCDT.getUserDeptProfile();
    populateGeneralProfiles(prof.defaultProfileId || "pcdt");
    populateGeneralLevels(prof.defaultProfileId || "pcdt", prof.defaultLevel || "company");
    populateGeneralUnits(prof.defaultProfileId || "pcdt", prof.defaultLevel || "company", prof.defaultUnitId || "vp");
    updateDeptPreview();
  }

  // =========================================================================
  // TAB 2: PHÂN CẤP & PHÒNG BAN (N CẤP ĐỘNG + CÁC TỔ TRỰC THUỘC CÓ GHI CHÚ & THÀNH VIÊN)
  // =========================================================================
  function getLevelsForBlocDraft(khoi) {
    return hierarchyDraft
      .map((h, idx) => ({ ...h, _idx: idx }))
      .filter((h) => h.khoi === khoi)
      .sort((a, b) => Number(a.cap_so) - Number(b.cap_so));
  }

  function resetLevelForm() {
    editingLevelIdx = -1;
    const levels = getLevelsForBlocDraft(activeOrgTab);
    const nextCap = levels.length > 0 ? Math.max(...levels.map((l) => Number(l.cap_so) || 0)) + 1 : 1;
    document.getElementById("sysLvlNum").value = nextCap;
    document.getElementById("sysLvlLabel").value = "";
    document.getElementById("sysLvlAgency").value = "";
    document.getElementById("btnSysSaveLevel").textContent = "+ Thêm cấp";
    document.getElementById("btnSysCancelLevel").style.display = "none";
  }

  function populateChildUnitLevelSelect(selectedCapNum) {
    const sel = document.getElementById("sysChildUnitLevelSel");
    if (!sel) return;
    const levels = getLevelsForBlocDraft(activeOrgTab);
    sel.innerHTML = "";
    if (levels.length === 0) {
      const opt = document.createElement("option");
      opt.value = "2";
      opt.textContent = "Cấp 2 (chưa khai báo cấp trên)";
      sel.appendChild(opt);
      return;
    }
    levels.forEach((l) => {
      const parent = levels.find((p) => Number(p.cap_so) === Number(l.cap_so) - 1);
      const opt = document.createElement("option");
      opt.value = String(l.cap_so);
      opt.textContent = parent
        ? `Cấp ${l.cap_so} (${l.ten_cap}) → Cấp trên: ${parent.ten_co_quan || "Chưa đặt tên"}`
        : `Cấp ${l.cap_so} (${l.ten_cap}) — Cấp cao nhất`;
      sel.appendChild(opt);
    });
    const defaultCap = selectedCapNum || String(levels[levels.length - 1].cap_so);
    if (Array.from(sel.options).some((o) => o.value === String(defaultCap))) {
      sel.value = String(defaultCap);
    }
  }

  function renderLevelsList() {
    const div = document.getElementById("sysLevelsList");
    if (!div) return;
    const levels = getLevelsForBlocDraft(activeOrgTab);
    div.innerHTML = "";

    if (levels.length === 0) {
      div.innerHTML = '<div class="hint">Chưa có cấp cơ quan nào cho khối này. Nhập ở trên và bấm "+ Thêm cấp".</div>';
    } else {
      levels.forEach((l) => {
        const row = document.createElement("div");
        row.className = "ignore-item";
        if (l._idx === editingLevelIdx) {
          row.style.borderColor = "#1d5bd6";
          row.style.background = "#eff6ff";
        }
        row.innerHTML = `<div><span style="font-size:10.5px;font-weight:700;color:#1d5bd6;margin-right:6px;">Cấp ${l.cap_so}</span><strong>${esc(l.ten_co_quan || "(Chưa nhập tên cơ quan)")}</strong><div style="font-size:11px;color:#64748b;">${esc(l.ten_cap || `Cấp ${l.cap_so}`)}</div></div>`;

        const btns = document.createElement("div");
        btns.style.display = "flex";
        btns.style.gap = "5px";
        btns.style.flexShrink = "0";

        const editBtn = document.createElement("button");
        editBtn.type = "button";
        editBtn.className = "btn btn-sm";
        editBtn.textContent = "✏️ Sửa";
        editBtn.onclick = () => {
          editingLevelIdx = l._idx;
          document.getElementById("sysLvlNum").value = l.cap_so;
          document.getElementById("sysLvlLabel").value = l.ten_cap || "";
          document.getElementById("sysLvlAgency").value = l.ten_co_quan || "";
          document.getElementById("btnSysSaveLevel").textContent = "💾 Cập nhật cấp";
          document.getElementById("btnSysCancelLevel").style.display = "inline-flex";
          document.getElementById("sysLvlAgency").focus();
          renderLevelsList();
        };

        const delBtn = document.createElement("button");
        delBtn.type = "button";
        delBtn.className = "btn btn-danger btn-sm";
        delBtn.textContent = "🗑️";
        delBtn.onclick = async () => {
          const ok = await confirmDelete(`Cấp ${l.cap_so}: ${l.ten_co_quan || l.ten_cap || ""}`);
          if (!ok) return;
          hierarchyDraft.splice(l._idx, 1);
          if (editingLevelIdx === l._idx) resetLevelForm();
          else if (editingLevelIdx > l._idx) editingLevelIdx--;
          markDirty();
          syncDraftToRuntime();
          renderLevelsList();
          populateChildUnitLevelSelect();
          updateOrgSidebarSub();
        };

        btns.appendChild(editBtn);
        btns.appendChild(delBtn);
        row.appendChild(btns);
        div.appendChild(row);
      });
    }
    populateChildUnitLevelSelect();
  }

  function resetChildUnitForm() {
    editingChildUnitIdx = -1;
    document.getElementById("sysChildUnitName").value = "";
    document.getElementById("sysChildUnitCode").value = "";
    document.getElementById("btnSysSaveChildUnit").textContent = "+ Thêm đơn vị trực thuộc";
    document.getElementById("btnSysCancelChildUnit").style.display = "none";
  }

  function renderChildUnitsList() {
    const div = document.getElementById("sysChildUnitsList");
    if (!div) return;
    div.innerHTML = "";

    const isPcdt = activeOrgTab === "pcdt";
    const capWrap = document.getElementById("sysChildUnitCapWrap");
    if (capWrap) capWrap.style.display = isPcdt ? "block" : "none";

    const headingMap = {
      pcdt: "B. Danh sách Phòng/Ban & Đơn vị trực thuộc (Chuyên môn)",
      dang: "B. Danh sách Chi bộ trực thuộc Đảng ủy",
      congdoan: "B. Danh sách Công đoàn bộ phận trực thuộc",
      doan: "B. Danh sách Chi đoàn trực thuộc Đoàn Công ty"
    };
    const hEl = document.getElementById("sysChildUnitsHeading");
    if (hEl) hEl.textContent = headingMap[activeOrgTab] || "B. Danh sách đơn vị trực thuộc";

    let count = 0;
    unitsDraft.forEach((u, idx) => {
      if (u.khoi !== activeOrgTab) return;
      if (u.cap === "company" || u.cap === "team") return;
      count++;

      const lvlMatch = String(u.ghi_chu || "").match(/level:(\d+)/i);
      const lvlBadge = lvlMatch ? `Cấp ${lvlMatch[1]}` : (u.cap === "dept" ? "Phòng/Ban" : u.cap === "unit" ? "Đơn vị TT" : "Trực thuộc");

      const row = document.createElement("div");
      row.className = "ignore-item";
      if (idx === editingChildUnitIdx) {
        row.style.borderColor = "#1d5bd6";
        row.style.background = "#eff6ff";
      }
      row.innerHTML = `<div><span style="font-size:10.5px;font-weight:700;color:#1d5bd6;margin-right:6px;">${lvlBadge}</span><strong>${esc(u.don_vi_ban_hanh)}</strong> <span style="color:#475569;">(/${esc(u.ky_hieu_cong_van || "")})</span><div style="font-size:11px;color:#64748b;">Cấp trên: ${esc(u.co_quan_cap_tren || "—")}</div></div>`;

      const btns = document.createElement("div");
      btns.style.display = "flex";
      btns.style.gap = "5px";
      btns.style.flexShrink = "0";

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn btn-sm";
      editBtn.textContent = "✏️ Sửa";
      editBtn.onclick = () => {
        editingChildUnitIdx = idx;
        document.getElementById("sysChildUnitName").value = u.don_vi_ban_hanh || "";
        document.getElementById("sysChildUnitCode").value = u.ky_hieu_cong_van || "";
        if (lvlMatch) populateChildUnitLevelSelect(lvlMatch[1]);
        if (isPcdt && document.getElementById("sysChildUnitCap")) {
          document.getElementById("sysChildUnitCap").value = u.cap === "unit" ? "unit" : "dept";
        }
        document.getElementById("btnSysSaveChildUnit").textContent = "💾 Cập nhật đơn vị";
        document.getElementById("btnSysCancelChildUnit").style.display = "inline-flex";
        document.getElementById("sysChildUnitName").focus();
        renderChildUnitsList();
      };

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-danger btn-sm";
      delBtn.textContent = "🗑️";
      delBtn.onclick = async () => {
        const ok = await confirmDelete(`${u.don_vi_ban_hanh} (/${u.ky_hieu_cong_van || ""})`);
        if (!ok) return;
        unitsDraft.splice(idx, 1);
        if (editingChildUnitIdx === idx) resetChildUnitForm();
        else if (editingChildUnitIdx > idx) editingChildUnitIdx--;
        markDirty();
        syncDraftToRuntime();
        renderChildUnitsList();
        updateOrgSidebarSub();
      };

      btns.appendChild(editBtn);
      btns.appendChild(delBtn);
      row.appendChild(btns);
      div.appendChild(row);
    });

    if (count === 0) {
      div.innerHTML = '<div class="hint">Chưa có đơn vị trực thuộc nào. Nhập tên &amp; ký hiệu ở trên rồi bấm Thêm.</div>';
    }
  }

  // --- Nhóm 5: Các Tổ trực thuộc Công ty (Ghi chú + Kiểu chữ ký + Gán thành viên & Sắp xếp vị trí) ---
  function parseTeamGhiChuLocal(raw, teamName = "") {
    if (PCDT.parseTeamGhiChu) return PCDT.parseTeamGhiChu(raw, teamName);
    const parts = String(raw || "").split("|");
    let deptSlug = "";
    const notes = [];
    parts.forEach((p) => {
      const m = p.trim().match(/^dept:([a-z0-9_]+)$/i);
      if (m && !deptSlug) deptSlug = m[1].toLowerCase();
      else if (p.trim()) notes.push(p.trim());
    });
    return { deptSlug, layout: "grid2", showHeading: true, headingText: `${teamName}./.`, note: notes.join(" | ") };
  }

  function populateTeamDeptSelect() {
    const sel = document.getElementById("sysTeamDeptSel");
    if (!sel) return;
    sel.innerHTML = "";
    const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
    subUnits.forEach((u) => {
      const opt = document.createElement("option");
      opt.value = u.slug;
      opt.textContent = `${u.name} (/${u.code})`;
      sel.appendChild(opt);
    });
  }

  function populateTeamWordLabelDatalist() {
    const dl = document.getElementById("sysTmWordLabelDatalist");
    if (!dl) return;
    dl.innerHTML = "";
    const labels = PCDT.getSavedTeamSignLabels ? PCDT.getSavedTeamSignLabels() : [];
    labels.forEach((lbl) => {
      const o = document.createElement("option");
      o.value = lbl;
      dl.appendChild(o);
    });
  }

  function populateTeamMemberDeptSelect() {
    const sel = document.getElementById("sysTmDeptSel");
    if (!sel) return;
    const prev = sel.value;
    sel.innerHTML = "";
    const sources = PCDT.getTeamMemberSourceOptions
      ? PCDT.getTeamMemberSourceOptions()
      : (PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : []);
    sources.forEach((u) => {
      const opt = document.createElement("option");
      opt.value = u.slug;
      opt.textContent = u.slug === "ktt" ? "💼 KẾ TOÁN TRƯỞNG" : `${u.name} (/${u.code})`;
      sel.appendChild(opt);
    });
    if (prev && sources.some((u) => u.slug === prev)) sel.value = prev;
    populateTeamWordLabelDatalist();
    syncTeamMemberDeptRolesAndNames();
  }

  function syncTeamMemberDeptRolesAndNames(preferredRole = "", preferredName = "", preferredWordLabel = "") {
    const deptSlug = document.getElementById("sysTmDeptSel")?.value || "";
    const roleInp = document.getElementById("sysTmDeptRoleInput");
    const roleList = document.getElementById("sysTmDeptRoleDatalist");

    // Lấy danh sách người ký theo Phòng/Ban hoặc Kế toán trưởng
    const deptSigners = deptSlug === "ktt"
      ? signersDraft.filter((s) => s.group !== "team" && (PCDT.isKttSigner ? PCDT.isKttSigner(s) : normCmp(s.approvalTitle).includes("kế toán trưởng")))
      : signersDraft.filter((s) => s.group !== "team" && s.deptCode === deptSlug);

    if (roleList) {
      roleList.innerHTML = "";
      const seenR = new Set();
      deptSigners.forEach((s) => {
        const r = String(s.approvalTitle || "").trim();
        if (r && !seenR.has(normCmp(r))) {
          seenR.add(normCmp(r));
          const o = document.createElement("option");
          o.value = r;
          roleList.appendChild(o);
        }
      });
      if (deptSlug === "ktt" && !seenR.has(normCmp("Kế toán trưởng"))) {
        const o = document.createElement("option");
        o.value = "Kế toán trưởng";
        roleList.appendChild(o);
      } else {
        (PCDT.getSavedSignerTitles ? PCDT.getSavedSignerTitles("unit") : []).forEach((r) => {
          if (r && !seenR.has(normCmp(r))) {
            seenR.add(normCmp(r));
            const o = document.createElement("option");
            o.value = r;
            roleList.appendChild(o);
          }
        });
      }
    }

    if (preferredRole && roleInp) {
      roleInp.value = preferredRole;
    } else if (roleInp && !roleInp.value.trim()) {
      roleInp.value = deptSlug === "ktt" ? "Kế toán trưởng" : ((deptSigners[0] && deptSigners[0].approvalTitle) || "");
    }

    if (preferredWordLabel) {
      const wlInp = document.getElementById("sysTmWordLabelInput");
      if (wlInp) wlInp.value = preferredWordLabel;
      tmWordLabelTouched = true;
    }

    syncTeamMemberNameDropdown(preferredName);
  }

  function syncTeamMemberNameDropdown(preferredName = "") {
    const deptSlug = document.getElementById("sysTmDeptSel")?.value || "";
    const roleTxt = (document.getElementById("sysTmDeptRoleInput")?.value || "").trim();
    const nameSel = document.getElementById("sysTmMemberNameSel");
    const manInp = document.getElementById("sysTmMemberManualName");
    if (!nameSel) return;

    const deptSigners = deptSlug === "ktt"
      ? signersDraft.filter((s) => s.group !== "team" && (PCDT.isKttSigner ? PCDT.isKttSigner(s) : normCmp(s.approvalTitle).includes("kế toán trưởng")) && String(s.name || "").trim())
      : signersDraft.filter((s) => s.group !== "team" && s.deptCode === deptSlug && String(s.name || "").trim());

    const matched = roleTxt
      ? deptSigners.filter((s) => normCmp(s.approvalTitle) === normCmp(roleTxt) || normCmp(s.approvalTitle).includes(normCmp(roleTxt)))
      : deptSigners;
    const pool = matched.length > 0 ? matched : deptSigners;

    const seen = new Set();
    const names = [];
    pool.forEach((s) => {
      const nm = String(s.name || "").trim();
      if (nm && !seen.has(normCmp(nm))) {
        seen.add(normCmp(nm));
        names.push(nm);
      }
    });

    nameSel.innerHTML = "";
    names.forEach((nm) => {
      const o = document.createElement("option");
      o.value = nm;
      o.textContent = nm;
      nameSel.appendChild(o);
    });
    const oMan = document.createElement("option");
    oMan.value = OPT_MANUAL;
    oMan.textContent = "✏️ Nhập tay họ tên mới (tự lưu vào danh bạ)...";
    nameSel.appendChild(oMan);

    if (preferredName) {
      if (names.includes(preferredName)) {
        nameSel.value = preferredName;
        if (manInp) { manInp.style.display = "none"; manInp.value = ""; }
      } else {
        nameSel.value = OPT_MANUAL;
        if (manInp) { manInp.style.display = "block"; manInp.value = preferredName; }
      }
    } else if (names.length > 0) {
      nameSel.value = names[0];
      if (manInp) { manInp.style.display = "none"; manInp.value = ""; }
    } else {
      nameSel.value = OPT_MANUAL;
      if (manInp) { manInp.style.display = "block"; }
    }

    autoFillShortTeamWordLabel();
    updateTeamMemberWordPreview();
  }

  function autoFillShortTeamWordLabel(force = false) {
    const wlInp = document.getElementById("sysTmWordLabelInput");
    if (!wlInp) return;
    if (tmWordLabelTouched && !force && wlInp.value.trim()) return;
    const deptSlug = document.getElementById("sysTmDeptSel")?.value || "";
    const sources = PCDT.getTeamMemberSourceOptions ? PCDT.getTeamMemberSourceOptions() : [];
    const uObj = sources.find((u) => u.slug === deptSlug);
    const deptRole = (document.getElementById("sysTmDeptRoleInput")?.value || "").trim();
    const teamRole = (document.getElementById("sysTmRoleInput")?.value || "").trim();
    const shortTitle = PCDT.buildShortTeamSignTitle
      ? PCDT.buildShortTeamSignTitle(deptRole, deptSlug, uObj ? uObj.name : "", uObj ? uObj.code : "", teamRole)
      : deptRole.toUpperCase();
    wlInp.value = shortTitle.replace(/\r?\n/g, " / ");
  }

  function updateTeamMemberWordPreview() {
    const el = document.getElementById("sysTmWordPreview");
    if (!el) return;
    const wordLabel = (document.getElementById("sysTmWordLabelInput")?.value || "").trim();
    const nameSel = document.getElementById("sysTmMemberNameSel");
    const manInp = document.getElementById("sysTmMemberManualName");
    const memName = nameSel && nameSel.value === OPT_MANUAL ? (manInp?.value || "").trim() : (nameSel?.value || "").trim();
    el.textContent = `Đề mục in phía trên tên trong Word: ${wordLabel ? wordLabel.toUpperCase() : "(nhập đề mục)"}${memName ? " — " + memName : ""}`;
  }

  function resetTeamForm() {
    editingTeamIdx = -1;
    document.getElementById("sysTeamName").value = "";
    document.getElementById("sysTeamNote").value = "";
    const laySel = document.getElementById("sysTeamLayoutSel");
    if (laySel) laySel.value = "grid2";
    document.getElementById("btnSysSaveTeam").textContent = "+ Thêm Tổ trực thuộc";
    document.getElementById("btnSysCancelTeam").style.display = "none";
  }

  function resetTeamMemberForm() {
    editingTeamMemberIdx = -1;
    tmWordLabelTouched = false;
    document.getElementById("sysTmRoleInput").value = "";
    document.getElementById("sysTmDeptRoleInput").value = "";
    document.getElementById("sysTmMemberManualName").value = "";
    document.getElementById("sysTmWordLabelInput").value = "";
    const honSel = document.getElementById("sysTmHonorificSel");
    if (honSel) honSel.value = "Ông";
    document.getElementById("btnSysSaveTeamMember").textContent = "+ Gán thành viên vào Tổ";
    document.getElementById("btnSysCancelTeamMember").style.display = "none";
    syncTeamMemberDeptRolesAndNames();
  }

  function getSortedTeamMembersDraft(teamId) {
    const items = signersDraft
      .map((s, idx) => ({ s, idx, meta: PCDT.parseTeamMemberMeta ? PCDT.parseTeamMemberMeta(s.note) : { order: null, honorific: "Ông" } }))
      .filter(({ s }) => s.group === "team" && s.deptCode === teamId);
    const hasOrd = items.some((x) => x.meta.order !== null);
    items.sort((a, b) => {
      if (hasOrd) {
        const oa = a.meta.order !== null ? a.meta.order : 999 + a.idx;
        const ob = b.meta.order !== null ? b.meta.order : 999 + b.idx;
        if (oa !== ob) return oa - ob;
      }
      const ra = PCDT.getTeamMemberSortRank ? PCDT.getTeamMemberSortRank(a.s.approvalTitle) : 0;
      const rb = PCDT.getTeamMemberSortRank ? PCDT.getTeamMemberSortRank(b.s.approvalTitle) : 0;
      return ra !== rb ? ra - rb : a.idx - b.idx;
    });
    return items;
  }

  function moveTeamMemberOrder(teamId, sortedPos, delta) {
    const sorted = getSortedTeamMembersDraft(teamId);
    const targetPos = sortedPos + delta;
    if (targetPos < 0 || targetPos >= sorted.length) return;
    const tmp = sorted[sortedPos];
    sorted[sortedPos] = sorted[targetPos];
    sorted[targetPos] = tmp;
    sorted.forEach((entry, newOrd) => {
      const m = entry.meta || {};
      const nextNote = PCDT.buildTeamMemberMeta
        ? PCDT.buildTeamMemberMeta({ srcDept: m.srcDept, srcRole: m.srcRole, order: newOrd, honorific: m.honorific || "Ông" })
        : `srcDept:${m.srcDept || ""}|srcRole:${m.srcRole || ""}|ord:${newOrd}|sal:${m.honorific || "Ông"}`;
      signersDraft[entry.idx] = { ...signersDraft[entry.idx], note: nextNote };
    });
    markDirty();
    syncDraftToRuntime();
    renderTeamMembersList();
    setStatus("✅ Đã thay đổi thứ tự ký thành viên Tổ. Bấm 'Lưu cài đặt' để ghi cố định xuống CSV.");
  }

  function renderTeamsList() {
    const div = document.getElementById("sysTeamsList");
    if (!div) return;
    div.innerHTML = "";

    const teams = unitsDraft
      .map((u, idx) => ({ u, idx }))
      .filter(({ u }) => u.khoi === "pcdt" && u.cap === "team");

    if (teams.length > 0 && !teams.some(({ u }) => u.ma_don_vi === activeTeamId)) {
      activeTeamId = teams[0].u.ma_don_vi;
    } else if (teams.length === 0) {
      activeTeamId = "";
    }

    if (teams.length === 0) {
      div.innerHTML = '<div class="hint">Chưa có Tổ trực thuộc nào. Nhập Tên Tổ, chọn Phòng/Ban chủ trì và Ghi chú ở trên rồi bấm "+ Thêm Tổ trực thuộc".</div>';
    } else {
      teams.forEach(({ u, idx }) => {
        const parsed = parseTeamGhiChuLocal(u.ghi_chu, u.don_vi_ban_hanh);
        const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
        const deptObj = subUnits.find((d) => d.slug === parsed.deptSlug);
        const deptDesc = deptObj ? `${deptObj.name} (/${deptObj.code})` : `/${u.ky_hieu_cong_van || ""}`;
        const layoutDesc = parsed.layout === "split2" ? "Kiểu 2 (Tổ CG)" : "Kiểu 1 (Lưới 2 cột)";
        const memberCnt = signersDraft.filter((s) => s.group === "team" && s.deptCode === u.ma_don_vi).length;
        const isActive = u.ma_don_vi === activeTeamId;

        const row = document.createElement("div");
        row.className = "ignore-item";
        if (isActive || idx === editingTeamIdx) {
          row.style.borderColor = "#1d5bd6";
          row.style.background = "#eff6ff";
        }
        row.innerHTML = `<div><strong>${esc(u.don_vi_ban_hanh)}</strong>${parsed.note ? ` <span style="color:#0f766e;font-weight:600;">— ${esc(parsed.note)}</span>` : ""}<div style="font-size:11px;color:#64748b;">Ký hiệu: <strong>${esc(deptDesc)}</strong> · ${layoutDesc} · ${memberCnt} thành viên</div></div>`;

        const btns = document.createElement("div");
        btns.style.display = "flex";
        btns.style.gap = "5px";
        btns.style.flexShrink = "0";

        const memBtn = document.createElement("button");
        memBtn.type = "button";
        memBtn.className = isActive ? "btn btn-primary btn-sm" : "btn btn-sm";
        memBtn.textContent = `👥 Thành viên (${memberCnt})`;
        memBtn.onclick = () => {
          activeTeamId = u.ma_don_vi;
          resetTeamMemberForm();
          renderTeamsList();
          renderTeamMembersList();
        };

        const editBtn = document.createElement("button");
        editBtn.type = "button";
        editBtn.className = "btn btn-sm";
        editBtn.textContent = "✏️ Sửa";
        editBtn.onclick = () => {
          editingTeamIdx = idx;
          activeTeamId = u.ma_don_vi;
          document.getElementById("sysTeamName").value = u.don_vi_ban_hanh || "";
          if (parsed.deptSlug && document.getElementById("sysTeamDeptSel")) {
            document.getElementById("sysTeamDeptSel").value = parsed.deptSlug;
          }
          const laySel = document.getElementById("sysTeamLayoutSel");
          if (laySel) laySel.value = parsed.layout || "grid2";
          document.getElementById("sysTeamNote").value = parsed.note || "";
          document.getElementById("btnSysSaveTeam").textContent = "💾 Cập nhật Tổ";
          document.getElementById("btnSysCancelTeam").style.display = "inline-flex";
          document.getElementById("sysTeamName").focus();
          renderTeamsList();
          renderTeamMembersList();
        };

        const delBtn = document.createElement("button");
        delBtn.type = "button";
        delBtn.className = "btn btn-danger btn-sm";
        delBtn.textContent = "🗑️";
        delBtn.onclick = async () => {
          const ok = await confirmDelete(`${u.don_vi_ban_hanh}${parsed.note ? " — " + parsed.note : ""}`, `Sẽ xóa luôn ${memberCnt} thành viên thuộc Tổ này.`);
          if (!ok) return;
          const removedId = u.ma_don_vi;
          unitsDraft.splice(idx, 1);
          signersDraft = signersDraft.filter((s) => !(s.group === "team" && s.deptCode === removedId));
          if (editingTeamIdx === idx) resetTeamForm();
          else if (editingTeamIdx > idx) editingTeamIdx--;
          markDirty();
          syncDraftToRuntime();
          renderTeamsList();
          renderTeamMembersList();
          updateOrgSidebarSub();
        };

        btns.appendChild(memBtn);
        btns.appendChild(editBtn);
        btns.appendChild(delBtn);
        row.appendChild(btns);
        div.appendChild(row);
      });
    }

    renderTeamMembersList();
  }

  function renderTeamMembersList() {
    const card = document.getElementById("sysTeamMembersCard");
    const hdr = document.getElementById("sysTeamMembersHeading");
    const div = document.getElementById("sysTeamMembersList");
    if (!card || !div) return;

    const teamUnit = unitsDraft.find((u) => u.khoi === "pcdt" && u.cap === "team" && u.ma_don_vi === activeTeamId);
    if (!teamUnit) {
      card.style.display = "none";
      return;
    }
    card.style.display = "block";
    const parsed = parseTeamGhiChuLocal(teamUnit.ghi_chu, teamUnit.don_vi_ban_hanh);
    hdr.textContent = `B. Thành viên của: ${teamUnit.don_vi_ban_hanh}${parsed.note ? " — " + parsed.note : ""} (dùng ▲ / ▼ để sắp vị trí ký)`;

    const members = getSortedTeamMembersDraft(activeTeamId);

    div.innerHTML = "";
    if (members.length === 0) {
      div.innerHTML = '<div class="hint">Chưa có thành viên nào được gán cho Tổ này. Chọn Vai trò → Phòng/Ban (hoặc Kế toán trưởng) → Chức danh → Họ tên → Đề mục ngắn rồi bấm "+ Gán thành viên vào Tổ".</div>';
      return;
    }

    members.forEach(({ s, idx, meta }, pos) => {
      const row = document.createElement("div");
      row.className = "ignore-item";
      if (idx === editingTeamMemberIdx) {
        row.style.borderColor = "#1d5bd6";
        row.style.background = "#eff6ff";
      }
      const salTxt = meta && meta.honorific ? `${meta.honorific} ` : "";
      row.innerHTML = `<div><span style="font-size:10.5px;font-weight:700;color:#64748b;margin-right:5px;">#${pos + 1}</span><span style="font-size:10.5px;font-weight:700;color:#0f766e;margin-right:6px;">${esc(s.approvalTitle || "Thành viên")}</span><strong>${esc(salTxt + (s.name || "(Chưa có tên)"))}</strong><div style="font-size:11px;color:#1e40af;">Đề mục trên Word: <strong>${esc((s.title || "").replace(/\r?\n/g, " / "))}</strong></div></div>`;

      const btns = document.createElement("div");
      btns.style.display = "flex";
      btns.style.gap = "4px";
      btns.style.flexShrink = "0";

      const upBtn = document.createElement("button");
      upBtn.type = "button";
      upBtn.className = "btn btn-sm btn-ord";
      upBtn.textContent = "▲";
      upBtn.title = "Đưa lên trước";
      upBtn.disabled = pos === 0;
      upBtn.onclick = () => moveTeamMemberOrder(activeTeamId, pos, -1);

      const downBtn = document.createElement("button");
      downBtn.type = "button";
      downBtn.className = "btn btn-sm btn-ord";
      downBtn.textContent = "▼";
      downBtn.title = "Đưa xuống sau";
      downBtn.disabled = pos === members.length - 1;
      downBtn.onclick = () => moveTeamMemberOrder(activeTeamId, pos, 1);

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn btn-sm";
      editBtn.textContent = "✏️ Sửa";
      editBtn.onclick = () => {
        editingTeamMemberIdx = idx;
        document.getElementById("sysTmRoleInput").value = s.approvalTitle || "";
        if (meta.srcDept && document.getElementById("sysTmDeptSel")) {
          document.getElementById("sysTmDeptSel").value = meta.srcDept;
        }
        const honSel = document.getElementById("sysTmHonorificSel");
        if (honSel) honSel.value = meta.honorific || "Ông";
        const wordLbl = (s.title || "").replace(/\r?\n/g, " / ");
        syncTeamMemberDeptRolesAndNames(meta.srcRole || "", s.name || "", wordLbl);
        document.getElementById("btnSysSaveTeamMember").textContent = "💾 Cập nhật thành viên";
        document.getElementById("btnSysCancelTeamMember").style.display = "inline-flex";
        renderTeamMembersList();
      };

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-danger btn-sm";
      delBtn.textContent = "🗑️";
      delBtn.onclick = async () => {
        const ok = await confirmDelete(`${s.approvalTitle || "Thành viên"}: ${s.name || ""}`);
        if (!ok) return;
        signersDraft.splice(idx, 1);
        if (editingTeamMemberIdx === idx) resetTeamMemberForm();
        else if (editingTeamMemberIdx > idx) editingTeamMemberIdx--;
        markDirty();
        syncDraftToRuntime();
        renderTeamsList();
      };

      btns.appendChild(upBtn);
      btns.appendChild(downBtn);
      btns.appendChild(editBtn);
      btns.appendChild(delBtn);
      row.appendChild(btns);
      div.appendChild(row);
    });
  }

  function updateOrgSidebarSub() {
    const teamCount = unitsDraft.filter((u) => u.khoi === "pcdt" && u.cap === "team").length;
    const sub = document.getElementById("sbOrgSub");
    if (sub) sub.textContent = `4 khối + ${teamCount} Tổ trực thuộc`;
  }

  function switchOrgSubtab(orgKey) {
    activeOrgTab = orgKey || "pcdt";
    document.querySelectorAll("#orgSubtabsBar .subtab-btn").forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-org") === activeOrgTab);
    });

    const isTeam = activeOrgTab === "team";
    document.getElementById("orgHierarchyPane").style.display = isTeam ? "none" : "block";
    document.getElementById("orgTeamsPane").style.display = isTeam ? "block" : "none";

    if (isTeam) {
      resetTeamForm();
      populateTeamDeptSelect();
      populateTeamMemberDeptSelect();
      renderTeamsList();
    } else {
      resetLevelForm();
      renderLevelsList();
      resetChildUnitForm();
      renderChildUnitsList();
    }
  }

  // =========================================================================
  // TAB 3: DANH BẠ NGƯỜI KÝ (LỌC TRỰC TIẾP THEO NHÓM & PHÒNG BAN + KẾ TOÁN TRƯỞNG)
  // =========================================================================
  function mapSignerToUiOrgGroup(s) {
    if (PCDT.isKttSigner && PCDT.isKttSigner(s)) return "ktt";
    if (s.group === "dept") return "unit";
    if (s.khoi === "dang") return "dang";
    if (s.khoi === "congdoan") return "congdoan";
    if (s.khoi === "doan") return "doan";
    return "bgd";
  }

  function populateSigUnitSelect() {
    const sel = document.getElementById("sysSigUnitSel");
    if (!sel) return;
    const prev = sel.value;
    sel.innerHTML = "";
    const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
    subUnits.forEach((u) => {
      const opt = document.createElement("option");
      opt.value = u.slug;
      opt.textContent = `${u.name} (/${u.code})`;
      sel.appendChild(opt);
    });
    if (prev && subUnits.some((u) => u.slug === prev)) sel.value = prev;
  }

  function populateSigRoleDatalist() {
    const dl = document.getElementById("sysSigRoleDatalist");
    if (!dl) return;
    const orgGrp = document.getElementById("sysSigOrgGroup")?.value || "bgd";
    const titles = PCDT.getSavedSignerTitles ? PCDT.getSavedSignerTitles(orgGrp) : [];
    if (orgGrp === "ktt" && !titles.some((t) => normCmp(t) === normCmp("Kế toán trưởng"))) {
      titles.unshift("Kế toán trưởng");
    }
    dl.innerHTML = "";
    titles.forEach((t) => {
      const opt = document.createElement("option");
      opt.value = t;
      dl.appendChild(opt);
    });
  }

  function updateSigOrgVisibilityAndPreview() {
    const orgGrp = document.getElementById("sysSigOrgGroup")?.value || "bgd";
    const unitWrap = document.getElementById("sysSigUnitWrap");
    if (unitWrap) unitWrap.style.display = orgGrp === "unit" ? "block" : "none";
    populateSigRoleDatalist();
    updateSigIssuingPreview();
    renderSysSignersList();
  }

  function updateSigIssuingPreview() {
    const el = document.getElementById("sysSigIssuingPreview");
    if (!el) return;
    const orgGrp = document.getElementById("sysSigOrgGroup")?.value || "bgd";
    const rawRole = (document.getElementById("sysSigRoleInput")?.value || "").trim();
    if (!rawRole) {
      el.textContent = "Khi ký ban hành: (tự suy diễn KT. / TM. theo chức danh đã nhập)";
      return;
    }
    const inferred = PCDT.inferIssuingTitleFromRole ? PCDT.inferIssuingTitleFromRole(orgGrp, rawRole) : rawRole.toUpperCase();
    el.textContent = `Khi ký ban hành: ${inferred.replace(/\n/g, " / ")}`;
  }

  function resetSysSignerForm() {
    editingSysSignerIdx = -1;
    document.getElementById("sysSigRoleInput").value = "";
    document.getElementById("sysSigName").value = "";
    document.getElementById("btnSysSaveSigner").textContent = "+ Thêm vào danh bạ";
    document.getElementById("btnSysCancelSigner").style.display = "none";
    updateSigIssuingPreview();
  }

  function renderSysSignersList() {
    const div = document.getElementById("sysSignersList");
    if (!div) return;
    const activeGrp = document.getElementById("sysSigOrgGroup")?.value || "bgd";
    const activeUnitSlug = activeGrp === "unit" ? (document.getElementById("sysSigUnitSel")?.value || "") : "";
    div.innerHTML = "";

    const nonTeam = signersDraft.filter((s) => s.group !== "team");
    const namedCount = nonTeam.filter((s) => String(s.name || "").trim()).length;
    const subEl = document.getElementById("sbSignersSub");
    if (subEl) subEl.textContent = `${namedCount}/${nonTeam.length} đã gán tên`;

    const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
    const grpBadges = {
      bgd: "⭐ Ban Giám đốc",
      ktt: "💼 Kế toán trưởng",
      dang: "🚩 Đảng ủy",
      congdoan: "🤝 Công đoàn",
      doan: "🔵 Đoàn TN",
      unit: "🏢 Đơn vị TT"
    };

    let rendered = 0;
    signersDraft.forEach((s, idx) => {
      if (s.group === "team") return;
      const uiGrp = mapSignerToUiOrgGroup(s);
      if (uiGrp !== activeGrp) return;
      if (activeGrp === "unit" && activeUnitSlug && String(s.deptCode || "").toLowerCase() !== activeUnitSlug.toLowerCase()) {
        return;
      }
      rendered++;

      const unitObj = uiGrp === "unit" ? subUnits.find((u) => u.slug === s.deptCode) : null;
      const badgeTxt = uiGrp === "unit" && unitObj ? `🏢 ${unitObj.code}` : (grpBadges[uiGrp] || uiGrp);
      const nameTxt = s.name ? `<strong>${esc(s.name)}</strong>` : '<em style="color:#94a3b8;">(Chưa gán tên — bấm Sửa để điền)</em>';

      const row = document.createElement("div");
      row.className = "ignore-item";
      if (idx === editingSysSignerIdx) {
        row.style.borderColor = "#1d5bd6";
        row.style.background = "#eff6ff";
      }
      row.innerHTML = `<div><span style="font-size:10.5px;font-weight:700;color:#1d5bd6;margin-right:6px;">${esc(badgeTxt)}</span><strong>${esc(s.approvalTitle || (s.title || "").replace(/\n/g, " / "))}</strong> · ${nameTxt}<div style="font-size:11px;color:#64748b;">Ký ban hành: ${esc((s.title || "").replace(/\n/g, " / "))}</div></div>`;

      const btns = document.createElement("div");
      btns.style.display = "flex";
      btns.style.gap = "5px";
      btns.style.flexShrink = "0";

      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn btn-sm";
      editBtn.textContent = "✏️ Sửa";
      editBtn.onclick = () => {
        editingSysSignerIdx = idx;
        document.getElementById("sysSigOrgGroup").value = uiGrp;
        if (uiGrp === "unit" && s.deptCode) {
          document.getElementById("sysSigUnitSel").value = s.deptCode;
        }
        document.getElementById("sysSigRoleInput").value = s.approvalTitle || "";
        document.getElementById("sysSigName").value = s.name || "";
        updateSigOrgVisibilityAndPreview();
        document.getElementById("btnSysSaveSigner").textContent = "💾 Cập nhật";
        document.getElementById("btnSysCancelSigner").style.display = "inline-flex";
        document.getElementById("sysSigName").focus();
      };

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-danger btn-sm";
      delBtn.textContent = "🗑️";
      delBtn.onclick = async () => {
        const ok = await confirmDelete(`${s.approvalTitle || ""}${s.name ? " — " + s.name : ""}`);
        if (!ok) return;
        signersDraft.splice(idx, 1);
        if (editingSysSignerIdx === idx) resetSysSignerForm();
        else if (editingSysSignerIdx > idx) editingSysSignerIdx--;
        markDirty();
        syncDraftToRuntime();
        renderSysSignersList();
      };

      btns.appendChild(editBtn);
      btns.appendChild(delBtn);
      row.appendChild(btns);
      div.appendChild(row);
    });

    const filterBadge = document.getElementById("sysSignersFilterBadge");
    if (filterBadge) {
      const unitObj = activeGrp === "unit" ? subUnits.find((u) => u.slug === activeUnitSlug) : null;
      const scopeName = activeGrp === "unit" && unitObj ? unitObj.name : (grpBadges[activeGrp] || activeGrp);
      filterBadge.textContent = `${scopeName} (${rendered} mục)`;
    }

    if (rendered === 0) {
      div.innerHTML = '<div class="hint">Chưa có thành viên nào trong nhóm / đơn vị đang chọn. Nhập Chức danh &amp; Họ tên ở trên rồi bấm "+ Thêm vào danh bạ".</div>';
    }
  }

  // =========================================================================
  // TAB 4: ĐỘNG CƠ AI & API KEY
  // =========================================================================
  function updateAiCardsVisibility() {
    const p = document.getElementById("sysAiProvider").value;
    document.getElementById("sysGeminiCard").style.display = p === "gemini" ? "block" : "none";
    document.getElementById("sysOllamaCard").style.display = p === "ollama" ? "block" : "none";
    const sub = document.getElementById("sbAiSub");
    if (sub) {
      if (p === "ollama") sub.textContent = `Ollama: ${document.getElementById("sysOllamaModel").value || "local"}`;
      else if (p === "offline") sub.textContent = "Chỉ Offline 3 lớp";
      else sub.textContent = (document.getElementById("sysApiKey").value || "").trim() ? "Gemini Online (Đã có Key)" : "Gemini Online (Chưa có Key)";
    }
  }

  function loadAiSection() {
    const cfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini", ollamaUrl: "http://127.0.0.1:11434", ollamaModel: "qwen3:4b" };
    document.getElementById("sysAiProvider").value = cfg.provider || "gemini";
    document.getElementById("sysApiKey").value = localStorage.getItem("gemini_api_key") || "";
    document.getElementById("sysOllamaUrl").value = cfg.ollamaUrl || "http://127.0.0.1:11434";

    const mSel = document.getElementById("sysOllamaModel");
    if (cfg.ollamaModel && !Array.from(mSel.options).some((o) => o.value === cfg.ollamaModel)) {
      const opt = document.createElement("option");
      opt.value = cfg.ollamaModel;
      opt.textContent = cfg.ollamaModel;
      mSel.appendChild(opt);
    }
    if (cfg.ollamaModel) mSel.value = cfg.ollamaModel;
    updateAiCardsVisibility();
  }

  async function handleFetchOllamaModels() {
    const url = (document.getElementById("sysOllamaUrl").value || "http://127.0.0.1:11434").trim();
    const btn = document.getElementById("btnSysFetchOllama");
    btn.disabled = true;
    btn.textContent = "⏳ Đang quét...";
    try {
      const models = await PCDT.fetchOllamaModels(url);
      if (models.length === 0) {
        setStatus("⚠️ Kết nối được Ollama nhưng chưa có model nào (chạy: ollama pull qwen3:4b).", true);
      } else {
        const mSel = document.getElementById("sysOllamaModel");
        const prev = mSel.value;
        mSel.innerHTML = "";
        models.forEach((m) => {
          const opt = document.createElement("option");
          opt.value = m;
          opt.textContent = m;
          mSel.appendChild(opt);
        });
        if (models.includes(prev)) mSel.value = prev;
        updateAiCardsVisibility();
        setStatus(`✅ Tìm thấy ${models.length} model Ollama nội bộ!`);
      }
    } catch (err) {
      setStatus("❌ Không quét được Ollama: " + err.message, true);
    } finally {
      btn.disabled = false;
      btn.textContent = "🔄 Quét model";
    }
  }

  // =========================================================================
  // TAB 5: QUY ĐỊNH NỘI BỘ, TỪ ĐIỂN & DANH SÁCH BỎ QUA
  // =========================================================================
  function updateRulesMetaLabel() {
    const txt = (document.getElementById("sysRulesTextarea").value || "").trim();
    document.getElementById("sysRulesMeta").textContent = txt ? `${txt.length} ký tự` : "Đang trống";
    const tdCnt = PCDT.getCustomDict ? PCDT.getCustomDict().length : 0;
    const tsCnt = PCDT.getCustomWrongDict ? PCDT.getCustomWrongDict().length : 0;
    const igCnt = PCDT.getGlobalIgnoredList ? PCDT.getGlobalIgnoredList().length : 0;
    document.getElementById("sbRulesSub").textContent = `${txt ? "Có quy định" : "Chưa có QĐ"} · ${tdCnt + tsCnt} từ · ${igCnt} bỏ qua`;
  }

  function renderDictionariesAndIgnore() {
    const tdList = PCDT.getCustomDict ? PCDT.getCustomDict() : [];
    document.getElementById("sysTudungCount").textContent = String(tdList.length);
    const tdDiv = document.getElementById("sysTudungList");
    tdDiv.innerHTML = "";
    tdList.forEach((w) => {
      const chip = document.createElement("span");
      chip.className = "chip";
      chip.innerHTML = `<span>${esc(w)}</span>`;
      const del = document.createElement("button");
      del.type = "button";
      del.className = "chip-del";
      del.textContent = "×";
      del.onclick = async () => {
        const ok = await confirmDelete(`Từ đúng "${w}"`);
        if (!ok) return;
        PCDT.removeCustomDictWord(w);
        renderDictionariesAndIgnore();
      };
      chip.appendChild(del);
      tdDiv.appendChild(chip);
    });

    const tsList = PCDT.getCustomWrongDict ? PCDT.getCustomWrongDict() : [];
    document.getElementById("sysTusaiCount").textContent = String(tsList.length);
    const tsDiv = document.getElementById("sysTusaiList");
    tsDiv.innerHTML = "";
    tsList.forEach((p) => {
      const chip = document.createElement("span");
      chip.className = "chip";
      chip.innerHTML = `<span><strong>${esc(p.wrong)}</strong> → ${esc(p.right)}</span>`;
      const del = document.createElement("button");
      del.type = "button";
      del.className = "chip-del";
      del.textContent = "×";
      del.onclick = async () => {
        const ok = await confirmDelete(`Từ sai "${p.wrong} → ${p.right}"`);
        if (!ok) return;
        PCDT.removeCustomWrongPair(p.wrong);
        renderDictionariesAndIgnore();
      };
      chip.appendChild(del);
      tsDiv.appendChild(chip);
    });

    const igList = PCDT.getGlobalIgnoredList ? PCDT.getGlobalIgnoredList() : [];
    document.getElementById("sysIgnoreCount").textContent = String(igList.length);
    const igDiv = document.getElementById("sysIgnoreList");
    igDiv.innerHTML = "";
    if (igList.length === 0) {
      igDiv.innerHTML = '<div class="hint" style="margin:4px 0;">Chưa có quy tắc bỏ qua chung nào.</div>';
    } else {
      igList.forEach((r) => {
        const row = document.createElement("div");
        row.className = "ignore-item";
        row.innerHTML = `<div><strong>${esc(r.quote || r.issue || "")}</strong><div style="font-size:11px;color:#64748b;">Lý do: ${esc(r.reason || "")}</div></div>`;
        const del = document.createElement("button");
        del.type = "button";
        del.className = "btn btn-danger btn-sm";
        del.textContent = "Xóa";
        del.onclick = async () => {
          const ok = await confirmDelete(`Mục bỏ qua "${r.quote || r.issue || ""}"`);
          if (!ok) return;
          const next = PCDT.getGlobalIgnoredList().filter((it) => it.id !== r.id);
          PCDT.saveGlobalIgnoredList(next);
          renderDictionariesAndIgnore();
        };
        row.appendChild(del);
        igDiv.appendChild(row);
      });
    }
    updateRulesMetaLabel();
  }

  async function loadRulesSection() {
    if (PCDT.loadInternalRulesFromServer) {
      await PCDT.loadInternalRulesFromServer(false);
    }
    const info = PCDT.getInternalRulesInfo ? PCDT.getInternalRulesInfo() : { text: localStorage.getItem("custom_rules_text") || "" };
    document.getElementById("sysRulesTextarea").value = info.text || "";
    renderDictionariesAndIgnore();
  }

  // =========================================================================
  // LƯU TOÀN BỘ (KHÔNG TỰ ĐÓNG CỬA SỔ)
  // =========================================================================
  async function saveAllSystemSettings() {
    const saveBtn = document.getElementById("btnSysSave");
    if (saveBtn) saveBtn.disabled = true;
    try {
      setStatus("⏳ Đang lưu cài đặt hệ thống, phân cấp động, các Tổ & danh bạ người ký...");

      syncDraftToRuntime();
      let savedHierToDisk = false;
      if (PCDT.applyHierarchyToUnitsAndPersist) {
        const rh = await PCDT.applyHierarchyToUnitsAndPersist(hierarchyDraft);
        savedHierToDisk = Boolean(rh && rh.savedToDisk);
        unitsDraft = (PCDT.CATALOG_UNITS || []).map((u) => ({ ...u }));
      }

      let savedSignersToDisk = false;
      if (PCDT.persistSignersDirectory) {
        const rs = await PCDT.persistSignersDirectory(signersDraft);
        savedSignersToDisk = Boolean(rs && rs.savedToDisk);
      }

      const prevProf = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
      PCDT.saveUserDeptProfile({
        ...prevProf,
        defaultProfileId: document.getElementById("sysDefProfile").value || "pcdt",
        defaultLevel: document.getElementById("sysDefLevel").value || "company",
        defaultUnitId: document.getElementById("sysDefUnit").value || "vp"
      });
      PCDT.applyUserDeptDefaultsForSession();
      updateDeptPreview();
      updateOrgSidebarSub();

      const provider = document.getElementById("sysAiProvider").value || "gemini";
      const apiKey = document.getElementById("sysApiKey").value.trim();
      if (apiKey) localStorage.setItem("gemini_api_key", apiKey);
      else localStorage.removeItem("gemini_api_key");

      PCDT.saveAiSettings({
        provider,
        ollamaUrl: (document.getElementById("sysOllamaUrl").value || "http://127.0.0.1:11434").trim(),
        ollamaModel: (document.getElementById("sysOllamaModel").value || "qwen3:4b").trim()
      });
      updateAiCardsVisibility();

      const rulesText = document.getElementById("sysRulesTextarea").value || "";
      const resRules = await PCDT.saveInternalRulesText(rulesText, "config/quy-dinh-noi-bo.txt");
      updateRulesMetaLabel();

      const allDisk = resRules.savedToDisk && savedHierToDisk && savedSignersToDisk;
      isDirty = false;
      setStatus(
        allDisk
          ? "✅ Đã lưu cài đặt & ghi đồng bộ xuống config/*.csv + config/quy-dinh-noi-bo.txt!"
          : "✅ Đã lưu cài đặt hệ thống (phân cấp, các Tổ, danh bạ, AI & quy định)!"
      );

      sendToParent({ type: "SYSTEM_SETTINGS_SAVED", savedRulesToDisk: allDisk });
      return true;
    } catch (err) {
      console.error("[PCĐT System Settings Save]", err);
      setStatus("❌ Lỗi khi lưu cài đặt: " + (err && err.message ? err.message : String(err)), true);
      return false;
    } finally {
      if (saveBtn) saveBtn.disabled = false;
    }
  }

  async function initSystemSettings() {
    if (PCDT.loadOrgCatalog) {
      await PCDT.loadOrgCatalog(true);
    }

    hierarchyDraft = (PCDT.CATALOG_HIERARCHY || []).map((h) => ({ ...h }));
    unitsDraft = (PCDT.CATALOG_UNITS || []).map((u) => ({ ...u }));
    signersDraft = (PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : []).map((s) => ({ ...s }));

    loadGeneralSection();
    populateTeamDeptSelect();
    populateTeamMemberDeptSelect();
    switchOrgSubtab("pcdt");
    updateOrgSidebarSub();
    populateSigUnitSelect();
    updateSigOrgVisibilityAndPreview();
    renderSysSignersList();
    loadAiSection();
    await loadRulesSection();

    const params = new URLSearchParams(window.location.search || "");
    const initialTab = params.get("tab");
    if (initialTab === "org") switchSection("secOrg");
    else if (initialTab === "signers") switchSection("secSigners");
    else if (initialTab === "ai") switchSection("secAi");
    else if (initialTab === "rules") switchSection("secRules");
    else switchSection("secGeneral");

    document.querySelectorAll(".sidebar .nav-btn").forEach((btn) => {
      btn.onclick = () => switchSection(btn.getAttribute("data-sec"));
    });

    // Tab 1 events
    document.getElementById("sysDefProfile").onchange = (e) => {
      const pid = e.target.value;
      populateGeneralLevels(pid, "");
      const lvl = document.getElementById("sysDefLevel").value;
      populateGeneralUnits(pid, lvl, "");
      updateDeptPreview();
      markDirty();
    };
    document.getElementById("sysDefLevel").onchange = () => {
      const pid = document.getElementById("sysDefProfile").value;
      const lvl = document.getElementById("sysDefLevel").value;
      const prevUnit = document.getElementById("sysDefUnit").value;
      const slug = String(prevUnit || "").replace(/^dept_/i, "");
      const candidate = pid === "pcdt" && lvl === "dept" ? `dept_${slug}` : slug;
      populateGeneralUnits(pid, lvl, candidate);
      updateDeptPreview();
      markDirty();
    };
    document.getElementById("sysDefUnit").onchange = () => {
      updateDeptPreview();
      markDirty();
    };

    // Tab 2: Phân cấp động & Phòng ban
    document.querySelectorAll("#orgSubtabsBar .subtab-btn").forEach((b) => {
      b.onclick = () => switchOrgSubtab(b.getAttribute("data-org"));
    });

    document.getElementById("btnSysSaveLevel").onclick = () => {
      const capSo = Math.max(1, Number(document.getElementById("sysLvlNum").value) || 1);
      const tenCap = document.getElementById("sysLvlLabel").value.trim() || `Cấp ${capSo}`;
      const tenCoQuan = document.getElementById("sysLvlAgency").value.trim().toUpperCase();
      if (!tenCoQuan) return alert("Vui lòng nhập Tên cơ quan của cấp này.");

      if (editingLevelIdx >= 0 && hierarchyDraft[editingLevelIdx]) {
        hierarchyDraft[editingLevelIdx] = {
          ...hierarchyDraft[editingLevelIdx],
          cap_so: capSo,
          ten_cap: tenCap,
          ten_co_quan: tenCoQuan
        };
        setStatus("✅ Đã cập nhật cấp cơ quan. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      } else {
        const dupIdx = hierarchyDraft.findIndex((h) => h.khoi === activeOrgTab && Number(h.cap_so) === capSo);
        if (dupIdx >= 0) {
          hierarchyDraft[dupIdx] = { ...hierarchyDraft[dupIdx], ten_cap: tenCap, ten_co_quan: tenCoQuan };
        } else {
          hierarchyDraft.push({ khoi: activeOrgTab, cap_so: capSo, ten_cap: tenCap, ten_co_quan: tenCoQuan, ghi_chu: "" });
        }
        setStatus("✅ Đã thêm cấp cơ quan mới. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      }
      markDirty();
      syncDraftToRuntime();
      resetLevelForm();
      renderLevelsList();
      renderChildUnitsList();
    };
    document.getElementById("btnSysCancelLevel").onclick = () => {
      resetLevelForm();
      renderLevelsList();
    };

    document.getElementById("btnSysSaveChildUnit").onclick = () => {
      const name = document.getElementById("sysChildUnitName").value.trim().toUpperCase();
      const code = document.getElementById("sysChildUnitCode").value.trim().toUpperCase();
      const myLvl = Number(document.getElementById("sysChildUnitLevelSel").value) || 4;
      if (!name) return alert("Vui lòng nhập Tên đơn vị ban hành.");

      const isPcdt = activeOrgTab === "pcdt";
      const cap = isPcdt ? (document.getElementById("sysChildUnitCap").value || "dept") : "branch";
      const levels = getLevelsForBlocDraft(activeOrgTab);
      const parentRow = levels.find((l) => Number(l.cap_so) === myLvl - 1) || levels.find((l) => Number(l.cap_so) === 3);
      const parentName = (parentRow && parentRow.ten_co_quan) || "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP";

      if (editingChildUnitIdx >= 0 && unitsDraft[editingChildUnitIdx]) {
        const oldNote = String(unitsDraft[editingChildUnitIdx].ghi_chu || "").replace(/\|?level:\d+/gi, "").trim();
        unitsDraft[editingChildUnitIdx] = {
          ...unitsDraft[editingChildUnitIdx],
          cap,
          co_quan_cap_tren: parentName,
          don_vi_ban_hanh: name,
          ky_hieu_cong_van: code || unitsDraft[editingChildUnitIdx].ky_hieu_cong_van,
          ky_hieu_co_ten_loai: code || unitsDraft[editingChildUnitIdx].ky_hieu_co_ten_loai,
          ghi_chu: oldNote ? `level:${myLvl}|${oldNote}` : `level:${myLvl}`
        };
        setStatus("✅ Đã cập nhật đơn vị trực thuộc. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      } else {
        const slug = slugifyVietnamese(name) || Date.now().toString(36);
        const maDonVi = isPcdt ? `${cap}_${slug}` : `${activeOrgTab}_${slug}`;
        const defaultSep = activeOrgTab === "dang" ? "*" : activeOrgTab === "doan" ? "***" : "line";
        unitsDraft.push({
          khoi: activeOrgTab,
          cap,
          ma_don_vi: maDonVi,
          co_quan_cap_tren: parentName,
          don_vi_ban_hanh: name,
          dia_danh: "Đồng Tháp",
          dau_phan_cach: defaultSep,
          ky_hieu_cong_van: code || slug.toUpperCase(),
          ky_hieu_co_ten_loai: code || slug.toUpperCase(),
          tham_quyen_ban_hanh: name,
          chuc_vu_ky_mac_dinh: isPcdt ? (cap === "unit" ? "GIÁM ĐỐC" : "TRƯỞNG PHÒNG") : (activeOrgTab === "congdoan" ? "TM. BAN CHẤP HÀNH\nCHỦ TỊCH" : "BÍ THƯ"),
          quyen_han_ky_hop_le: [],
          noi_nhan_mac_dinh: `- Như trên;\n- Lưu: ${code || "VT"}.`,
          ghi_chu: `level:${myLvl}`
        });
        setStatus("✅ Đã thêm đơn vị trực thuộc mới. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      }
      markDirty();
      syncDraftToRuntime();
      resetChildUnitForm();
      renderChildUnitsList();
      updateOrgSidebarSub();
    };
    document.getElementById("btnSysCancelChildUnit").onclick = () => {
      resetChildUnitForm();
      renderChildUnitsList();
    };

    // Tab 2 - Sub-tab 5: Các Tổ trực thuộc Công ty (Ghi chú + Kiểu chữ ký + Gán thành viên & Sắp xếp vị trí)
    document.getElementById("btnSysSaveTeam").onclick = () => {
      const name = document.getElementById("sysTeamName").value.trim().toUpperCase();
      const deptSlug = document.getElementById("sysTeamDeptSel").value || "dt";
      const layout = document.getElementById("sysTeamLayoutSel").value || "grid2";
      const note = document.getElementById("sysTeamNote").value.trim().replace(/\|/g, "-");
      if (!name) return alert("Vui lòng nhập Tên Tổ trực thuộc Công ty (VD: TỔ THẨM ĐỊNH, TỔ CHUYÊN GIA).");
      const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
      const deptObj = subUnits.find((d) => d.slug === deptSlug);
      const deptCode = deptObj ? deptObj.code : deptSlug.toUpperCase();
      const pcdtLevels = getLevelsForBlocDraft("pcdt");
      const cap3Row = pcdtLevels.find((h) => Number(h.cap_so) === 3);
      const parentCompany = (cap3Row && cap3Row.ten_co_quan) || "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP";

      const prevParsed = editingTeamIdx >= 0 && unitsDraft[editingTeamIdx]
        ? parseTeamGhiChuLocal(unitsDraft[editingTeamIdx].ghi_chu, name)
        : null;
      const ghiChuVal = PCDT.buildTeamGhiChu
        ? PCDT.buildTeamGhiChu({
            deptSlug,
            layout,
            showHeading: prevParsed ? prevParsed.showHeading : layout === "grid2",
            headingText: prevParsed && prevParsed.headingText ? prevParsed.headingText : `${name}./.`,
            note
          })
        : (note ? `dept:${deptSlug}|layout:${layout}|${note}` : `dept:${deptSlug}|layout:${layout}`);

      if (editingTeamIdx >= 0 && unitsDraft[editingTeamIdx]) {
        unitsDraft[editingTeamIdx] = {
          ...unitsDraft[editingTeamIdx],
          co_quan_cap_tren: parentCompany,
          don_vi_ban_hanh: name,
          ky_hieu_cong_van: deptCode,
          ky_hieu_co_ten_loai: deptCode,
          tham_quyen_ban_hanh: name,
          noi_nhan_mac_dinh: `- Như trên;\n- Lưu: ${deptCode}.`,
          ghi_chu: ghiChuVal
        };
        activeTeamId = unitsDraft[editingTeamIdx].ma_don_vi;
        setStatus("✅ Đã cập nhật Tổ trực thuộc. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      } else {
        const teamSlug = slugifyVietnamese(name) || Date.now().toString(36);
        let teamId = `team_${teamSlug}`;
        if (unitsDraft.some((u) => u.ma_don_vi === teamId)) {
          teamId = `team_${teamSlug}_${Date.now().toString(36).slice(-3)}`;
        }
        unitsDraft.push({
          khoi: "pcdt",
          cap: "team",
          ma_don_vi: teamId,
          co_quan_cap_tren: parentCompany,
          don_vi_ban_hanh: name,
          dia_danh: "Đồng Tháp",
          dau_phan_cach: "line",
          ky_hieu_cong_van: deptCode,
          ky_hieu_co_ten_loai: deptCode,
          tham_quyen_ban_hanh: name,
          chuc_vu_ky_mac_dinh: "TỔ TRƯỞNG",
          quyen_han_ky_hop_le: [],
          noi_nhan_mac_dinh: `- Như trên;\n- Lưu: ${deptCode}.`,
          ghi_chu: ghiChuVal
        });
        activeTeamId = teamId;
        setStatus("✅ Đã thêm Tổ trực thuộc! Hãy gán thành viên ngay phía dưới.");
      }
      markDirty();
      syncDraftToRuntime();
      resetTeamForm();
      renderTeamsList();
      updateOrgSidebarSub();
    };
    document.getElementById("btnSysCancelTeam").onclick = () => {
      resetTeamForm();
      renderTeamsList();
    };

    document.getElementById("sysTmRoleInput").oninput = () => {
      tmWordLabelTouched = false;
      autoFillShortTeamWordLabel(true);
      updateTeamMemberWordPreview();
    };
    document.getElementById("sysTmDeptSel").onchange = () => {
      tmWordLabelTouched = false;
      document.getElementById("sysTmDeptRoleInput").value = "";
      syncTeamMemberDeptRolesAndNames();
    };
    document.getElementById("sysTmDeptRoleInput").oninput = () => {
      tmWordLabelTouched = false;
      syncTeamMemberNameDropdown();
    };
    document.getElementById("sysTmWordLabelInput").oninput = () => {
      tmWordLabelTouched = true;
      updateTeamMemberWordPreview();
    };
    document.getElementById("sysTmMemberNameSel").onchange = (e) => {
      const mInp = document.getElementById("sysTmMemberManualName");
      const isMan = e.target.value === OPT_MANUAL;
      mInp.style.display = isMan ? "block" : "none";
      if (isMan) mInp.focus();
      updateTeamMemberWordPreview();
    };
    document.getElementById("sysTmMemberManualName").oninput = updateTeamMemberWordPreview;

    document.getElementById("btnSysSaveTeamMember").onclick = () => {
      if (!activeTeamId) return alert("Vui lòng chọn hoặc tạo 1 Tổ trực thuộc trước.");
      const teamRole = document.getElementById("sysTmRoleInput").value.trim() || "Thành viên";
      const deptSlug = document.getElementById("sysTmDeptSel").value || "";
      const honorific = document.getElementById("sysTmHonorificSel")?.value || "Ông";
      const deptRole = document.getElementById("sysTmDeptRoleInput").value.trim();
      const customWordRaw = document.getElementById("sysTmWordLabelInput").value.trim();
      const nameSel = document.getElementById("sysTmMemberNameSel");
      const manInp = document.getElementById("sysTmMemberManualName");
      const isMan = nameSel.value === OPT_MANUAL;
      const memName = isMan ? (manInp.value || "").trim() : (nameSel.value || "").trim();

      if (!customWordRaw && !deptRole) return alert("Vui lòng nhập Chức danh hoặc Đề mục in phía trên tên (VD: TP. QLĐT, TP. KỸ THUẬT, THIẾT LẬP).");
      if (!memName) return alert("Vui lòng chọn hoặc nhập Họ và tên thành viên.");

      const sources = PCDT.getTeamMemberSourceOptions ? PCDT.getTeamMemberSourceOptions() : [];
      const uObj = sources.find((u) => u.slug === deptSlug);
      const wordTitle = customWordRaw
        ? customWordRaw.replace(/\s*\/\s*/g, "\n").toUpperCase()
        : (PCDT.buildShortTeamSignTitle
            ? PCDT.buildShortTeamSignTitle(deptRole, deptSlug, uObj ? uObj.name : "", uObj ? uObj.code : "", teamRole)
            : deptRole.toUpperCase());

      if (PCDT.rememberTeamSignLabel) PCDT.rememberTeamSignLabel(wordTitle);
      if (deptRole && PCDT.rememberSignerTitle) PCDT.rememberSignerTitle(deptRole);

      const curSorted = getSortedTeamMembersDraft(activeTeamId);
      const existingMeta = editingTeamMemberIdx >= 0 && signersDraft[editingTeamMemberIdx] && PCDT.parseTeamMemberMeta
        ? PCDT.parseTeamMemberMeta(signersDraft[editingTeamMemberIdx].note)
        : null;
      const orderVal = existingMeta && existingMeta.order !== null ? existingMeta.order : curSorted.length;
      const metaNote = PCDT.buildTeamMemberMeta
        ? PCDT.buildTeamMemberMeta({ srcDept: deptSlug, srcRole: deptRole, order: orderVal, honorific })
        : `srcDept:${deptSlug}|srcRole:${deptRole}|ord:${orderVal}|sal:${honorific}`;

      // Nếu nhập tay tên mới -> tự bổ sung vào danh bạ Phòng hoặc Kế toán trưởng
      if (isMan && deptSlug) {
        if (deptSlug === "ktt") {
          const existsKtt = signersDraft.some((s) => s.group !== "team" && (PCDT.isKttSigner ? PCDT.isKttSigner(s) : false) && normCmp(s.name) === normCmp(memName));
          if (!existsKtt) {
            signersDraft.push({
              id: "sig_" + Date.now().toString(36) + "_ktt",
              group: "approver",
              khoi: "ktt",
              deptCode: "",
              title: "KẾ TOÁN TRƯỞNG",
              approvalTitle: deptRole || "Kế toán trưởng",
              name: memName,
              note: "",
              label: `KẾ TOÁN TRƯỞNG — ${memName}`
            });
          }
        } else {
          const existsInDept = signersDraft.some(
            (s) => s.group === "dept" && s.deptCode === deptSlug && normCmp(s.name) === normCmp(memName)
          );
          if (!existsInDept) {
            const rEff = deptRole || "Thành viên";
            const deptIssuing = PCDT.inferIssuingTitleFromRole ? PCDT.inferIssuingTitleFromRole("unit", rEff) : rEff.toUpperCase();
            signersDraft.push({
              id: "sig_" + Date.now().toString(36) + "_d",
              group: "dept",
              khoi: "pcdt",
              deptCode: deptSlug,
              title: deptIssuing,
              approvalTitle: rEff,
              name: memName,
              note: uObj ? uObj.name : "",
              label: `${deptIssuing.replace(/\n/g, " / ")} — ${memName}`
            });
          }
        }
      }

      const label = `${wordTitle.replace(/\r?\n/g, " / ")} — ${memName}`;
      if (editingTeamMemberIdx >= 0 && signersDraft[editingTeamMemberIdx]) {
        signersDraft[editingTeamMemberIdx] = {
          ...signersDraft[editingTeamMemberIdx],
          group: "team",
          khoi: "pcdt",
          deptCode: activeTeamId,
          title: wordTitle,
          approvalTitle: teamRole,
          name: memName,
          note: metaNote,
          label
        };
        setStatus("✅ Đã cập nhật thành viên Tổ. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      } else {
        signersDraft.push({
          id: "sig_tm_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 5),
          group: "team",
          khoi: "pcdt",
          deptCode: activeTeamId,
          title: wordTitle,
          approvalTitle: teamRole,
          name: memName,
          note: metaNote,
          label
        });
        setStatus("✅ Đã gán thành viên vào Tổ (dùng ▲/▼ để sắp vị trí ký). Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      }
      markDirty();
      syncDraftToRuntime();
      populateTeamWordLabelDatalist();
      resetTeamMemberForm();
      renderTeamsList();
    };
    document.getElementById("btnSysCancelTeamMember").onclick = () => {
      resetTeamMemberForm();
      renderTeamMembersList();
    };

    // Tab 3: Danh bạ người ký (lọc trực tiếp theo Nhóm / Phòng ban + Kế toán trưởng)
    document.getElementById("sysSigOrgGroup").onchange = updateSigOrgVisibilityAndPreview;
    document.getElementById("sysSigUnitSel").onchange = renderSysSignersList;
    document.getElementById("sysSigRoleInput").oninput = updateSigIssuingPreview;

    document.getElementById("btnSysSaveSigner").onclick = () => {
      const orgGrp = document.getElementById("sysSigOrgGroup").value || "bgd";
      const deptCode = orgGrp === "unit" ? (document.getElementById("sysSigUnitSel").value || "") : "";
      const roleTitle = document.getElementById("sysSigRoleInput").value.trim();
      const name = document.getElementById("sysSigName").value.trim();
      if (!roleTitle) return alert("Vui lòng nhập Chức danh (VD: Giám đốc, Phó Giám đốc, Kế toán trưởng, Trưởng phòng...).");

      const issuingTitle = PCDT.inferIssuingTitleFromRole
        ? PCDT.inferIssuingTitleFromRole(orgGrp, roleTitle)
        : roleTitle.toUpperCase();
      if (PCDT.rememberSignerTitle) PCDT.rememberSignerTitle(roleTitle);

      const group = orgGrp === "unit" ? "dept" : "approver";
      const khoi = orgGrp === "bgd" || orgGrp === "unit" ? "pcdt" : orgGrp;
      const single = issuingTitle.replace(/\n/g, " / ");
      const label = name ? `${single} — ${name}` : single;

      if (editingSysSignerIdx >= 0 && signersDraft[editingSysSignerIdx]) {
        signersDraft[editingSysSignerIdx] = {
          ...signersDraft[editingSysSignerIdx],
          group,
          khoi,
          deptCode,
          title: issuingTitle,
          approvalTitle: roleTitle,
          name,
          label
        };
        setStatus("✅ Đã cập nhật danh bạ người ký. Bấm 'Lưu cài đặt' để ghi xuống config/danh-ba-nguoi-ky.csv.");
      } else {
        signersDraft.push({
          id: "sig_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 5),
          group,
          khoi,
          deptCode,
          title: issuingTitle,
          approvalTitle: roleTitle,
          name,
          note: "",
          label
        });
        setStatus("✅ Đã thêm vào danh bạ & lưu gợi ý chức danh. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      }
      markDirty();
      syncDraftToRuntime();
      populateSigRoleDatalist();
      resetSysSignerForm();
      renderSysSignersList();
    };
    document.getElementById("btnSysCancelSigner").onclick = () => {
      resetSysSignerForm();
      renderSysSignersList();
    };

    // Tab 4: AI events
    document.getElementById("sysAiProvider").onchange = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("sysApiKey").oninput = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("sysOllamaUrl").oninput = markDirty;
    document.getElementById("sysOllamaModel").onchange = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("btnToggleKeyVis").onclick = () => {
      const inp = document.getElementById("sysApiKey");
      const btn = document.getElementById("btnToggleKeyVis");
      const show = inp.type === "password";
      inp.type = show ? "text" : "password";
      btn.textContent = show ? "🙈 Ẩn" : "👁️ Hiện";
    };
    document.getElementById("btnSysFetchOllama").onclick = handleFetchOllamaModels;

    // Tab 5: Rules + Dictionaries + Ignore events
    document.getElementById("sysRulesTextarea").oninput = () => { updateRulesMetaLabel(); markDirty(); };
    document.getElementById("btnSysLoadRulesFile").onclick = () => document.getElementById("sysRulesFileInput").click();
    document.getElementById("sysRulesFileInput").onchange = (ev) => {
      const f = ev.target.files?.[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = (e) => {
        document.getElementById("sysRulesTextarea").value = (e.target.result || "").replace(/^\uFEFF/, "").trim();
        updateRulesMetaLabel();
        markDirty();
        setStatus(`📥 Đã nạp nội dung từ "${f.name}". Bấm 'Lưu cài đặt' để áp dụng.`);
        ev.target.value = "";
      };
      reader.readAsText(f, "utf-8");
    };
    document.getElementById("btnSysReloadServerRules").onclick = async () => {
      const res = await PCDT.loadInternalRulesFromServer(true);
      document.getElementById("sysRulesTextarea").value = res.text || "";
      updateRulesMetaLabel();
      setStatus(res.loaded ? "🔄 Đã đọc lại từ config/quy-dinh-noi-bo.txt!" : "⚠️ Không đọc được file config/quy-dinh-noi-bo.txt.", !res.loaded);
    };
    document.getElementById("btnSysExportRules").onclick = () => {
      const txt = document.getElementById("sysRulesTextarea").value || "";
      const blob = new Blob(["\uFEFF" + txt], { type: "text/plain;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "quy-dinh-noi-bo.txt";
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setStatus("📤 Đã xuất tệp quy-dinh-noi-bo.txt!");
    };
    document.getElementById("btnSysClearRules").onclick = async () => {
      const ok = await confirmDelete("toàn bộ nội dung Quy định nội bộ");
      if (!ok) return;
      document.getElementById("sysRulesTextarea").value = "";
      updateRulesMetaLabel();
      markDirty();
      setStatus("Đã xóa nội dung trong ô soạn thảo. Bấm 'Lưu cài đặt' để áp dụng.");
    };

    document.getElementById("btnSysAddTudung").onclick = () => {
      const inp = document.getElementById("sysTudungInput");
      if (PCDT.addCustomDictWord(inp.value)) {
        inp.value = "";
        renderDictionariesAndIgnore();
        setStatus("✅ Đã thêm từ vào Từ điển Từ Đúng (tudung).");
      } else {
        alert("Vui lòng nhập từ hợp lệ (hoặc từ đã tồn tại).");
      }
    };
    document.getElementById("btnSysAddTusai").onclick = () => {
      const wIn = document.getElementById("sysTusaiWrong");
      const rIn = document.getElementById("sysTusaiRight");
      if (PCDT.addCustomWrongPair(wIn.value, rIn.value)) {
        wIn.value = "";
        rIn.value = "";
        renderDictionariesAndIgnore();
        setStatus("✅ Đã thêm cặp vào Từ điển Từ Sai cố định (tusai).");
      } else {
        alert("Vui lòng nhập đủ Từ sai và Từ chuẩn (khác nhau).");
      }
    };
    document.getElementById("btnSysExportIgnore").onclick = PCDT.exportGlobalIgnoreTxt;
    document.getElementById("btnSysImportIgnore").onclick = () => document.getElementById("sysImportIgnoreInput").click();
    document.getElementById("sysImportIgnoreInput").onchange = (ev) => {
      PCDT.handleImportGlobalIgnoreTxt(ev);
      setTimeout(renderDictionariesAndIgnore, 150);
    };

    // Footer & Chặn lỡ bấm ESC / Đóng khi chưa lưu
    document.getElementById("btnSysSave").onclick = saveAllSystemSettings;
    document.getElementById("btnSysClose").onclick = requestCloseDialog;
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        e.preventDefault();
        if (activeModalResolve) {
          closeSysModal("stay");
        } else {
          requestCloseDialog();
        }
      }
    });
    window.addEventListener("beforeunload", (e) => {
      if (isDirty) {
        e.preventDefault();
        e.returnValue = "";
      }
    });
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(initSystemSettings);
  } else {
    window.addEventListener("DOMContentLoaded", initSystemSettings);
  }
})();
