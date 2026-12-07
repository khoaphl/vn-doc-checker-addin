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
  let userRolesDraft = [];
  let editingUserRoleIdx = -1;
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
    const choice = await openSysModal({
      title: isDirty ? "⚠️ Bạn có thay đổi chưa lưu" : "Đóng Cài đặt Hệ thống",
      message: isDirty
        ? "Các thay đổi về phân cấp, phòng ban, tổ trực thuộc, danh bạ hoặc quy định chưa được lưu xuống file cấu hình.\nBạn muốn xử lý thế nào trước khi thoát?"
        : "Bạn có chắc chắn muốn đóng cửa sổ Cài đặt Hệ thống?",
      buttons: isDirty
        ? [
            { label: "↩️ Ở lại chỉnh tiếp", value: "stay", className: "btn" },
            { label: "🚪 Thoát không lưu", value: "discard", className: "btn btn-danger" },
            { label: "💾 Lưu & Thoát", value: "save", className: "btn btn-primary" }
          ]
        : [
            { label: "↩️ Ở lại", value: "stay", className: "btn" },
            { label: "🚪 Đóng cửa sổ", value: "discard", className: "btn btn-primary" }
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
      populateSigRoleSelect();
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
      try {
        Office.context.ui.messageParent(str);
        return true;
      } catch (_e) {}
    }
    if (obj && obj.type === "CLOSE_DIALOG") {
      try { window.close(); } catch (_e) {}
    }
    return false;
  }

  function toggleSysFullscreen() {
    if (!sendToParent({ type: "TOGGLE_FULLSCREEN" })) {
      try {
        if (!document.fullscreenElement && document.documentElement.requestFullscreen) {
          document.documentElement.requestFullscreen();
        } else if (document.fullscreenElement && document.exitFullscreen) {
          document.exitFullscreen();
        }
      } catch (_e) {}
    }
  }

  // =========================================================================
  // TAB 1: HỒ SƠ NGƯỜI DÙNG MẶC ĐỊNH (1 DÒNG TÊN + VIẾT TẮT, HÀNG CHỨC VỤ) & GIAO DIỆN
  // =========================================================================
  function getDeclaredRolesForUserRow(orgGroup, level, unitId, nodeIdHint = "") {
    const cleanGroup = orgGroup === "team" ? "pcdt" : (orgGroup || "pcdt");
    const tree = PCDT.getOrgTree ? PCDT.getOrgTree(cleanGroup) : [];
    const slug = String(unitId || "").replace(/^dept_/i, "").replace(/^node_[a-z]+_/i, "").toLowerCase();
    const isAgency = (n) => PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(n.unitType) : (n.unitType === "agency" || n.unitType === "company" || n.unitType === "tct");
    let node = nodeIdHint ? tree.find((n) => n.id === nodeIdHint) : null;
    if (!node && cleanGroup === "pcdt" && level === "company" && (!slug || slug === "bgd" || slug === "pcdt_company")) {
      node = tree.find((n) => isExecutiveBoardNode(n)) || tree.find((n) => n.unitType === "company" || n.unitType === "agency");
    }
    if (!node) {
      node = tree.find((n) =>
        n.id === unitId ||
        n.catalogUnitId === unitId ||
        n.catalogUnitId === `dept_${slug}` ||
        n.id === `node_${cleanGroup}_${unitId}` ||
        n.id === `node_${cleanGroup}_dept_${slug}` ||
        n.id === `node_${cleanGroup}_${slug}`
      );
    }
    if (!node) {
      node = tree.find((n) => isExecutiveBoardNode(n)) || tree.filter(isAgency).pop() || tree[0] || null;
    }
    const list = node && PCDT.getRolesForUnit ? PCDT.getRolesForUnit(node.id).slice() : [];
    if (cleanGroup === "pcdt" && level === "company" && node && !isExecutiveBoardNode(node)) {
      const execNode = tree.find(isExecutiveBoardNode);
      const bgdRoles = execNode && PCDT.getRolesForUnit ? PCDT.getRolesForUnit(execNode.id) : [];
      bgdRoles.forEach((r) => { if (!list.includes(r)) list.push(r); });
    }
    if (cleanGroup !== "pcdt" && list.length === 0) {
      signersDraft.forEach((s) => {
        if (s.khoi === cleanGroup && s.approvalTitle && !list.includes(s.approvalTitle)) {
          list.push(s.approvalTitle);
        }
      });
    }
    if (list.length > 0) return list;
    if (level === "team") return ["Tổ trưởng", "Tổ phó", "Thành viên", "Thư ký"];
    if (cleanGroup === "doan") return ["Bí thư Đoàn Thanh niên", "Phó Bí thư Đoàn Thanh niên", "Ủy viên BCH Đoàn", "Bí thư Chi đoàn"];
    if (cleanGroup === "congdoan") return ["Chủ tịch Công đoàn", "Phó Chủ tịch Công đoàn", "Ủy viên BCH Công đoàn", "Tổ trưởng Công đoàn"];
    if (cleanGroup === "dang") return ["Bí thư Đảng ủy", "Phó Bí thư Đảng ủy", "Đảng ủy viên", "Bí thư Chi bộ", "Phó Bí thư Chi bộ"];
    return ["Chuyên viên", "Trưởng phòng", "Phó Trưởng phòng"];
  }

  function getUnitOptionsForUserRow(orgGroup) {
    const cleanGroup = orgGroup === "team" ? "pcdt" : (orgGroup || "pcdt");
    const ordered = getOrderedOrgTreeNodesForSigners(cleanGroup);
    const tree = ordered.map((x) => x.node);
    const byId = new Map(tree.map((x) => [x.id, x]));
    const out = [];
    const seen = new Set();
    const isAgency = (n) => PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(n.unitType) : (n.unitType === "agency" || n.unitType === "company" || n.unitType === "tct");

    const pushOpt = (id, nodeId, level, label) => {
      const cleanId = String(id || "").trim();
      if (!cleanId || seen.has(cleanId)) return;
      seen.add(cleanId);
      out.push({ id: cleanId, nodeId, level, label: String(label || "").replace(/^⭐\s*/, "") });
    };

    ordered.forEach(({ node: n }) => {
      // Ở khối Chuyên môn (pcdt), bỏ qua Tổng công ty cấp trên; ở Đảng / Công đoàn / Đoàn giữ cả cấp trên để người dùng có thể chọn nếu kiêm nhiệm
      if (cleanGroup === "pcdt" && (n.unitType === "tct" || (isAgency(n) && Number(n.levelNum) === 1 && /tổng\s*công\s*ty/i.test(n.name || "")))) return;
      if (cleanGroup === "pcdt" && isExecutiveBoardNode(n)) {
        pushOpt("pcdt_company", n.id, "company", `${n.name}${n.code ? ` (/${n.code})` : ""}`);
        return;
      }
      const rawId = n.catalogUnitId || n.id.replace(`node_${cleanGroup}_`, "");
      const isTeam = PCDT.isCompanyTeamNode ? PCDT.isCompanyTeamNode(n) : n.unitType === "team";
      const lvl = cleanGroup === "pcdt"
        ? (isAgency(n) ? "company" : isTeam ? "team" : n.unitType === "unit" ? "unit" : "dept")
        : (isAgency(n) ? "company" : "branch");
      const parentNode = n.parentId ? byId.get(n.parentId) : null;
      // Chỉ gắn tên cha cho Tổ thuộc Điện lực/Xí nghiệp (tránh trùng "Tổ Tổng hợp"), bỏ tiền tố "→" ở Đảng / Công đoàn / Đoàn
      const prefix = cleanGroup === "pcdt" && n.unitType === "sub_unit" && parentNode && !isAgency(parentNode) && !isExecutiveBoardNode(parentNode)
        ? `${parentNode.name} → `
        : "";
      pushOpt(rawId, n.id, lvl, `${prefix}${n.name}${n.code ? ` (/${n.code})` : ""}`);
    });

    if (out.length === 0) {
      const lvlOpts = PCDT.getProfileDefinition ? (PCDT.getProfileDefinition(cleanGroup).levels || []) : [{ id: "company" }];
      lvlOpts.forEach((lv) => {
        (PCDT.getUnitOptionsForLevel ? PCDT.getUnitOptionsForLevel(cleanGroup, lv.id) : []).forEach((o) => {
          pushOpt(o.id, "", lv.id, o.label);
        });
      });
    }
    return out;
  }

  function populateUserNameDatalist() {
    const dl = document.getElementById("sysUserNameDatalist");
    if (!dl) return;
    const seen = new Set();
    const names = [];
    signersDraft.forEach((s) => {
      const n = String(s.name || "").trim();
      if (n && !seen.has(normCmp(n))) {
        seen.add(normCmp(n));
        names.push(n);
      }
    });
    dl.innerHTML = names.map((n) => `<option value="${esc(n)}"></option>`).join("");
  }

  function updatePrimaryRolePreview() {
    const pri = userRolesDraft.find((r) => r.isPrimary) || userRolesDraft[0];
    const pid = pri ? (pri.orgGroup === "team" ? "pcdt" : pri.profileId || pri.orgGroup) : "pcdt";
    const lvl = pri ? (pri.orgGroup === "team" ? "team" : pri.level || "company") : "company";
    const uid = pri ? pri.unitId : "vp";
    const info = PCDT.resolveIssuingInfo(pid, lvl, uid);
    const agEl = document.getElementById("sysPreviewAgency");
    const cdEl = document.getElementById("sysPreviewCode");
    const svEl = document.getElementById("sysPreviewSaveLine");
    if (agEl) agEl.textContent = `${info.parentAgency ? info.parentAgency + " / " : ""}${info.agencyName}`;
    if (cdEl) cdEl.textContent = `Số: .../${info.codeSuffix || ""}`;
    if (svEl) {
      const abbr = (document.getElementById("sysUserAbbr")?.value || "").trim();
      const deptCode = String(info.codeSuffix || "").split(/[-/]/).pop() || "ĐT";
      svEl.textContent = PCDT.formatArchiveSaveLine
        ? `${PCDT.formatArchiveSaveLine(deptCode, abbr, "6")} (hoặc ${PCDT.formatArchiveSaveLine(deptCode, abbr, "")})`
        : `- Lưu: VT, ${deptCode}${abbr ? " " + abbr : ""}.`;
    }
    const sbSub = document.getElementById("sbGeneralSub");
    if (sbSub) sbSub.textContent = pri ? `${pri.roleTitle || "Hồ sơ"} · /${info.codeSuffix || pid.toUpperCase()}` : "Người dùng & Theme";
  }

  function renderUserRolesRows() {
    const wrap = document.getElementById("sysUserRolesRows");
    const cnt = document.getElementById("sysUserRolesCount");
    if (!wrap) return;
    if (userRolesDraft.length === 0) {
      const defOpts = getUnitOptionsForUserRow("pcdt");
      const firstUnit = defOpts[0] ? defOpts[0].id : "vp";
      const firstRoles = getDeclaredRolesForUserRow("pcdt", "company", firstUnit);
      userRolesDraft = [
        PCDT.normalizeUserRoleEntry({
          orgGroup: "pcdt",
          profileId: "pcdt",
          level: "company",
          unitId: firstUnit,
          roleTitle: firstRoles[0] || "Chuyên viên",
          isPrimary: true
        })
      ];
    }
    if (!userRolesDraft.some((r) => r.isPrimary)) userRolesDraft[0].isPrimary = true;
    if (cnt) cnt.textContent = String(userRolesDraft.length);
    wrap.innerHTML = "";

    userRolesDraft.forEach((r, idx) => {
      const row = document.createElement("div");
      row.className = "ignore-item";
      row.style.cssText = "display:grid;grid-template-columns:150px 1fr 1fr auto auto;gap:6px;align-items:center;padding:6px 8px;";

      const grpSel = document.createElement("select");
      grpSel.innerHTML = [
        ["pcdt", "Chuyên môn"],
        ["dang", "Đảng"],
        ["congdoan", "Công đoàn"],
        ["doan", "Đoàn Thanh niên"]
      ].map(([v, l]) => `<option value="${v}">${l}</option>`).join("");
      grpSel.value = r.orgGroup === "team" ? "pcdt" : (r.orgGroup || "pcdt");
      if (r.orgGroup === "team") {
        r.orgGroup = "pcdt";
        r.profileId = "pcdt";
        r.level = "team";
      }

      const unitSel = document.createElement("select");
      const roleSel = document.createElement("select");

      const fillUnitsAndRoles = (keepUnit, keepRole) => {
        const uOpts = getUnitOptionsForUserRow(grpSel.value);
        unitSel.innerHTML = uOpts.map((o) => `<option value="${esc(o.id)}" data-lvl="${esc(o.level)}">${esc(o.label)}</option>`).join("");
        const matchedOpt = keepUnit
          ? uOpts.find((o) => o.id === keepUnit || o.nodeId === keepUnit || o.id === `dept_${String(keepUnit).replace(/^dept_/i, "")}`)
          : null;
        if (matchedOpt) unitSel.value = matchedOpt.id;
        else if (uOpts[0]) unitSel.value = uOpts[0].id;
        const chosenOpt = uOpts.find((o) => o.id === unitSel.value) || uOpts[0] || { level: "company", id: "", nodeId: "" };
        r.level = chosenOpt.level;
        r.unitId = chosenOpt.id;

        const declared = getDeclaredRolesForUserRow(grpSel.value, r.level, r.unitId, chosenOpt.nodeId || "");
        roleSel.innerHTML = declared.map((t) => `<option value="${esc(t)}">${esc(t)}</option>`).join("");
        const matchedRole = keepRole ? declared.find((x) => normCmp(x) === normCmp(keepRole)) : null;
        roleSel.value = matchedRole || declared[0] || "";
        r.roleTitle = roleSel.value;
      };
      fillUnitsAndRoles(r.unitId, r.roleTitle);

      grpSel.onchange = () => {
        r.orgGroup = grpSel.value;
        r.profileId = grpSel.value === "team" ? "pcdt" : grpSel.value;
        fillUnitsAndRoles("", "");
        markDirty();
        updatePrimaryRolePreview();
      };
      unitSel.onchange = () => {
        fillUnitsAndRoles(unitSel.value, "");
        markDirty();
        updatePrimaryRolePreview();
      };
      roleSel.onchange = () => {
        r.roleTitle = roleSel.value;
        markDirty();
        updatePrimaryRolePreview();
      };

      const priBtn = document.createElement("button");
      priBtn.type = "button";
      priBtn.className = r.isPrimary ? "btn btn-primary btn-sm" : "btn btn-sm";
      priBtn.textContent = r.isPrimary ? "⭐ Mặc định" : "☆ Đặt mặc định";
      priBtn.onclick = () => {
        userRolesDraft = userRolesDraft.map((x, i) => ({ ...x, isPrimary: i === idx }));
        markDirty();
        renderUserRolesRows();
        updatePrimaryRolePreview();
      };

      const delBtn = document.createElement("button");
      delBtn.type = "button";
      delBtn.className = "btn btn-danger btn-sm";
      delBtn.textContent = "✕";
      delBtn.disabled = userRolesDraft.length <= 1;
      delBtn.onclick = async () => {
        if (userRolesDraft.length <= 1) return;
        if (!(await confirmDelete(`chức vụ "${r.roleTitle || r.orgGroup}"`))) return;
        userRolesDraft.splice(idx, 1);
        if (!userRolesDraft.some((x) => x.isPrimary)) userRolesDraft[0].isPrimary = true;
        markDirty();
        renderUserRolesRows();
        updatePrimaryRolePreview();
      };

      row.appendChild(grpSel);
      row.appendChild(unitSel);
      row.appendChild(roleSel);
      row.appendChild(priBtn);
      row.appendChild(delBtn);
      wrap.appendChild(row);
    });
    updatePrimaryRolePreview();
  }

  function renderThemePickerUI() {
    const cfg = PCDT.getUiThemeSettings ? PCDT.getUiThemeSettings() : { theme: "classic", density: "compact" };
    document.querySelectorAll(".sys-theme-card").forEach((btn) => {
      const active = btn.getAttribute("data-theme-val") === cfg.theme;
      btn.style.borderColor = active ? "var(--ui-primary, #1d5bd6)" : "";
      btn.style.background = active ? "var(--ui-primary-soft, #eff6ff)" : "";
    });
    const dSel = document.getElementById("sysDensitySel");
    if (dSel) dSel.value = cfg.density;
    const sub = document.getElementById("sbThemeSub");
    if (sub) {
      const tLbl = { classic: "EVN Classic", teal: "Flat Teal", warm: "Paper Warm", dark: "Dark Slate" }[cfg.theme] || "EVN Classic";
      const dLbl = cfg.density === "comfortable" ? "Thoáng rộng" : "Gọn gàng";
      sub.textContent = `${tLbl} · ${dLbl}`;
    }
  }

  function loadGeneralSection() {
    const prof = PCDT.getUserDeptProfile();
    document.getElementById("sysUserName").value = prof.userName || "";
    const abbrEl = document.getElementById("sysUserAbbr");
    if (abbrEl) abbrEl.value = prof.userAbbr || "";
    userRolesDraft = (prof.userRoles || []).map((r) => (PCDT.normalizeUserRoleEntry ? PCDT.normalizeUserRoleEntry(r) : { ...r }));
    populateUserNameDatalist();
    renderUserRolesRows();
    renderThemePickerUI();
  }

  // =========================================================================
  // TAB 2: CÂY ĐƠN VỊ 3 BƯỚC + CHỨC DANH THEO ĐƠN VỊ + CÁC TỔ TRỰC THUỘC
  // =========================================================================
  let selectedOrgNodeId = "";
  let editingOrgNodeId = "";
  let addingParentNodeId = "";

  function populateSysNodeKindOptions(khoi) {
    const kindEl = document.getElementById("sysNodeKind");
    if (!kindEl || !PCDT.ORG_UNIT_KINDS) return;
    const k = String(khoi || "pcdt").toLowerCase();
    kindEl.innerHTML = "";
    Object.entries(PCDT.ORG_UNIT_KINDS).forEach(([key, meta]) => {
      if (!Array.isArray(meta.khois) || !meta.khois.includes(k)) return;
      const opt = document.createElement("option");
      opt.value = key;
      opt.textContent = meta.label;
      kindEl.appendChild(opt);
    });
  }

  function openOrgNodeForm({ parentId = "", node = null }) {
    editingOrgNodeId = node ? node.id : "";
    addingParentNodeId = parentId || (node ? node.parentId : "");
    const form = document.getElementById("sysOrgNodeForm");
    if (!form) return;
    form.style.display = "block";
    document.getElementById("sysOrgNodeFormTitle").textContent = node
      ? `Sửa đơn vị: ${node.name}`
      : (addingParentNodeId ? "Thêm đơn vị trực thuộc (con)" : "Thêm đơn vị gốc");
    populateSysNodeKindOptions(activeOrgTab);
    const parentNode = addingParentNodeId ? (PCDT.getOrgTree ? PCDT.getOrgTree(activeOrgTab) : []).find((n) => n.id === addingParentNodeId) : null;
    const initKind = node
      ? (PCDT.inferUnitKind ? PCDT.inferUnitKind(node) : (node.unitKind || "dept"))
      : (PCDT.suggestChildUnitKind ? PCDT.suggestChildUnitKind(parentNode, activeOrgTab) : "dept");
    const kindEl = document.getElementById("sysNodeKind");
    if (kindEl) kindEl.value = initKind;
    const shortVal = node
      ? (node.shortName || (PCDT.extractUnitShortName ? PCDT.extractUnitShortName(initKind, node.name || "") : (node.name || "")))
      : "";
    document.getElementById("sysNodeName").value = shortVal;
    document.getElementById("sysNodeCode").value = node ? (node.code || "") : "";
    document.getElementById("sysNodeName").focus();
  }

  function closeOrgNodeForm() {
    editingOrgNodeId = "";
    addingParentNodeId = "";
    const form = document.getElementById("sysOrgNodeForm");
    if (form) form.style.display = "none";
  }

  function renderOrgTree() {
    const wrap = document.getElementById("sysOrgTreeWrap");
    if (!wrap) return;
    const nodes = PCDT.getOrgTree ? PCDT.getOrgTree(activeOrgTab) : [];
    wrap.innerHTML = "";
    if (nodes.length === 0) {
      wrap.innerHTML = '<div class="hint">Chưa có đơn vị nào cho khối này. Bấm <strong>+ Thêm đơn vị gốc</strong> ở trên để bắt đầu.</div>';
      selectedOrgNodeId = "";
      renderUnitRolesPanel();
      return;
    }
    if (!nodes.some((n) => n.id === selectedOrgNodeId)) {
      selectedOrgNodeId = nodes[0].id;
    }

    const byParent = new Map();
    const idSet = new Set(nodes.map((n) => n.id));
    nodes.forEach((n) => {
      const pid = n.parentId && idSet.has(n.parentId) ? n.parentId : "__root__";
      if (!byParent.has(pid)) byParent.set(pid, []);
      byParent.get(pid).push(n);
    });

    const byId = new Map(nodes.map((n) => [n.id, n]));
    const renderLevel = (pid, depth) => {
      const children = (byParent.get(pid) || []).slice().sort((a, b) => (a.order || 0) - (b.order || 0));
      children.forEach((n, idx) => {
        const isLast = idx === children.length - 1;
        const row = document.createElement("div");
        const isSel = n.id === selectedOrgNodeId;
        const indentBorder = depth > 0 ? "border-left:3px solid #93c5fd;" : "";
        row.style.cssText = `display:flex;align-items:center;justify-content:space-between;gap:6px;padding:6px 8px;margin-bottom:4px;border-radius:6px;cursor:pointer;margin-left:${depth * 18}px;border:1px solid ${isSel ? "#0F6CBD" : "#e2e8f0"};${indentBorder}background:${isSel ? "#EBF3FC" : "#fff"};`;
        const rolesCnt = PCDT.getRolesForUnit ? PCDT.getRolesForUnit(n.id).length : 0;
        const isAgency = PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(n.unitType) : (n.unitType === "agency" || n.unitType === "company" || n.unitType === "tct");
        const typeIcon = isAgency ? "🏛️" : (PCDT.isCompanyTeamNode && PCDT.isCompanyTeamNode(n)) ? "👥" : n.unitType === "unit" ? "🏭" : n.unitType === "sub_unit" ? "🔹" : "🏢";
        const parentNode = n.parentId ? byId.get(n.parentId) : null;
        const branchPrefix = depth > 0 ? `<span style="color:#64748b;font-family:Consolas,monospace;margin-right:3px;">${isLast ? "└─" : "├─"}</span>` : "";
        const parentBadge = parentNode ? `<span style="margin-left:6px;color:#0F6CBD;font-weight:600;">↳ Con của: ${esc(parentNode.name)}</span>` : "";
        row.innerHTML = `<div style="min-width:0;flex:1;"><span style="font-weight:700;font-size:12px;">${branchPrefix}${typeIcon} ${esc(n.name)}</span>${n.code ? ` <span style="font-size:10.5px;color:#0F6CBD;font-weight:700;">(${esc(n.code)})</span>` : ""}<div style="font-size:10.5px;color:#64748b;">${rolesCnt} chức danh${parentBadge}</div></div>`;
        row.onclick = (e) => {
          if (e.target.closest("button")) return;
          selectedOrgNodeId = n.id;
          renderOrgTree();
          renderUnitRolesPanel();
        };

        const btns = document.createElement("div");
        btns.style.cssText = "display:flex;gap:3px;flex-shrink:0;";
        const addBtn = document.createElement("button");
        addBtn.type = "button";
        addBtn.className = "btn btn-sm";
        addBtn.textContent = "+ Con";
        addBtn.title = "Thêm đơn vị trực thuộc ngay dưới đơn vị này";
        addBtn.onclick = () => openOrgNodeForm({ parentId: n.id });

        const copyBtn = document.createElement("button");
        copyBtn.type = "button";
        copyBtn.className = "btn btn-sm";
        copyBtn.textContent = "📋";
        copyBtn.title = "Sao chép đơn vị này kèm toàn bộ đơn vị con & chức danh";
        copyBtn.onclick = async () => {
          if (!PCDT.cloneOrgSubtree) return;
          const res = PCDT.cloneOrgSubtree(n.id);
          if (!res || !res.rootNode) return;
          selectedOrgNodeId = res.rootNode.id;
          markDirty();
          renderOrgTree();
          renderUserRolesRows();
          populateSigUnitSelect();
          populateSigRoleSelect();
          updateOrgSidebarSub();
          if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
          openOrgNodeForm({ node: res.rootNode });
          setStatus(`📋 Đã sao chép "${n.name}" (${res.clonedCount} đơn vị & toàn bộ chức danh). Hãy sửa tên/ký hiệu mới rồi bấm Lưu đơn vị.`);
        };

        const edBtn = document.createElement("button");
        edBtn.type = "button";
        edBtn.className = "btn btn-sm";
        edBtn.textContent = "✏️";
        edBtn.title = "Sửa tên / ký hiệu / loại đơn vị";
        edBtn.onclick = () => openOrgNodeForm({ node: n });

        const delBtn = document.createElement("button");
        delBtn.type = "button";
        delBtn.className = "btn btn-danger btn-sm";
        delBtn.textContent = "🗑️";
        delBtn.title = "Xóa đơn vị này";
        delBtn.onclick = async () => {
          if (!(await confirmDelete(`đơn vị "${n.name}" và các đơn vị con (nếu có)`))) return;
          const all = PCDT.getOrgTree ? PCDT.getOrgTree() : [];
          const removeSet = new Set([n.id]);
          let added = true;
          while (added) {
            added = false;
            all.forEach((x) => {
              if (x.parentId && removeSet.has(x.parentId) && !removeSet.has(x.id)) {
                removeSet.add(x.id);
                added = true;
              }
            });
          }
          PCDT.saveOrgTree(all.filter((x) => !removeSet.has(x.id)));
          markDirty();
          renderOrgTree();
          updateOrgSidebarSub();
          if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
        };
        btns.appendChild(addBtn);
        btns.appendChild(copyBtn);
        btns.appendChild(edBtn);
        btns.appendChild(delBtn);
        row.appendChild(btns);
        wrap.appendChild(row);
        renderLevel(n.id, depth + 1);
      });
    };
    renderLevel("__root__", 0);
    renderUnitRolesPanel();
  }

  function renderUnitRolesPanel() {
    const titleEl = document.getElementById("sysSelectedUnitTitle");
    const listEl = document.getElementById("sysUnitRolesList");
    if (!listEl) return;
    const nodes = PCDT.getOrgTree ? PCDT.getOrgTree(activeOrgTab) : [];
    const node = nodes.find((n) => n.id === selectedOrgNodeId);
    if (!node) {
      if (titleEl) titleEl.textContent = "2. Chức danh thuộc đơn vị (chọn đơn vị bên trái)";
      listEl.innerHTML = '<div class="hint">Chưa chọn đơn vị nào.</div>';
      return;
    }
    if (titleEl) titleEl.textContent = `2. Chức danh tại: ${node.name} (sửa trực tiếp & bấm Cập nhật)`;
    const roles = PCDT.getRolesForUnit ? PCDT.getRolesForUnit(node.id) : [];
    listEl.innerHTML = "";
    if (roles.length === 0) {
      listEl.innerHTML = '<div class="hint">Đơn vị này chưa có chức danh nào. Nhập tên chức danh ở trên hoặc bấm "Gợi ý chuẩn".</div>';
      return;
    }
    roles.forEach((roleTitle, rIdx) => {
      const row = document.createElement("div");
      row.className = "ignore-item";
      row.style.cssText = "display:flex;align-items:center;gap:6px;padding:4px 6px;";
      const inp = document.createElement("input");
      inp.type = "text";
      inp.className = "sys-unit-role-input";
      inp.dataset.origRole = roleTitle;
      inp.dataset.roleIdx = String(rIdx);
      inp.value = roleTitle;
      inp.style.cssText = "flex:1;padding:5px 8px;border:1px solid #cbd5e1;border-radius:6px;font-weight:600;font-size:12.5px;";
      row.appendChild(inp);

      const del = document.createElement("button");
      del.type = "button";
      del.className = "btn btn-danger btn-sm";
      del.textContent = "🗑️";
      del.onclick = async () => {
        if (!(await confirmDelete(`chức danh "${roleTitle}" khỏi ${node.name}`))) return;
        PCDT.deleteRoleFromUnit(node.id, roleTitle);
        markDirty();
        renderOrgTree();
        renderUserRolesRows();
        populateSigRoleSelect();
        if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
      };
      row.appendChild(del);
      listEl.appendChild(row);
    });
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
    const colsSel = document.getElementById("sysTeamColsSel");
    if (colsSel) colsSel.value = "2";
    const lbChk = document.getElementById("sysTeamLeaderBottomChk");
    if (lbChk) lbChk.checked = true;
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
          const colsSel = document.getElementById("sysTeamColsSel");
          if (colsSel) colsSel.value = String(parsed.colsPerRow || 2);
          const lbChk = document.getElementById("sysTeamLeaderBottomChk");
          if (lbChk) lbChk.checked = typeof parsed.leaderAtBottom === "boolean" ? parsed.leaderAtBottom : true;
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

    const teamUnit = unitsDraft.find((u) => u.khoi === "pcdt" && u.cap === "team" && u.ma_don_vi === activeTeamId)
      || (PCDT.getOrgTree ? PCDT.getOrgTree("pcdt") : []).find((n) => PCDT.isCompanyTeamNode && PCDT.isCompanyTeamNode(n) && (n.catalogUnitId === activeTeamId || n.id.replace(/^node_pcdt_/, "") === activeTeamId));
    if (!teamUnit) {
      card.style.display = "none";
      return;
    }
    const teamName = teamUnit.don_vi_ban_hanh || teamUnit.name || activeTeamId;
    const teamNoteRaw = teamUnit.ghi_chu || teamUnit.note || "";
    card.style.display = "block";
    const parsed = parseTeamGhiChuLocal(teamNoteRaw, teamName);
    hdr.textContent = `Thành viên của: ${teamName}${parsed.note ? " — " + parsed.note : ""} (gán từ chức danh có sẵn tại Phòng/Ban · dùng ▲ / ▼ sắp vị trí)`;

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
    const nodes = PCDT.getOrgTree ? PCDT.getOrgTree() : [];
    const sub = document.getElementById("sbOrgSub");
    if (sub) sub.textContent = `4 khối · ${nodes.length} đơn vị`;
  }

  function switchOrgSubtab(orgKey) {
    activeOrgTab = (orgKey && orgKey !== "team") ? orgKey : "pcdt";
    document.querySelectorAll("#orgSubtabsBar .subtab-btn").forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-org") === activeOrgTab);
    });

    document.getElementById("orgHierarchyPane").style.display = "block";
    const teamsPane = document.getElementById("orgTeamsPane");
    if (teamsPane) teamsPane.style.display = "none";
    closeOrgNodeForm();
    renderOrgTree();
  }

  // =========================================================================
  // TAB 3: DANH BẠ NGƯỜI KÝ (ĐỒNG BỘ 100% VỚI CÂY ĐƠN VỊ & CHỨC DANH TAB 2)
  // =========================================================================
  function getSigNodeSlug(node) {
    if (!node) return "";
    return String(node.catalogUnitId || node.id || "")
      .replace(/^node_[a-z]+_/i, "")
      .replace(/^dept_/i, "")
      .toLowerCase();
  }

  function isExecutiveBoardNode(node) {
    return Boolean(
      node &&
      (node.id === "node_pcdt_bgd" || /ban\s*(giám\s*đốc|điều\s*hành)/i.test(String(node.name || "")))
    );
  }

  function getOrderedOrgTreeNodesForSigners(khoi) {
    const raw = (PCDT.getOrgTree ? PCDT.getOrgTree(khoi) : []).filter((n) => n.unitType !== "team");
    const byParent = new Map();
    const idSet = new Set(raw.map((n) => n.id));
    raw.forEach((n) => {
      const pid = n.parentId && idSet.has(n.parentId) ? n.parentId : "__root__";
      if (!byParent.has(pid)) byParent.set(pid, []);
      byParent.get(pid).push(n);
    });
    const out = [];
    const walk = (pid, depth) => {
      const kids = (byParent.get(pid) || []).slice().sort((a, b) => (a.order || 0) - (b.order || 0));
      kids.forEach((n) => {
        out.push({ node: n, depth });
        walk(n.id, depth + 1);
      });
    };
    walk("__root__", 0);
    return out;
  }

  function signerMatchesTreeNode(s, node) {
    if (!s || !node || s.group === "team") return false;
    if ((s.khoi || "pcdt") !== node.khoi) return false;
    if (isExecutiveBoardNode(node)) {
      return s.group === "approver" || s.deptCode === "bgd" || s.deptCode === node.id;
    }
    if (PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(node.unitType) : (node.unitType === "agency" || node.unitType === "company" || node.unitType === "tct")) {
      if (node.khoi === "pcdt") {
        // Cấp Công ty / TCT: nếu là node Công ty và không có node Ban điều hành riêng thì hiện approver, hoặc khớp trực tiếp node
        const hasExec = (PCDT.getOrgTree ? PCDT.getOrgTree("pcdt") : []).some(isExecutiveBoardNode);
        if (!hasExec && /công\s*ty/i.test(node.name || "")) return s.group === "approver";
        return s.deptCode === node.id || s.deptCode === getSigNodeSlug(node);
      }
      return s.group === "approver" || s.deptCode === node.id || s.deptCode === getSigNodeSlug(node);
    }
    const slug = getSigNodeSlug(node);
    const dc = String(s.deptCode || "").toLowerCase();
    return s.group === "dept" && (dc === slug || dc === String(node.catalogUnitId || "").toLowerCase() || dc === String(node.id || "").toLowerCase());
  }

  function findTreeNodeForSigner(s) {
    const khoi = s.khoi || "pcdt";
    const nodes = getOrderedOrgTreeNodesForSigners(khoi).map((x) => x.node);
    return nodes.find((n) => signerMatchesTreeNode(s, n)) || nodes[0] || null;
  }

  function populateSigUnitSelect(preferredNodeId = "") {
    const sel = document.getElementById("sysSigUnitSel");
    if (!sel) return;
    const khoi = document.getElementById("sysSigOrgGroup")?.value || "pcdt";
    const prev = preferredNodeId || sel.value;
    sel.innerHTML = "";
    const ordered = getOrderedOrgTreeNodesForSigners(khoi);
    ordered.forEach(({ node, depth }) => {
      const opt = document.createElement("option");
      opt.value = node.id;
      const prefix = depth > 0 ? `${"— ".repeat(depth)}` : "";
      const isAgency = PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(node.unitType) : (node.unitType === "agency" || node.unitType === "company" || node.unitType === "tct");
      const icon = isAgency ? "🏛️ " : node.unitType === "unit" ? "🏭 " : node.unitType === "sub_unit" ? "🔹 " : "🏢 ";
      opt.textContent = `${prefix}${icon}${node.name}${node.code ? ` (/${node.code})` : ""}`;
      sel.appendChild(opt);
    });
    if (prev && ordered.some((x) => x.node.id === prev)) {
      sel.value = prev;
    } else {
      const defExec = ordered.find((x) => isExecutiveBoardNode(x.node)) || ordered.find((x) => !(PCDT.isAgencyUnitType ? PCDT.isAgencyUnitType(x.node.unitType) : x.node.unitType === "agency")) || ordered[0];
      if (defExec) sel.value = defExec.node.id;
    }
  }

  function populateSigRoleSelect(preferredRole = "") {
    const sel = document.getElementById("sysSigRoleSel");
    if (!sel) return;
    const khoi = document.getElementById("sysSigOrgGroup")?.value || "pcdt";
    const nodeId = document.getElementById("sysSigUnitSel")?.value || "";
    const tree = PCDT.getOrgTree ? PCDT.getOrgTree(khoi) : [];
    const targetNode = tree.find((n) => n.id === nodeId) || tree[0] || null;
    let titles = targetNode && PCDT.getRolesForUnit ? PCDT.getRolesForUnit(targetNode.id) : [];
    if (titles.length === 0 && PCDT.getSavedSignerTitles) {
      titles = PCDT.getSavedSignerTitles(targetNode && isExecutiveBoardNode(targetNode) ? "bgd" : khoi);
    }
    if (preferredRole && !titles.some((t) => normCmp(t) === normCmp(preferredRole))) titles.unshift(preferredRole);
    sel.innerHTML = titles.map((t) => `<option value="${esc(t)}">${esc(t)}</option>`).join("");
    if (preferredRole) sel.value = preferredRole;
  }

  function updateSigOrgVisibilityAndPreview() {
    const khoi = document.getElementById("sysSigOrgGroup")?.value || "pcdt";
    const logoEl = document.getElementById("sysSigBlocLogo");
    if (logoEl && PCDT.getBlocLogoPath) logoEl.src = PCDT.getBlocLogoPath(khoi);
    const unitWrap = document.getElementById("sysSigUnitWrap");
    if (unitWrap) unitWrap.style.display = "block";
    populateSigUnitSelect();
    populateSigRoleSelect();
    updateSigIssuingPreview();
    renderSysSignersList();
  }

  function updateSigIssuingPreview() {
    const el = document.getElementById("sysSigIssuingPreview");
    if (!el) return;
    const khoi = document.getElementById("sysSigOrgGroup")?.value || "pcdt";
    const nodeId = document.getElementById("sysSigUnitSel")?.value || "";
    const node = (PCDT.getOrgTree ? PCDT.getOrgTree(khoi) : []).find((n) => n.id === nodeId);
    const orgGrp = isExecutiveBoardNode(node) ? "bgd" : khoi === "pcdt" ? "unit" : khoi;
    const rawRole = (document.getElementById("sysSigRoleSel")?.value || "").trim();
    if (!rawRole) {
      el.textContent = "Khi ký ban hành: —";
      return;
    }
    const inferred = PCDT.inferIssuingTitleFromRole ? PCDT.inferIssuingTitleFromRole(orgGrp, rawRole, node ? node.name : "") : rawRole.toUpperCase();
    el.textContent = `Khi ký ban hành: ${inferred.replace(/\n/g, " / ")}`;
  }

  function resetSysSignerForm() {
    editingSysSignerIdx = -1;
    populateSigRoleSelect();
    document.getElementById("sysSigName").value = "";
    document.getElementById("btnSysSaveSigner").textContent = "+ Thêm vào danh bạ";
    document.getElementById("btnSysCancelSigner").style.display = "none";
    updateSigIssuingPreview();
  }

  function renderSysSignersList() {
    const div = document.getElementById("sysSignersList");
    if (!div) return;
    const activeKhoi = document.getElementById("sysSigOrgGroup")?.value || "pcdt";
    const activeNodeId = document.getElementById("sysSigUnitSel")?.value || "";
    const tree = PCDT.getOrgTree ? PCDT.getOrgTree(activeKhoi) : [];
    const selectedNode = tree.find((n) => n.id === activeNodeId) || null;
    const normalWrap = document.getElementById("sysSigNormalWrap");
    const teamCard = document.getElementById("sysTeamMembersCard");
    const isTeamSelected = Boolean(selectedNode && PCDT.isCompanyTeamNode && PCDT.isCompanyTeamNode(selectedNode));

    if (isTeamSelected) {
      if (normalWrap) normalWrap.style.display = "none";
      activeTeamId = selectedNode.catalogUnitId || selectedNode.id.replace(/^node_pcdt_/, "");
      populateTeamMemberDeptSelect();
      syncTeamMemberDeptRolesAndNames();
      renderTeamMembersList();
      const filterBadge = document.getElementById("sysSignersFilterBadge");
      if (filterBadge) {
        const mCount = getSortedTeamMembersDraft(activeTeamId).length;
        filterBadge.textContent = `${selectedNode.name} (${mCount} thành viên)`;
      }
      return;
    }
    if (normalWrap) normalWrap.style.display = "block";
    if (teamCard) teamCard.style.display = "none";
    div.innerHTML = "";

    const nonTeam = signersDraft.filter((s) => s.group !== "team");
    const namedCount = nonTeam.filter((s) => String(s.name || "").trim()).length;
    const subEl = document.getElementById("sbSignersSub");
    if (subEl) subEl.textContent = `${namedCount}/${nonTeam.length} đã gán tên`;

    let rendered = 0;
    signersDraft.forEach((s, idx) => {
      if (s.group === "team") return;
      if (selectedNode) {
        if (!signerMatchesTreeNode(s, selectedNode)) return;
      } else if ((s.khoi || "pcdt") !== activeKhoi) {
        return;
      }
      rendered++;

      const badgeTxt = selectedNode ? (selectedNode.code || selectedNode.name) : activeKhoi.toUpperCase();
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
        const targetNode = findTreeNodeForSigner(s);
        document.getElementById("sysSigOrgGroup").value = s.khoi || "pcdt";
        populateSigUnitSelect(targetNode ? targetNode.id : "");
        document.getElementById("sysSigName").value = s.name || "";
        populateSigRoleSelect(s.approvalTitle || "");
        updateSigIssuingPreview();
        renderSysSignersList();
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
      filterBadge.textContent = `${selectedNode ? selectedNode.name : activeKhoi} (${rendered} mục)`;
    }

    if (rendered === 0) {
      div.innerHTML = '<div class="hint">Chưa có thành viên nào trong đơn vị đang chọn. Chọn Chức danh &amp; nhập Họ tên ở trên rồi bấm "+ Thêm vào danh bạ".</div>';
    }
  }

  // =========================================================================
  // TAB 4: ĐỘNG CƠ AI & API KEY (GEMINI / OPENAI-COMPAT / OLLAMA / OFFLINE)
  // =========================================================================
  function updateAiCardsVisibility() {
    const p = document.getElementById("sysAiProvider").value;
    document.getElementById("sysGeminiCard").style.display = p === "gemini" ? "block" : "none";
    document.getElementById("sysOpenAiCard").style.display = p === "openai_compat" ? "block" : "none";
    document.getElementById("sysOllamaCard").style.display = p === "ollama" ? "block" : "none";
    const sub = document.getElementById("sbAiSub");
    if (sub) {
      if (p === "ollama") sub.textContent = `Ollama: ${document.getElementById("sysOllamaModel").value || "local"}`;
      else if (p === "openai_compat") sub.textContent = `OpenAI: ${document.getElementById("sysOpenaiModel").value || "gateway"}`;
      else if (p === "offline") sub.textContent = "Chỉ Offline 3 lớp";
      else sub.textContent = (document.getElementById("sysApiKey").value || "").trim() ? `Gemini (${document.getElementById("sysGeminiModel").value || "2.5-flash"})` : "Gemini Online (Chưa có Key)";
    }
  }

  function loadAiSection() {
    const cfg = PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini", ollamaUrl: "http://127.0.0.1:11434", ollamaModel: "qwen3:4b" };
    document.getElementById("sysAiProvider").value = cfg.provider || "gemini";
    document.getElementById("sysApiKey").value = localStorage.getItem("gemini_api_key") || "";
    const gemSel = document.getElementById("sysGeminiModel");
    const gemVal = cfg.geminiModel || "gemini-2.5-flash";
    if (gemSel) {
      if (gemSel.tagName === "SELECT" && !Array.from(gemSel.options).some((o) => o.value === gemVal)) {
        const opt = document.createElement("option");
        opt.value = gemVal;
        opt.textContent = gemVal;
        gemSel.insertBefore(opt, gemSel.firstChild);
      }
      gemSel.value = gemVal;
    }
    document.getElementById("sysAiTemp").value = String(cfg.temperature !== undefined ? cfg.temperature : 0.2);
    document.getElementById("sysOpenaiUrl").value = cfg.openaiUrl || "https://api.openai.com/v1";
    document.getElementById("sysOpenaiKey").value = cfg.openaiKey || "";
    document.getElementById("sysOpenaiModel").value = cfg.openaiModel || "gpt-4o-mini";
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

  function isLocalOfflineServer() {
    const h = (window.location && window.location.hostname || "").toLowerCase();
    return h === "localhost" || h === "127.0.0.1" || h === "[::1]";
  }

  async function fetchModelsDirect(provider, gatewayUrl, apiKey) {
    if (provider === "gemini") {
      const resp = await fetch(`https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(apiKey)}`);
      const text = await resp.text();
      let data = {};
      try { data = JSON.parse(text); } catch (_e) {}
      if (!resp.ok) {
        throw new Error(data.error?.message || `HTTP ${resp.status}`);
      }
      return (Array.isArray(data.models) ? data.models : [])
        .filter((m) => !m.supportedGenerationMethods || m.supportedGenerationMethods.includes("generateContent"))
        .map((m) => String(m.name || "").replace(/^models\//, ""))
        .filter(Boolean);
    }
    if (provider === "openai_compat") {
      const base = (gatewayUrl || "https://api.openai.com/v1").replace(/\/+$/, "");
      const headers = {};
      if (apiKey) headers.Authorization = `Bearer ${apiKey}`;
      const resp = await fetch(`${base}/models`, { headers });
      const text = await resp.text();
      let data = {};
      try { data = JSON.parse(text); } catch (_e) {}
      if (!resp.ok) {
        throw new Error(data.error?.message || `HTTP ${resp.status}`);
      }
      return (Array.isArray(data.data) ? data.data : [])
        .map((m) => m.id || m.name)
        .filter(Boolean);
    }
    throw new Error("Không hỗ trợ tải danh sách mô hình trực tiếp cho nhà cung cấp này.");
  }

  async function fetchModelsViaProxy(provider, gatewayUrl, apiKey, datalistId, statusLabel) {
    let models = [];
    if (isLocalOfflineServer()) {
      const resp = await fetch("/api/ai/models", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ provider, gatewayUrl, apiKey })
      });
      if (resp.status === 404 || resp.status === 405) {
        models = await fetchModelsDirect(provider, gatewayUrl, apiKey);
      } else {
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok || !data.ok) {
          throw new Error(data.error || `HTTP ${resp.status}`);
        }
        models = Array.isArray(data.models) ? data.models : [];
      }
    } else {
      models = await fetchModelsDirect(provider, gatewayUrl, apiKey);
    }
    const targetEl = document.getElementById(datalistId);
    if (targetEl && models.length > 0) {
      if (targetEl.tagName === "SELECT") {
        const curVal = targetEl.value;
        targetEl.innerHTML = models.map((m) => `<option value="${esc(m)}">${esc(m)}</option>`).join("");
        if (curVal && models.includes(curVal)) {
          targetEl.value = curVal;
        } else if (curVal) {
          const opt = document.createElement("option");
          opt.value = curVal;
          opt.textContent = `${curVal} (đang chọn)`;
          targetEl.insertBefore(opt, targetEl.firstChild);
          targetEl.value = curVal;
        }
      } else {
        targetEl.innerHTML = models.map((m) => `<option value="${esc(m)}"></option>`).join("");
      }
    }
    setStatus(`✅ Đã tải ${models.length} mô hình từ ${statusLabel}!`);
    return models;
  }

  async function testAiEndpointConnection(endpoint) {
    if (!PCDT.AiComposerEngine) throw new Error("Thiếu AiComposerEngine.");
    const reply = await PCDT.AiComposerEngine.streamChatCompletion({
      endpointOverride: endpoint,
      temperature: 0.1,
      messages: [{ role: "user", content: "Chỉ trả lời ngắn gọn đúng 2 chữ: OK" }]
    });
    return reply;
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

  async function handleScanHardwareAndRecommend() {
    const btn = document.getElementById("btnScanHardware");
    const sumEl = document.getElementById("sysHwSummary");
    const instWrap = document.getElementById("sysOllamaInstallWrap");
    const recsWrap = document.getElementById("sysOllamaRecsList");
    if (!isLocalOfflineServer()) {
      if (sumEl) {
        sumEl.style.display = "block";
        sumEl.innerHTML =
          `<div><strong>ℹ️ Đang chạy bản Online (${esc(window.location.hostname)}):</strong> Tính năng quét phần cứng máy tính &amp; tự động cài đặt Ollama chỉ khả dụng khi chạy kèm <strong>offline-server</strong> cục bộ (<code>https://localhost:8443</code>).</div>` +
          `<div style="margin-top:4px;color:#475569;">• Để dùng ngay không cần cài đặt: chọn <strong>Gemini AI (Online)</strong> và nhập API Key.<br>• Nếu máy đã cài sẵn Ollama, bạn vẫn có thể bấm <strong>🔄 Quét model</strong> bên cạnh.</div>`;
      }
      if (instWrap) instWrap.style.display = "none";
      setStatus("ℹ️ Quét phần cứng chỉ hỗ trợ khi chạy offline-server cục bộ (localhost:8443).", true);
      return;
    }
    if (btn) {
      btn.disabled = true;
      btn.textContent = "⏳ Đang quét...";
    }
    try {
      const resp = await fetch("/api/ai/scan-hardware");
      const rawText = await resp.text();
      let data = {};
      try {
        data = JSON.parse(rawText);
      } catch (_e) {
        throw new Error(`Máy chủ không trả về JSON hợp lệ (HTTP ${resp.status}). Hãy đảm bảo đang chạy offline-server.`);
      }
      if (!resp.ok || data.error) throw new Error(data.error || `HTTP ${resp.status}`);
      const hw = data.hardware || {};
      const gpuTxt = (hw.gpus || []).map((g) => `${g.name}${g.vramGb ? ` (${g.vramGb} GB VRAM)` : ""}`).join(", ") || "Đồ họa tích hợp";
      if (sumEl) {
        sumEl.style.display = "block";
        sumEl.innerHTML =
          `<div><strong>💻 Cấu hình máy:</strong> ${esc(hw.cpuModel || "CPU")} (${hw.cpuCores || 0} luồng) · <strong>RAM: ${hw.totalRamGb || 0} GB</strong> (trống ${hw.freeRamGb || 0} GB) · <strong>GPU:</strong> ${esc(gpuTxt)}${hw.diskFreeGb ? ` · <strong>Ổ đĩa trống:</strong> ${hw.diskFreeGb} GB` : ""}</div>` +
          `<div style="margin-top:3px;"><strong>Phân hạng đề xuất:</strong> <span style="color:var(--primary);font-weight:700;">${esc(hw.tierLabel || "")}</span> · <strong>Ollama:</strong> ${data.ollamaInstalled ? `✅ Đã cài (${esc(data.ollamaVersion || "ready")})${data.ollamaRunning ? " — Đang chạy" : " — Chưa bật dịch vụ"}` : "⚠️ Chưa cài đặt Ollama"}</div>`;
      }
      if (instWrap) instWrap.style.display = data.ollamaInstalled ? "none" : "block";
      if (recsWrap) {
        recsWrap.innerHTML = "";
        (data.recommendations || []).forEach((rec) => {
          const card = document.createElement("div");
          card.className = "ignore-item";
          card.style.cssText = rec.recommended ? "border-color:#93c5fd;background:#eff6ff;" : "";
          card.innerHTML =
            `<div style="min-width:0;flex:1;">` +
            `<div><strong>${esc(rec.name)}</strong> <span style="font-size:11px;color:#475569;">(${esc(rec.sizeText)})</span>` +
            (rec.recommended ? ` <span style="background:#dbeafe;color:#1e40af;padding:1px 6px;border-radius:999px;font-size:10px;font-weight:700;">⭐ Phù hợp máy</span>` : "") +
            (rec.installed ? ` <span style="background:#dcfce7;color:#166534;padding:1px 6px;border-radius:999px;font-size:10px;font-weight:700;">✅ Đã cài</span>` : "") +
            `</div><div style="font-size:11px;color:#64748b;">${esc(rec.purpose)}</div></div>`;
          const actBtn = document.createElement("button");
          actBtn.type = "button";
          actBtn.className = rec.installed ? "btn btn-sm" : "btn btn-primary btn-sm";
          actBtn.textContent = rec.installed ? "✔️ Dùng model này" : "⬇️ Tải & Cài đặt";
          actBtn.onclick = async () => {
            if (rec.installed) {
              const mSel = document.getElementById("sysOllamaModel");
              if (mSel && !Array.from(mSel.options).some((o) => o.value === rec.name)) {
                const o = document.createElement("option");
                o.value = rec.name;
                o.textContent = rec.name;
                mSel.appendChild(o);
              }
              if (mSel) mSel.value = rec.name;
              updateAiCardsVisibility();
              markDirty();
              setStatus(`✅ Đã chọn mô hình cục bộ: ${rec.name}. Bấm 'Lưu cài đặt' để áp dụng.`);
              return;
            }
            if (!data.ollamaInstalled) {
              return setStatus("⚠️ Vui lòng bấm 'Cài đặt Ollama' trước khi tải mô hình.", true);
            }
            await pullOllamaModelWithProgress(rec.name);
          };
          card.appendChild(actBtn);
          recsWrap.appendChild(card);
        });
      }
      setStatus("✅ Đã quét xong cấu hình phần cứng & đề xuất mô hình AI cục bộ!");
    } catch (err) {
      setStatus("❌ Lỗi quét phần cứng: " + err.message, true);
    } finally {
      if (btn) {
        btn.disabled = false;
        btn.textContent = "🔍 Quét máy tính & Đề xuất";
      }
    }
  }

  async function pullOllamaModelWithProgress(modelName) {
    const wrap = document.getElementById("ollamaPullProgressWrap");
    const bar = document.getElementById("ollamaPullProgressBar");
    const txt = document.getElementById("ollamaPullProgressText");
    if (wrap) wrap.style.display = "block";
    if (bar) bar.style.width = "5%";
    if (txt) txt.textContent = `⏳ Đang bắt đầu tải ${modelName}...`;
    try {
      const resp = await fetch("/api/ai/ollama-pull", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ name: modelName })
      });
      if (!resp.ok || !resp.body) throw new Error(`HTTP ${resp.status}`);
      const reader = resp.body.getReader();
      const dec = new TextDecoder("utf-8");
      let buf = "";
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        buf += dec.decode(value, { stream: true });
        const lines = buf.split(/\r?\n/);
        buf = lines.pop() || "";
        lines.forEach((line) => {
          if (!line.trim()) return;
          try {
            const j = JSON.parse(line);
            if (j.error) throw new Error(j.error);
            if (j.total && j.completed >= 0) {
              const pct = Math.min(100, Math.round((j.completed / j.total) * 100));
              if (bar) bar.style.width = `${pct}%`;
              const mbDone = (j.completed / (1024 * 1024)).toFixed(0);
              const mbTot = (j.total / (1024 * 1024)).toFixed(0);
              if (txt) txt.textContent = `⬇️ ${modelName}: ${j.status || "downloading"} — ${pct}% (${mbDone}/${mbTot} MB)`;
            } else if (j.status && txt) {
              txt.textContent = `⚙️ ${modelName}: ${j.status}`;
            }
          } catch (_e) {}
        });
      }
      if (bar) bar.style.width = "100%";
      if (txt) txt.textContent = `✅ Đã tải & cài đặt thành công mô hình ${modelName}!`;
      const mSel = document.getElementById("sysOllamaModel");
      if (mSel && !Array.from(mSel.options).some((o) => o.value === modelName)) {
        const o = document.createElement("option");
        o.value = modelName;
        o.textContent = modelName;
        mSel.appendChild(o);
      }
      if (mSel) mSel.value = modelName;
      updateAiCardsVisibility();
      await handleScanHardwareAndRecommend();
    } catch (err) {
      if (txt) txt.textContent = `❌ Lỗi tải ${modelName}: ${err.message}`;
      setStatus("❌ Không tải được model Ollama: " + err.message, true);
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

  let sysPromptsDraft = [];
  let sysCreatingNewPrompt = false;

  function updateDutiesMetaLabel() {
    const txt = (document.getElementById("sysDutiesTextarea").value || "").trim();
    document.getElementById("sysDutiesMeta").textContent = txt ? `${txt.length.toLocaleString("vi-VN")} ký tự` : "Đang trống";
  }

  function renderPromptLibraryList(preferredId = "") {
    const sel = document.getElementById("sysPromptSelect");
    const cnt = document.getElementById("sysPromptCount");
    if (cnt) cnt.textContent = String(sysPromptsDraft.length);
    if (!sel) return;
    sel.innerHTML = "";
    sysPromptsDraft.forEach((p) => {
      const o = document.createElement("option");
      o.value = p.id;
      o.textContent = p.title || p.id;
      sel.appendChild(o);
    });
    const targetId = preferredId && sysPromptsDraft.some((p) => p.id === preferredId)
      ? preferredId
      : (sysPromptsDraft[0] ? sysPromptsDraft[0].id : "");
    sel.value = targetId;
    loadSelectedPromptToEditor();
  }

  function loadSelectedPromptToEditor() {
    const sel = document.getElementById("sysPromptSelect");
    const p = sysPromptsDraft.find((x) => x.id === (sel ? sel.value : ""));
    if (!p) {
      document.getElementById("sysPromptTitle").value = "";
      document.getElementById("sysPromptBloc").value = "pcdt";
      document.getElementById("sysPromptDocType").value = "";
      document.getElementById("sysPromptSuffix").value = "";
      document.getElementById("sysPromptDirective").value = "";
      document.getElementById("sysPromptSystem").value = "";
      return;
    }
    sysCreatingNewPrompt = false;
    document.getElementById("sysPromptTitle").value = p.title || "";
    document.getElementById("sysPromptBloc").value = p.bloc || "pcdt";
    document.getElementById("sysPromptDocType").value = p.docType || "";
    document.getElementById("sysPromptSuffix").value = p.codeSuffix || "";
    document.getElementById("sysPromptDirective").value = p.defaultDirective || "";
    document.getElementById("sysPromptSystem").value = p.systemPrompt || "";
  }

  function loadShieldSettingsToUI() {
    if (!PCDT.PrivacyShield) return;
    const s = PCDT.PrivacyShield.getShieldSettings();
    document.getElementById("sysShieldEnabled").checked = Boolean(s.enabled);
    document.getElementById("sysShieldForceLan").checked = Boolean(s.forceOnLocalLan);
    document.getElementById("sysShieldL1").checked = Boolean(s.layer1_aliases);
    document.getElementById("sysShieldL2").checked = Boolean(s.layer2_secret_cases);
    document.getElementById("sysShieldL3").checked = Boolean(s.layer3_persons);
    document.getElementById("sysShieldL4").checked = Boolean(s.layer4_orgs_tenders);
    document.getElementById("sysShieldL5").checked = Boolean(s.layer5_addresses);
    document.getElementById("sysShieldL6").checked = Boolean(s.layer6_identifiers);
    document.getElementById("sysShieldL7").checked = Boolean(s.layer7_block_raw_media);
  }

  function readShieldSettingsFromUI() {
    return {
      enabled: document.getElementById("sysShieldEnabled").checked,
      forceOnLocalLan: document.getElementById("sysShieldForceLan").checked,
      layer1_aliases: document.getElementById("sysShieldL1").checked,
      layer2_secret_cases: document.getElementById("sysShieldL2").checked,
      layer3_persons: document.getElementById("sysShieldL3").checked,
      layer4_orgs_tenders: document.getElementById("sysShieldL4").checked,
      layer5_addresses: document.getElementById("sysShieldL5").checked,
      layer6_identifiers: document.getElementById("sysShieldL6").checked,
      layer7_block_raw_media: document.getElementById("sysShieldL7").checked
    };
  }

  async function loadRulesSection() {
    if (PCDT.loadInternalRulesFromServer) {
      await PCDT.loadInternalRulesFromServer(false);
    }
    const info = PCDT.getInternalRulesInfo ? PCDT.getInternalRulesInfo() : { text: localStorage.getItem("custom_rules_text") || "" };
    document.getElementById("sysRulesTextarea").value = info.text || "";
    const canCuEl = document.getElementById("sysCanCuTextarea");
    if (canCuEl && PCDT.getFoundationalCanCuLines) {
      canCuEl.value = PCDT.getFoundationalCanCuLines().join("\n");
    }
    renderDictionariesAndIgnore();

    if (PCDT.loadUnitDutiesFromServer) {
      await PCDT.loadUnitDutiesFromServer(false);
    }
    document.getElementById("sysDutiesTextarea").value = PCDT.getUnitDutiesText ? PCDT.getUnitDutiesText() : "";
    updateDutiesMetaLabel();

    if (PCDT.AiComposerEngine) {
      sysPromptsDraft = await PCDT.AiComposerEngine.loadPromptTemplates(false);
      renderPromptLibraryList();
    }
    loadShieldSettingsToUI();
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
      let savedTreeToDisk = false;
      if (PCDT.syncCatalogFromOrgTree) {
        const rt = await PCDT.syncCatalogFromOrgTree();
        savedTreeToDisk = Boolean(rt && rt.savedToDisk);
        hierarchyDraft = (PCDT.CATALOG_HIERARCHY || []).map((h) => ({ ...h }));
        unitsDraft = (PCDT.CATALOG_UNITS || []).map((u) => ({ ...u }));
      }
      if (PCDT.saveOrgDatabaseToServer) {
        await PCDT.saveOrgDatabaseToServer();
      }
      let savedHierToDisk = savedTreeToDisk;
      if (!savedTreeToDisk && PCDT.applyHierarchyToUnitsAndPersist) {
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
      const userNameVal = (document.getElementById("sysUserName").value || "").trim();
      const userAbbrVal = (document.getElementById("sysUserAbbr")?.value || "").trim();
      const primaryRole = userRolesDraft.find((r) => r.isPrimary) || userRolesDraft[0] || null;
      const nextActiveRoleId =
        prevProf.activeRoleId && userRolesDraft.some((r) => r.id === prevProf.activeRoleId)
          ? prevProf.activeRoleId
          : (primaryRole ? primaryRole.id : "");
      PCDT.saveUserDeptProfile({
        ...prevProf,
        configured: Boolean(userNameVal || userRolesDraft.length > 0),
        userName: userNameVal,
        userAbbr: userAbbrVal,
        userRoles: userRolesDraft,
        activeRoleId: nextActiveRoleId,
        customRoleActive: false,
        defaultProfileId: primaryRole ? (primaryRole.orgGroup === "team" ? "pcdt" : primaryRole.profileId || primaryRole.orgGroup) : "pcdt",
        defaultLevel: primaryRole ? (primaryRole.orgGroup === "team" ? "team" : primaryRole.level || "company") : "company",
        defaultUnitId: primaryRole ? primaryRole.unitId : "vp"
      });
      PCDT.applyUserDeptDefaultsForSession();
      updatePrimaryRolePreview();
      updateOrgSidebarSub();

      const provider = document.getElementById("sysAiProvider").value || "gemini";
      const apiKey = document.getElementById("sysApiKey").value.trim();
      if (apiKey) localStorage.setItem("gemini_api_key", apiKey);
      else localStorage.removeItem("gemini_api_key");

      const tempRaw = parseFloat(document.getElementById("sysAiTemp").value);
      const temperature = Number.isFinite(tempRaw) ? Math.min(1, Math.max(0, tempRaw)) : 0.2;
      PCDT.saveAiSettings({
        provider,
        geminiModel: (document.getElementById("sysGeminiModel").value || "gemini-2.5-flash").trim(),
        openaiUrl: (document.getElementById("sysOpenaiUrl").value || "https://api.openai.com/v1").trim(),
        openaiKey: (document.getElementById("sysOpenaiKey").value || "").trim(),
        openaiModel: (document.getElementById("sysOpenaiModel").value || "gpt-4o-mini").trim(),
        ollamaUrl: (document.getElementById("sysOllamaUrl").value || "http://127.0.0.1:11434").trim(),
        ollamaModel: (document.getElementById("sysOllamaModel").value || "qwen3:4b").trim(),
        temperature
      });
      updateAiCardsVisibility();

      if (PCDT.PrivacyShield) {
        PCDT.PrivacyShield.saveShieldSettings(readShieldSettingsFromUI());
      }

      const rulesText = document.getElementById("sysRulesTextarea").value || "";
      const canCuEl = document.getElementById("sysCanCuTextarea");
      if (canCuEl && PCDT.saveFoundationalCanCuLines) {
        PCDT.saveFoundationalCanCuLines(canCuEl.value || "");
      }
      const resRules = await PCDT.saveInternalRulesText(rulesText, "config/quy-dinh-noi-bo.txt");
      updateRulesMetaLabel();

      const dutiesText = document.getElementById("sysDutiesTextarea").value || "";
      const resDuties = PCDT.saveUnitDutiesText ? await PCDT.saveUnitDutiesText(dutiesText) : { savedToDisk: true };
      updateDutiesMetaLabel();

      let savedPromptsToDisk = true;
      if (PCDT.AiComposerEngine && Array.isArray(sysPromptsDraft) && sysPromptsDraft.length > 0) {
        const rp = await PCDT.AiComposerEngine.savePromptTemplates(sysPromptsDraft);
        savedPromptsToDisk = Boolean(rp && rp.savedToDisk);
      }

      const allDisk = resRules.savedToDisk && resDuties.savedToDisk && savedPromptsToDisk && savedHierToDisk && savedSignersToDisk;
      isDirty = false;
      setStatus(
        allDisk
          ? "✅ Đã lưu cài đặt & ghi đồng bộ xuống config/*.csv, quy-dinh, chuc-nang-nhiem-vu & mau-prompt!"
          : "✅ Đã lưu cài đặt hệ thống (phân cấp, các Tổ, danh bạ, AI, Bảo mật & Tri thức)!"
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
    else if (initialTab === "theme") switchSection("secTheme");
    else if (initialTab === "signers") switchSection("secSigners");
    else if (initialTab === "ai") switchSection("secAi");
    else if (initialTab === "rules") switchSection("secRules");
    else switchSection("secGeneral");

    document.getElementById("btnSysFullscreen").onclick = toggleSysFullscreen;
    document.querySelectorAll(".sidebar .nav-btn").forEach((btn) => {
      btn.onclick = () => {
        const sec = btn.getAttribute("data-sec");
        switchSection(sec);
        if (sec === "secSigners") {
          populateSigUnitSelect();
          populateSigRoleSelect();
          updateSigIssuingPreview();
          renderSysSignersList();
        }
      };
    });

    // Tab 1 events: Hồ sơ người dùng 1 dòng + các hàng chức vụ + Bộ chọn Giao diện
    document.getElementById("sysUserName").oninput = markDirty;
    document.getElementById("sysUserAbbr").oninput = () => {
      markDirty();
      updatePrimaryRolePreview();
    };
    document.getElementById("btnSysScanUserRoles").onclick = () => {
      const nameVal = document.getElementById("sysUserName").value.trim();
      if (!nameVal) return setStatus("Vui lòng nhập Họ và tên (VD: Nguyễn Văn A) trước khi quét.", true);
      syncDraftToRuntime();
      const discovered = PCDT.discoverUserRolesFromDirectory ? PCDT.discoverUserRolesFromDirectory(nameVal) : [];
      if (discovered.length === 0) {
        return setStatus(`Chưa thấy "${nameVal}" trong Danh bạ CSV — hãy chọn trực tiếp ở các hàng bên dưới.`, true);
      }
      userRolesDraft = discovered.map((d, i) => ({ ...d, isPrimary: i === 0 }));
      markDirty();
      renderUserRolesRows();
      setStatus(`✅ Đã tìm thấy ${discovered.length} chức danh của "${nameVal}". Kiểm tra vai trò ⭐ Mặc định rồi bấm 'Lưu cài đặt'.`);
    };
    document.getElementById("btnSysAddUserRole").onclick = () => {
      const defOpts = getUnitOptionsForUserRow("pcdt");
      const firstUnit = defOpts[0] ? defOpts[0].id : "vp";
      const firstRoles = getDeclaredRolesForUserRow("pcdt", "company", firstUnit);
      userRolesDraft.push(
        PCDT.normalizeUserRoleEntry({
          orgGroup: "pcdt",
          profileId: "pcdt",
          level: "company",
          unitId: firstUnit,
          roleTitle: firstRoles[0] || "Chuyên viên",
          isPrimary: userRolesDraft.length === 0
        })
      );
      markDirty();
      renderUserRolesRows();
    };
    document.querySelectorAll(".sys-theme-card").forEach((btn) => {
      btn.onclick = () => {
        const t = btn.getAttribute("data-theme-val") || "classic";
        if (PCDT.saveUiThemeSettings) PCDT.saveUiThemeSettings({ theme: t });
        renderThemePickerUI();
        setStatus(`🎨 Đã đổi giao diện sang "${btn.querySelector("span")?.textContent || t}".`);
      };
    });
    document.getElementById("sysDensitySel").onchange = () => {
      const d = document.getElementById("sysDensitySel").value || "compact";
      if (PCDT.saveUiThemeSettings) PCDT.saveUiThemeSettings({ density: d });
      renderThemePickerUI();
      setStatus(`📐 Đã đổi mật độ giao diện sang "${d === "comfortable" ? "Thoáng rộng" : "Gọn gàng"}".`);
    };

    // Tab 2: Cây Đơn vị 3 Bước + Chức danh từng Đơn vị + Xuất/Nhập CSV
    document.querySelectorAll("#orgSubtabsBar .subtab-btn").forEach((b) => {
      b.onclick = () => switchOrgSubtab(b.getAttribute("data-org"));
    });
    document.getElementById("btnSysAddRootUnit").onclick = () => openOrgNodeForm({ parentId: "" });
    document.getElementById("btnSysCancelNode").onclick = closeOrgNodeForm;
    document.getElementById("btnSysSaveNode").onclick = async () => {
      const unitKind = (document.getElementById("sysNodeKind") && document.getElementById("sysNodeKind").value) || "dept";
      const shortNameRaw = document.getElementById("sysNodeName").value.trim();
      const code = document.getElementById("sysNodeCode").value.trim().toUpperCase();
      if (!shortNameRaw) return alert("Vui lòng nhập Tên đơn vị.");
      const name = PCDT.composeUnitFullName ? PCDT.composeUnitFullName(unitKind, shortNameRaw) : shortNameRaw.toUpperCase();
      const shortName = PCDT.extractUnitShortName ? PCDT.extractUnitShortName(unitKind, name) : shortNameRaw.toUpperCase();
      const unitType = (PCDT.ORG_UNIT_KINDS && PCDT.ORG_UNIT_KINDS[unitKind] && PCDT.ORG_UNIT_KINDS[unitKind].unitType) || "dept";
      const tree = PCDT.getOrgTree ? PCDT.getOrgTree() : [];
      if (editingOrgNodeId) {
        const next = tree.map((n) => (n.id === editingOrgNodeId ? { ...n, name, shortName, code, unitType, unitKind } : n));
        PCDT.saveOrgTree(next);
        selectedOrgNodeId = editingOrgNodeId;
        setStatus(`✅ Đã cập nhật đơn vị "${name}".`);
      } else {
        const parent = tree.find((n) => n.id === addingParentNodeId);
        const newId = `node_${activeOrgTab}_${slugifyVietnamese(name) || Date.now().toString(36)}_${Date.now().toString(36).slice(-3)}`;
        const newNode = {
          id: newId,
          khoi: activeOrgTab,
          parentId: addingParentNodeId || "",
          name,
          shortName,
          code: code || slugifyVietnamese(shortName || name).toUpperCase().slice(0, 6),
          levelNum: parent ? (Number(parent.levelNum) || 1) + 1 : 1,
          unitType,
          unitKind,
          location: "Địa danh",
          recipients: "",
          note: "",
          order: tree.filter((x) => x.khoi === activeOrgTab).length
        };
        tree.push(newNode);
        PCDT.saveOrgTree(tree);
        selectedOrgNodeId = newId;
        setStatus(`✅ Đã thêm "${name}". Hãy nhập chức danh ở khung bên phải (hoặc bấm "Gợi ý chuẩn").`);
      }
      closeOrgNodeForm();
      markDirty();
      renderOrgTree();
      renderUserRolesRows();
      populateSigUnitSelect();
      populateSigRoleSelect();
      updateOrgSidebarSub();
      if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
    };
    document.getElementById("btnSysAddUnitRole").onclick = async () => {
      if (!selectedOrgNodeId) return alert("Vui lòng chọn một đơn vị ở cây bên trái trước.");
      const inp = document.getElementById("sysNewUnitRoleInput");
      const title = inp.value.trim();
      if (!title) return;
      PCDT.addRoleToUnit(selectedOrgNodeId, title);
      inp.value = "";
      markDirty();
      renderOrgTree();
      renderUserRolesRows();
      populateSigRoleSelect();
      if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
      setStatus(`✅ Đã thêm chức danh "${title}".`);
    };
    document.getElementById("btnSysUpdateUnitRoles").onclick = async () => {
      if (!selectedOrgNodeId) return alert("Vui lòng chọn một đơn vị ở cây bên trái trước.");
      const inputs = Array.from(document.querySelectorAll("#sysUnitRolesList .sys-unit-role-input"));
      const nodes = PCDT.getOrgTree ? PCDT.getOrgTree(activeOrgTab) : [];
      const targetNode = nodes.find((n) => n.id === selectedOrgNodeId);
      const nextRoles = [];
      const renameMap = new Map();
      inputs.forEach((el) => {
        const oldTitle = String(el.dataset.origRole || "").trim();
        const newTitle = String(el.value || "").trim();
        if (!newTitle) return;
        nextRoles.push(newTitle);
        if (oldTitle && normCmp(oldTitle) !== normCmp(newTitle)) {
          renameMap.set(normCmp(oldTitle), newTitle);
        }
      });
      PCDT.saveRolesForUnit(selectedOrgNodeId, nextRoles);
      if (renameMap.size > 0 && targetNode) {
        signersDraft = signersDraft.map((s) => {
          if (!signerMatchesTreeNode(s, targetNode)) return s;
          const mapped = renameMap.get(normCmp(s.approvalTitle || s.title));
          if (!mapped) return s;
          return {
            ...s,
            approvalTitle: mapped,
            label: `${mapped}${s.name ? " — " + s.name : ""}`
          };
        });
        userRolesDraft = userRolesDraft.map((r) => {
          const mapped = renameMap.get(normCmp(r.roleTitle));
          if (!mapped) return r;
          return { ...r, roleTitle: mapped };
        });
      }
      markDirty();
      renderOrgTree();
      renderUserRolesRows();
      populateSigRoleSelect();
      renderSysSignersList();
      let savedDb = false;
      if (PCDT.saveOrgDatabaseToServer) {
        const r = await PCDT.saveOrgDatabaseToServer();
        savedDb = Boolean(r && r.savedToDisk);
      }
      setStatus(savedDb
        ? `✅ Đã cập nhật ${nextRoles.length} chức danh và ghi xuống CSDL (config/org-database.json).`
        : `✅ Đã cập nhật ${nextRoles.length} chức danh.`);
    };
    document.getElementById("btnSysSuggestUnitRoles").onclick = async () => {
      if (!selectedOrgNodeId || !PCDT.getSuggestedRolesForNode) return alert("Vui lòng chọn một đơn vị ở cây bên trái trước.");
      const nodes = PCDT.getOrgTree ? PCDT.getOrgTree(activeOrgTab) : [];
      const node = nodes.find((n) => n.id === selectedOrgNodeId);
      if (!node) return;
      const suggested = PCDT.getSuggestedRolesForNode(node);
      if (!suggested.length) return;
      PCDT.saveRolesForUnit(node.id, suggested);
      markDirty();
      renderOrgTree();
      renderUserRolesRows();
      populateSigRoleSelect();
      if (PCDT.saveOrgDatabaseToServer) await PCDT.saveOrgDatabaseToServer();
      setStatus(`✨ Đã nạp bộ ${suggested.length} chức danh chuẩn cho "${node.name}".`);
    };
    document.getElementById("btnSysResetTreeFromCsv").onclick = async () => {
      if (!(await confirmDelete("cây đơn vị đang chỉnh để nạp lại nguyên bản từ config/*.csv"))) return;
      if (PCDT.resetOrgTreeFromCatalog) PCDT.resetOrgTreeFromCatalog();
      renderOrgTree();
      renderUserRolesRows();
      populateSigRoleSelect();
      setStatus("🔄 Đã nạp lại Cây Đơn vị & Chức danh từ dữ liệu config/*.csv!");
    };
    document.getElementById("btnSysAutoGenMassOrgs").onclick = async () => {
      const ok = await openSysModal({
        title: "Tự động sinh cây Đảng / Công đoàn / Đoàn TN",
        message:
          "Hệ thống sẽ tự động tạo:\n" +
          "• Đảng: Mỗi Phòng/Ban & mỗi Điện lực/Xí nghiệp → 1 Chi bộ\n" +
          "• Công đoàn: Mỗi Phòng/Ban → 1 Tổ Công đoàn; mỗi Điện lực/Xí nghiệp → 1 Công đoàn bộ phận\n" +
          "• Đoàn TN: Gom Phòng/Ban Công ty & 2 Xí nghiệp → 1 Chi đoàn chung; mỗi Điện lực → 1 Chi đoàn riêng\n\n" +
          "Bạn có muốn thực hiện ngay không?",
        buttons: [
          { label: "Hủy", value: false, className: "btn" },
          { label: "✨ Tự động sinh ngay", value: true, className: "btn btn-primary" }
        ]
      });
      if (!ok || !PCDT.generateMassOrgTreesFromPcdt) return;
      const stats = PCDT.generateMassOrgTreesFromPcdt();
      markDirty();
      renderOrgTree();
      renderUserRolesRows();
      populateSigUnitSelect();
      populateSigRoleSelect();
      updateOrgSidebarSub();
      setStatus(`✨ Đã tự sinh xong: ${stats.dangCount} đơn vị Đảng · ${stats.congdoanCount} Công đoàn · ${stats.doanCount} Đoàn TN. Bấm 'Lưu cài đặt' để ghi CSV!`);
    };
    const downloadCsvFile = (filename, content) => {
      const blob = new Blob([content], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    };
    document.getElementById("btnSysExportTreeCsv").onclick = () => {
      if (PCDT.exportOrgTreeCsv) downloadCsvFile("pcdt-cay-don-vi.csv", PCDT.exportOrgTreeCsv());
    };
    document.getElementById("btnSysImportTreeCsv").onclick = () => document.getElementById("sysTreeCsvInput").click();
    document.getElementById("sysTreeCsvInput").onchange = (ev) => {
      const f = ev.target.files?.[0];
      if (!f) return;
      const rd = new FileReader();
      rd.onload = async (e) => {
        if (PCDT.importOrgTreeCsv) await PCDT.importOrgTreeCsv(e.target.result || "");
        renderOrgTree();
        renderUserRolesRows();
        setStatus(`📥 Đã nạp Cây Đơn vị từ "${f.name}"!`);
      };
      rd.readAsText(f, "utf-8");
      ev.target.value = "";
    };
    document.getElementById("btnSysExportUnitRolesCsv").onclick = () => {
      if (PCDT.exportUnitRolesCsv) downloadCsvFile("pcdt-chuc-danh-don-vi.csv", PCDT.exportUnitRolesCsv());
    };
    document.getElementById("btnSysImportUnitRolesCsv").onclick = () => document.getElementById("sysUnitRolesCsvInput").click();
    document.getElementById("sysUnitRolesCsvInput").onchange = (ev) => {
      const f = ev.target.files?.[0];
      if (!f) return;
      const rd = new FileReader();
      rd.onload = (e) => {
        if (PCDT.importUnitRolesCsv) PCDT.importUnitRolesCsv(e.target.result || "");
        renderOrgTree();
        renderUserRolesRows();
        populateSigRoleSelect();
        setStatus(`📥 Đã nạp Chức danh theo Đơn vị từ "${f.name}"!`);
      };
      rd.readAsText(f, "utf-8");
      ev.target.value = "";
    };

    // Tab 2 - Sub-tab 5: Các Tổ trực thuộc Công ty (Ghi chú + Kiểu chữ ký + Gán thành viên & Sắp xếp vị trí)
    const btnSaveTeamEl = document.getElementById("btnSysSaveTeam");
    if (btnSaveTeamEl) btnSaveTeamEl.onclick = () => {
      const name = document.getElementById("sysTeamName").value.trim().toUpperCase();
      const deptSlug = document.getElementById("sysTeamDeptSel").value || "dt";
      const layout = document.getElementById("sysTeamLayoutSel").value || "grid2";
      const colsPerRow = Number(document.getElementById("sysTeamColsSel")?.value || 2) || 2;
      const leaderAtBottom = Boolean(document.getElementById("sysTeamLeaderBottomChk")?.checked);
      const note = document.getElementById("sysTeamNote").value.trim().replace(/\|/g, "-");
      if (!name) return alert("Vui lòng nhập Tên Tổ trực thuộc Công ty (VD: TỔ THẨM ĐỊNH, TỔ CHUYÊN GIA).");
      const subUnits = PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : [];
      const deptObj = subUnits.find((d) => d.slug === deptSlug);
      const deptCode = deptObj ? deptObj.code : deptSlug.toUpperCase();
      const pcdtLevels = getLevelsForBlocDraft("pcdt");
      const cap3Row = pcdtLevels.find((h) => Number(h.cap_so) === 3);
      const parentCompany = (cap3Row && cap3Row.ten_co_quan) || "ĐƠN VỊ MẪU";

      const prevParsed = editingTeamIdx >= 0 && unitsDraft[editingTeamIdx]
        ? parseTeamGhiChuLocal(unitsDraft[editingTeamIdx].ghi_chu, name)
        : null;
      const ghiChuVal = PCDT.buildTeamGhiChu
        ? PCDT.buildTeamGhiChu({
            deptSlug,
            layout,
            colsPerRow,
            leaderAtBottom,
            showHeading: prevParsed ? prevParsed.showHeading : layout === "grid2",
            headingText: prevParsed && prevParsed.headingText ? prevParsed.headingText : `${name}./.`,
            note
          })
        : (note ? `dept:${deptSlug}|layout:${layout}|cols:${colsPerRow}|leadBottom:${leaderAtBottom ? 1 : 0}|${note}` : `dept:${deptSlug}|layout:${layout}|cols:${colsPerRow}|leadBottom:${leaderAtBottom ? 1 : 0}`);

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
          dia_danh: "Địa danh",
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
    const btnCancelTeamEl = document.getElementById("btnSysCancelTeam");
    if (btnCancelTeamEl) btnCancelTeamEl.onclick = () => {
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

    // Tab 3: Danh bạ người ký (giữ bộ lọc + chọn chức danh từ danh mục đã khai báo + Xuất/Nhập CSV)
    document.getElementById("sysSigOrgGroup").onchange = updateSigOrgVisibilityAndPreview;
    const onSigUnitChanged = () => {
      populateSigRoleSelect();
      updateSigIssuingPreview();
      renderSysSignersList();
    };
    document.getElementById("sysSigUnitSel").onchange = onSigUnitChanged;
    document.getElementById("sysSigUnitSel").oninput = onSigUnitChanged;
    document.getElementById("sysSigRoleSel").onchange = updateSigIssuingPreview;

    document.getElementById("btnSysExportSignersCsv").onclick = () => {
      if (PCDT.exportSignersCsv) downloadCsvFile("danh-ba-nguoi-ky.csv", PCDT.exportSignersCsv());
    };
    document.getElementById("btnSysImportSignersCsv").onclick = () => document.getElementById("sysSignersCsvInput").click();
    document.getElementById("sysSignersCsvInput").onchange = (ev) => {
      const f = ev.target.files?.[0];
      if (!f) return;
      const rd = new FileReader();
      rd.onload = async (e) => {
        if (PCDT.importSignersCsv) {
          signersDraft = await PCDT.importSignersCsv(e.target.result || "");
        }
        renderSysSignersList();
        populateUserNameDatalist();
        setStatus(`📥 Đã nạp Danh bạ người ký từ "${f.name}"!`);
      };
      rd.readAsText(f, "utf-8");
      ev.target.value = "";
    };

    document.getElementById("btnSysSaveSigner").onclick = () => {
      const khoi = document.getElementById("sysSigOrgGroup").value || "pcdt";
      const nodeId = document.getElementById("sysSigUnitSel").value || "";
      const node = (PCDT.getOrgTree ? PCDT.getOrgTree(khoi) : []).find((n) => n.id === nodeId) || null;
      const roleTitle = (document.getElementById("sysSigRoleSel").value || "").trim();
      const name = document.getElementById("sysSigName").value.trim();
      if (!roleTitle) return alert("Vui lòng chọn Chức danh đã khai báo ở Đơn vị.");

      const isExec = isExecutiveBoardNode(node) || (node && node.unitType === "agency");
      const orgGrpForInfer = isExecutiveBoardNode(node) ? "bgd" : (khoi === "pcdt" ? "unit" : khoi);
      const issuingTitle = PCDT.inferIssuingTitleFromRole
        ? PCDT.inferIssuingTitleFromRole(orgGrpForInfer, roleTitle)
        : roleTitle.toUpperCase();
      if (PCDT.rememberSignerTitle) PCDT.rememberSignerTitle(roleTitle);

      const group = isExec ? "approver" : "dept";
      const deptCode = group === "approver" ? "" : getSigNodeSlug(node);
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
        setStatus("✅ Đã thêm vào danh bạ. Bấm 'Lưu cài đặt' để ghi xuống CSV.");
      }
      markDirty();
      syncDraftToRuntime();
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
    document.getElementById("sysGeminiModel").onchange = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("sysAiTemp").oninput = markDirty;
    document.getElementById("sysOpenaiUrl").oninput = markDirty;
    document.getElementById("sysOpenaiKey").oninput = markDirty;
    document.getElementById("sysOpenaiModel").oninput = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("sysOllamaUrl").oninput = markDirty;
    document.getElementById("sysOllamaModel").onchange = () => { updateAiCardsVisibility(); markDirty(); };
    document.getElementById("btnToggleKeyVis").onclick = () => {
      const inp = document.getElementById("sysApiKey");
      const btn = document.getElementById("btnToggleKeyVis");
      const show = inp.type === "password";
      inp.type = show ? "text" : "password";
      btn.textContent = show ? "🙈 Ẩn" : "👁️ Hiện";
    };
    document.getElementById("btnToggleOpenaiKeyVis").onclick = () => {
      const inp = document.getElementById("sysOpenaiKey");
      const btn = document.getElementById("btnToggleOpenaiKeyVis");
      const show = inp.type === "password";
      inp.type = show ? "text" : "password";
      btn.textContent = show ? "🙈 Ẩn" : "👁️ Hiện";
    };
    document.getElementById("btnSysFetchGeminiModels").onclick = async () => {
      const key = document.getElementById("sysApiKey").value.trim();
      if (!key) return setStatus("Vui lòng nhập Google Gemini API Key trước.", true);
      setStatus("⏳ Đang tải danh sách mô hình Gemini...");
      try {
        const models = await fetchModelsViaProxy("gemini", "", key, "sysGeminiModel", "Gemini");
        if (models.length && !document.getElementById("sysGeminiModel").value.trim()) {
          document.getElementById("sysGeminiModel").value = models[0];
        }
      } catch (err) {
        setStatus("❌ Không tải được danh sách Gemini: " + err.message, true);
      }
    };
    document.getElementById("btnSysTestGemini").onclick = async () => {
      const key = document.getElementById("sysApiKey").value.trim();
      if (!key) return setStatus("Vui lòng nhập Google Gemini API Key trước.", true);
      const model = document.getElementById("sysGeminiModel").value.trim() || "gemini-2.5-flash";
      setStatus(`⏳ Đang kiểm tra kết nối Gemini (${model})...`);
      try {
        const out = await testAiEndpointConnection({ provider: "gemini", apiKey: key, model, temperature: 0.1 });
        setStatus(`✅ Kết nối Gemini (${model}) thành công! Phản hồi: "${out}"`);
      } catch (err) {
        setStatus("❌ Lỗi kết nối Gemini: " + err.message, true);
      }
    };
    document.getElementById("btnSysFetchOpenai").onclick = async () => {
      const url = document.getElementById("sysOpenaiUrl").value.trim();
      const key = document.getElementById("sysOpenaiKey").value.trim();
      setStatus("⏳ Đang tải danh sách mô hình từ Gateway...");
      try {
        const models = await fetchModelsViaProxy("openai_compat", url, key, "sysOpenaiModelsDatalist", url);
        document.getElementById("sysOpenaiTestStatus").textContent = `✅ Đã tải ${models.length} mô hình từ máy chủ.`;
      } catch (err) {
        document.getElementById("sysOpenaiTestStatus").textContent = "❌ " + err.message;
        setStatus("❌ Không tải được DS mô hình: " + err.message, true);
      }
    };
    document.getElementById("btnSysTestOpenai").onclick = async () => {
      const url = document.getElementById("sysOpenaiUrl").value.trim() || "https://api.openai.com/v1";
      const key = document.getElementById("sysOpenaiKey").value.trim();
      const model = document.getElementById("sysOpenaiModel").value.trim() || "gpt-4o-mini";
      setStatus(`⏳ Đang kiểm tra ${model} tại ${url}...`);
      try {
        const out = await testAiEndpointConnection({ provider: "openai_compat", gatewayUrl: url, apiKey: key, model, temperature: 0.1 });
        document.getElementById("sysOpenaiTestStatus").textContent = `✅ Kết nối thành công (${model}) — phản hồi: "${out}"`;
        setStatus(`✅ Kết nối OpenAI-compatible (${model}) thành công!`);
      } catch (err) {
        document.getElementById("sysOpenaiTestStatus").textContent = "❌ " + err.message;
        setStatus("❌ Lỗi kết nối OpenAI-compatible: " + err.message, true);
      }
    };
    document.getElementById("btnSysFetchOllama").onclick = handleFetchOllamaModels;
    document.getElementById("btnScanHardware").onclick = handleScanHardwareAndRecommend;
    document.getElementById("btnInstallOllama").onclick = async () => {
      if (!isLocalOfflineServer()) {
        return setStatus("ℹ️ Tự động cài Ollama chỉ hoạt động trên offline-server cục bộ (localhost:8443). Bạn có thể tải trực tiếp tại https://ollama.com.", true);
      }
      try {
        setStatus("⏳ Đang khởi chạy cài đặt Ollama trên Windows...");
        const resp = await fetch("/api/ai/ollama-install", { method: "POST", headers: { "Content-Type": "application/json" }, body: "{}" });
        const rawText = await resp.text();
        let d = {};
        try { d = JSON.parse(rawText); } catch (_e) {}
        if (!resp.ok) throw new Error(d.error || `HTTP ${resp.status}`);
        setStatus(d.message || "Đã mở trình cài đặt Ollama.");
      } catch (err) {
        setStatus("❌ Lỗi khởi chạy cài đặt Ollama: " + err.message, true);
      }
    };

    // Tab 5: Rules + Dictionaries + Ignore events
    document.getElementById("sysRulesTextarea").oninput = () => { updateRulesMetaLabel(); markDirty(); };
    const sysCanCuEl = document.getElementById("sysCanCuTextarea");
    if (sysCanCuEl) sysCanCuEl.oninput = markDirty;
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

    // Tab 5 - Card 4: Tri thức Chức năng Nhiệm vụ (.docx / .pdf / .txt)
    document.getElementById("sysDutiesTextarea").oninput = () => { updateDutiesMetaLabel(); markDirty(); };
    document.getElementById("btnSysLoadDutiesFile").onclick = () => document.getElementById("sysDutiesFileInput").click();
    document.getElementById("sysDutiesFileInput").onchange = async (ev) => {
      const f = ev.target.files && ev.target.files[0];
      if (!f) return;
      try {
        setStatus(`⏳ Đang trích xuất chức năng nhiệm vụ từ "${f.name}"...`);
        let text = "";
        if (/\.(txt|md)$/i.test(f.name)) {
          text = await f.text();
        } else {
          const b64 = await new Promise((resolve, reject) => {
            const r = new FileReader();
            r.onload = () => resolve(String(r.result || "").split(",")[1] || "");
            r.onerror = () => reject(new Error("Không đọc được tệp."));
            r.readAsDataURL(f);
          });
          if (isLocalOfflineServer()) {
            const resp = await fetch("/api/docs/extract", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify({ files: [{ name: f.name, base64: b64 }] })
            });
            if (resp.status === 404 || resp.status === 405) {
              const res = await PCDT.extractDocClientSide({ name: f.name, base64: b64 });
              text = res.text || "";
            } else {
              const data = await resp.json().catch(() => ({}));
              if (!resp.ok || !data.ok) throw new Error(data.error || `HTTP ${resp.status}`);
              text = (data.files && data.files[0] && data.files[0].text) || "";
            }
          } else {
            const res = await PCDT.extractDocClientSide({ name: f.name, base64: b64 });
            text = res.text || "";
          }
        }
        if (!text.trim()) throw new Error("Tệp không có nội dung văn bản.");
        document.getElementById("sysDutiesTextarea").value = text.trim();
        updateDutiesMetaLabel();
        markDirty();
        setStatus(`✅ Đã trích xuất "${f.name}" vào hồ sơ Chức năng nhiệm vụ. Bấm 'Lưu cài đặt' để ghi ra đĩa.`);
      } catch (err) {
        setStatus("❌ Không nạp được tệp nhiệm vụ: " + err.message, true);
      } finally {
        ev.target.value = "";
      }
    };
    document.getElementById("btnSysReloadServerDuties").onclick = async () => {
      const res = await PCDT.loadUnitDutiesFromServer(true);
      document.getElementById("sysDutiesTextarea").value = res.text || "";
      updateDutiesMetaLabel();
      markDirty();
      setStatus(res.loaded ? "🔄 Đã đọc lại từ config/chuc-nang-nhiem-vu.txt!" : "⚠️ Không đọc được file config/chuc-nang-nhiem-vu.txt.", !res.loaded);
    };

    // Tab 5 - Card 5: Quản lý Mẫu Prompt
    document.getElementById("sysPromptSelect").onchange = loadSelectedPromptToEditor;
    document.getElementById("btnSysNewPrompt").onclick = () => {
      sysCreatingNewPrompt = true;
      document.getElementById("sysPromptTitle").value = "";
      document.getElementById("sysPromptBloc").value = "pcdt";
      document.getElementById("sysPromptDocType").value = "Kế hoạch";
      document.getElementById("sysPromptSuffix").value = "KH-PCĐT";
      document.getElementById("sysPromptDirective").value = "";
      document.getElementById("sysPromptSystem").value = "Vai trò: Bạn là chuyên viên tham mưu Đơn vị.\nNhiệm vụ: ";
      document.getElementById("sysPromptTitle").focus();
      setStatus("Nhập thông tin Mẫu Prompt mới rồi bấm 'Lưu mẫu Prompt'.");
    };
    document.getElementById("btnSysSavePrompt").onclick = async () => {
      const title = document.getElementById("sysPromptTitle").value.trim();
      const systemPrompt = document.getElementById("sysPromptSystem").value.trim();
      if (!title || !systemPrompt) return setStatus("Vui lòng nhập đủ Tên mẫu và Nội dung System Prompt.", true);
      const selId = document.getElementById("sysPromptSelect").value;
      const entry = {
        id: sysCreatingNewPrompt || !selId ? "prm_" + Date.now().toString(36) : selId,
        bloc: document.getElementById("sysPromptBloc").value || "pcdt",
        title,
        docType: document.getElementById("sysPromptDocType").value.trim() || "Công văn",
        codeSuffix: document.getElementById("sysPromptSuffix").value.trim(),
        defaultDirective: document.getElementById("sysPromptDirective").value.trim(),
        systemPrompt
      };
      if (sysCreatingNewPrompt || !selId) sysPromptsDraft.push(entry);
      else sysPromptsDraft = sysPromptsDraft.map((p) => (p.id === selId ? entry : p));
      sysCreatingNewPrompt = false;
      renderPromptLibraryList(entry.id);
      markDirty();
      if (PCDT.AiComposerEngine) {
        const res = await PCDT.AiComposerEngine.savePromptTemplates(sysPromptsDraft);
        setStatus(res.savedToDisk ? "✅ Đã lưu Mẫu Prompt vào config/mau-prompt.json!" : "✅ Đã lưu Mẫu Prompt (trình duyệt).");
      }
    };
    document.getElementById("btnSysDeletePrompt").onclick = async () => {
      const selId = document.getElementById("sysPromptSelect").value;
      const p = sysPromptsDraft.find((x) => x.id === selId);
      if (!p) return;
      if (sysPromptsDraft.length <= 1) return setStatus("Không thể xóa mẫu cuối cùng.", true);
      if (!(await confirmDelete(`Mẫu Prompt "${p.title}"`))) return;
      sysPromptsDraft = sysPromptsDraft.filter((x) => x.id !== selId);
      renderPromptLibraryList();
      markDirty();
      if (PCDT.AiComposerEngine) await PCDT.AiComposerEngine.savePromptTemplates(sysPromptsDraft);
      setStatus(`Đã xóa mẫu "${p.title}".`);
    };
    document.getElementById("btnSysResetPrompts").onclick = async () => {
      const ok = await confirmDelete("các thay đổi và khôi phục 12 Mẫu Prompt mặc định ban đầu");
      if (!ok || !PCDT.AiComposerEngine) return;
      sysPromptsDraft = await PCDT.AiComposerEngine.resetDefaultPromptTemplates();
      await PCDT.AiComposerEngine.savePromptTemplates(sysPromptsDraft);
      renderPromptLibraryList();
      setStatus("↺ Đã khôi phục 12 Mẫu Prompt mặc định Đơn vị.");
    };

    // Tab 5 - Card 6: Bảo mật Ẩn danh 7 lớp
    ["sysShieldEnabled", "sysShieldForceLan", "sysShieldL1", "sysShieldL2", "sysShieldL3", "sysShieldL4", "sysShieldL5", "sysShieldL6", "sysShieldL7"]
      .forEach((id) => {
        document.getElementById(id).onchange = () => {
          if (PCDT.PrivacyShield) PCDT.PrivacyShield.saveShieldSettings(readShieldSettingsFromUI());
          markDirty();
        };
      });
    document.getElementById("btnSysTestShield").onclick = () => {
      if (!PCDT.PrivacyShield) return;
      const raw = document.getElementById("sysShieldTestInput").value || "";
      const override = { ...readShieldSettingsFromUI(), enabled: true, customRules: PCDT.PrivacyShield.getShieldSettings().customRules || [] };
      const res = PCDT.PrivacyShield.maskText(raw, null, override);
      const restored = PCDT.PrivacyShield.unmaskTextSmart(res.maskedText, res.session);
      document.getElementById("sysShieldTestOutput").textContent =
        `🔒 Gửi lên Cloud AI (${res.session.entries.length} mục đã khóa):\n${res.maskedText}\n🔓 Khôi phục về máy:\n${restored}`;
    };

    // Xuất / Nhập trọn gói Preset (.json)
    document.getElementById("btnSysExportPreset").onclick = () => {
      if (!PCDT.exportSystemPresetObject) return;
      const obj = PCDT.exportSystemPresetObject();
      const blob = new Blob(["\uFEFF" + JSON.stringify(obj, null, 2)], { type: "application/json;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `pcdt-preset-v3-${new Date().toISOString().slice(0, 10)}.json`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setStatus("📤 Đã xuất trọn gói Preset cấu hình hệ thống (.json)!");
    };
    document.getElementById("btnSysImportPreset").onclick = () => document.getElementById("sysPresetFileInput").click();
    document.getElementById("sysPresetFileInput").onchange = async (ev) => {
      const f = ev.target.files && ev.target.files[0];
      if (!f) return;
      try {
        const text = (await f.text()).replace(/^\uFEFF/, "").trim();
        const preset = JSON.parse(text);
        if (PCDT.importSystemPresetObject) await PCDT.importSystemPresetObject(preset);
        await initSystemSettings();
        isDirty = false;
        setStatus(`📥 Đã nhập trọn gói cấu hình từ "${f.name}"!`);
        sendToParent({ type: "SYSTEM_SETTINGS_SAVED", savedRulesToDisk: true });
      } catch (err) {
        setStatus("❌ Lỗi khi nhập Preset: " + err.message, true);
      } finally {
        ev.target.value = "";
      }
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
