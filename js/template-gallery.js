(function () {
  const PCDT = (window.PCDT = window.PCDT || {});

  const APPROVER_ROLES = [
    "Bí thư Đảng ủy",
    "Giám đốc",
    "Phó Giám đốc",
    "Chủ tịch Công đoàn",
    "Bí thư Đoàn Thanh niên"
  ];
  const SPECIALIST_STORAGE_KEY = "pcdt_last_specialist_name_v1";
  const SIGN_BLANKS_STORAGE_KEY = "pcdt_last_sign_blanks_v1";
  const APPROVAL_BLANKS_STORAGE_KEY = "pcdt_last_approval_blanks_v1";
  const OPT_NONE = "__NONE__";
  const OPT_MANUAL = "__MANUAL__";

  let mode = "gallery"; // gallery | single | internal | approval | header | signature
  let activeGroup = "all";
  let selectedCode = "BM2";

  // State: danh sách Lãnh đạo phê duyệt độc lập (mode=approval)
  let approvalOnlyList = [];

  // State: cấu hình Tờ trình / Báo cáo nội bộ (BM19-BM23)
  let intDocHeading = "TỜ TRÌNH";
  let intDeptsList = [];
  let intSpecialistEnabled = false;
  let intSpecialistName = "";
  let intApproversList = [];

  // State: 5 nhóm tổ chức (pcdt | dang | congdoan | doan | team) dùng chung cho Header, Chữ ký & Tạo Mẫu VB
  let stdOrgGroup = "pcdt"; // pcdt | dang | congdoan | doan | team
  let stdProfileId = "pcdt";
  let stdLevelId = "company";
  let stdUnitId = "vp";
  let stdSignerRoleKey = "gd";
  let stdChairRoleKey = "gd";
  // Danh sách thành viên Tổ & cấu hình bố cục (mỗi mục: { id, checked, teamRole, deptSlug, deptRole, wordTitle, name, honorific, isAdhoc })
  let stdTeamSignMembers = [];
  let stdTeamLayout = "grid2"; // grid2 (Tổ Thẩm định) | split2 (Tổ Chuyên gia)
  let stdTeamShowHeading = true;
  let stdTeamHeadingText = "";
  let galDirty = false;
  let activeGalModalResolve = null;

  function markGalDirty() {
    galDirty = true;
  }

  function closeGalModal(val = null) {
    const bd = document.getElementById("galModalBackdrop");
    if (bd) bd.style.display = "none";
    const fn = activeGalModalResolve;
    activeGalModalResolve = null;
    if (fn) fn(val);
  }

  function openGalModal({ title = "Xác nhận", message = "", buttons = [] }) {
    return new Promise((resolve) => {
      const bd = document.getElementById("galModalBackdrop");
      const tEl = document.getElementById("galModalTitle");
      const mEl = document.getElementById("galModalMsg");
      const aEl = document.getElementById("galModalActions");
      if (!bd || !tEl || !mEl || !aEl) { resolve(null); return; }
      activeGalModalResolve = resolve;
      tEl.textContent = title;
      mEl.textContent = message;
      aEl.innerHTML = "";
      buttons.forEach((b) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = b.className || "btn";
        btn.textContent = b.label;
        btn.onclick = () => closeGalModal(b.value);
        aEl.appendChild(btn);
      });
      bd.style.display = "flex";
    });
  }

  async function confirmGalDelete(itemDesc) {
    const res = await openGalModal({
      title: "⚠️ Xác nhận xóa",
      message: `Bạn có chắc chắn muốn xóa "${itemDesc}" khỏi danh sách không?`,
      buttons: [
        { label: "↩️ Hủy", value: false, className: "btn" },
        { label: "🗑️ Xác nhận xóa", value: true, className: "btn btn-remove-row" }
      ]
    });
    return res === true;
  }

  async function persistCurrentTeamOrderPrefs(showFeedback = false) {
    if ((stdOrgGroup !== "team" && stdLevelId !== "team") || !stdUnitId || !PCDT.saveTeamSignatureConfigAndPersist) return false;
    const res = await PCDT.saveTeamSignatureConfigAndPersist(stdUnitId, {
      layout: stdTeamLayout,
      showHeading: stdTeamShowHeading,
      headingText: stdTeamHeadingText,
      members: stdTeamSignMembers
    });
    galDirty = false;
    if (showFeedback) {
      const st = document.getElementById("galStatus");
      if (st) {
        st.textContent = res && res.savedToDisk
          ? "✅ Đã lưu thứ tự vị trí, đề mục & kiểu bố cục cho Tổ này xuống CSV!"
          : "✅ Đã nhớ thứ tự vị trí & kiểu bố cục cho Tổ này!";
      }
    }
    return true;
  }

  async function requestCloseGalDialog() {
    const buttons = [
      { label: "↩️ Ở lại", value: "stay", className: "btn" },
      { label: galDirty ? "🚪 Thoát không lưu" : "🚪 Đóng cửa sổ", value: "discard", className: galDirty ? "btn btn-remove-row" : "btn btn-primary" }
    ];
    if (galDirty && (stdOrgGroup === "team" || stdLevelId === "team")) {
      buttons.push({ label: "💾 Lưu vị trí Tổ & Thoát", value: "save", className: "btn btn-primary" });
    }
    const choice = await openGalModal({
      title: galDirty ? "⚠️ Bạn có thay đổi chưa lưu" : "Đóng Thư viện Mẫu",
      message: galDirty
        ? ((stdOrgGroup === "team" || stdLevelId === "team")
            ? "Bạn đã chỉnh sửa thứ tự/thành viên hoặc bố cục của Tổ nhưng chưa lưu hoặc chèn vào Word.\nBạn muốn xử lý thế nào?"
            : "Bạn đang chỉnh sửa biểu mẫu chưa chèn vào Word.\nBạn có muốn thoát không?")
        : "Bạn có chắc chắn muốn đóng cửa sổ này?",
      buttons
    });
    if (choice === "save") {
      await persistCurrentTeamOrderPrefs(false);
      sendToParent({ type: "CLOSE_DIALOG" });
    } else if (choice === "discard") {
      galDirty = false;
      sendToParent({ type: "CLOSE_DIALOG" });
    }
  }

  function esc(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function highlightRedPlaceholdersHtml(str) {
    return esc(str).replace(/(\[[^\[\]]+\])/g, '<span class="ph-red">$1</span>');
  }

  function normText(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/uỷ/g, "ủy")
      .replace(/Uỷ/g, "Ủy")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function sendToParent(obj) {
    const str = JSON.stringify(obj);
    if (typeof Office !== "undefined" && Office.context && Office.context.ui && typeof Office.context.ui.messageParent === "function") {
      Office.context.ui.messageParent(str);
    } else if (obj && obj.type === "CLOSE_DIALOG") {
      window.close();
    }
  }

  function loadStoredNumber(key, fallback, minVal, maxVal) {
    try {
      const raw = Number(localStorage.getItem(key));
      if (Number.isFinite(raw) && raw >= minVal && raw <= maxVal) return raw;
    } catch (_e) {}
    return fallback;
  }

  function saveStoredNumber(key, val, minVal, maxVal) {
    try {
      const n = Number(val);
      if (Number.isFinite(n) && n >= minVal && n <= maxVal) {
        localStorage.setItem(key, String(n));
      }
    } catch (_e) {}
  }

  function loadSavedSpecialistName() {
    try {
      return localStorage.getItem(SPECIALIST_STORAGE_KEY) || "";
    } catch (_e) {
      return "";
    }
  }

  function saveSpecialistName(name) {
    try {
      localStorage.setItem(SPECIALIST_STORAGE_KEY, String(name || "").trim());
    } catch (_e) {}
  }

  // =========================================================================
  // 1. BỘ LỌC NGƯỜI KÝ & LÃNH ĐẠO TỪ DANH BẠ THỐNG NHẤT
  // =========================================================================
  function isDeputySignerRecord(rec) {
    const combined = normText(`${rec.title || ""} ${rec.approvalTitle || ""}`);
    return combined.includes("phó") || combined.includes("kt.");
  }

  function getApproverNamesByRole(roleLabel) {
    const target = normText(roleLabel);
    const list = PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : [];
    const seen = new Set();
    const names = [];
    list.forEach((s) => {
      if (s.deptCode) return;
      const appTitle = normText(s.approvalTitle || "");
      const matched =
        appTitle === target ||
        (target === "bí thư đảng ủy" && appTitle === "bí thư đảng ủy") ||
        (target === "chủ tịch công đoàn" && appTitle === "chủ tịch công đoàn") ||
        (target === "bí thư đoàn thanh niên" && appTitle.includes("bí thư đoàn") && !appTitle.includes("phó"));
      if (matched) {
        const cleanName = String(s.name || "").trim();
        if (cleanName && !seen.has(cleanName)) {
          seen.add(cleanName);
          names.push(cleanName);
        }
      }
    });
    return names;
  }

  function getDeptSignerNamesByRole(slug, roleType) {
    const signers = PCDT.getDeptSigners ? PCDT.getDeptSigners(slug) : [];
    const seen = new Set();
    const names = [];
    signers.forEach((s) => {
      const isDeputy = isDeputySignerRecord(s);
      if ((roleType === "pho" && isDeputy) || (roleType === "truong" && !isDeputy)) {
        const nm = String(s.name || "").trim();
        if (nm && !seen.has(nm)) {
          seen.add(nm);
          names.push(nm);
        }
      }
    });
    return names;
  }

  function getNamesByRoleSpec(spec) {
    if (!spec) return [];
    const list = PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : [];
    if (spec.group === "team" && spec.deptCode) {
      const targetApp = normText(spec.approvalTitle || spec.label);
      const seen = new Set();
      const names = [];
      list.forEach((s) => {
        if (s.group === "team" && s.deptCode === spec.deptCode && normText(s.approvalTitle || "") === targetApp) {
          const nm = String(s.name || "").trim();
          if (nm && !seen.has(nm)) {
            seen.add(nm);
            names.push(nm);
          }
        }
      });
      return names;
    }
    if (spec.deptCode) {
      const isDep = isDeputySignerRecord({ title: spec.issuingTitle, approvalTitle: spec.approvalTitle });
      return getDeptSignerNamesByRole(spec.deptCode, isDep ? "pho" : "truong");
    }
    const target = normText(spec.approvalTitle || spec.label);
    const seen = new Set();
    const names = [];
    list.forEach((s) => {
      if (s.deptCode) return;
      if (normText(s.approvalTitle || "") === target) {
        const nm = String(s.name || "").trim();
        if (nm && !seen.has(nm)) {
          seen.add(nm);
          names.push(nm);
        }
      }
    });
    return names;
  }

  function createApproverItem(roleLabel) {
    const validRole = APPROVER_ROLES.find((r) => normText(r) === normText(roleLabel)) || "Giám đốc";
    const names = getApproverNamesByRole(validRole);
    if (names.length > 0) {
      return { role: validRole, nameMode: "dir", selectedName: names[0], manualName: "" };
    }
    return { role: validRole, nameMode: "manual", selectedName: "", manualName: "" };
  }

  function getApproverResolved(item) {
    const role = item.role || "Giám đốc";
    if (item.nameMode === "none") return { role, name: "", isManual: false };
    if (item.nameMode === "manual") return { role, name: String(item.manualName || "").trim(), isManual: true };
    return { role, name: String(item.selectedName || "").trim(), isManual: false };
  }

  function pickNextApproverRole(existingList) {
    const last = existingList[existingList.length - 1];
    if (last && normText(last.role) === "phó giám đốc") return "Giám đốc";
    if (last && normText(last.role) === "giám đốc") return "Phó Giám đốc";
    const used = new Set(existingList.map((x) => normText(x.role)));
    const unused = APPROVER_ROLES.find((r) => !used.has(normText(r)));
    return unused || "Phó Giám đốc";
  }

  function renderApproverListUI(containerId, listRef, onUpdateCb) {
    const container = document.getElementById(containerId);
    if (!container) return;
    container.innerHTML = "";

    listRef.forEach((item, idx) => {
      const names = getApproverNamesByRole(item.role);
      if (item.nameMode === "dir" && !names.includes(item.selectedName)) {
        if (names.length > 0) {
          item.selectedName = names[0];
        } else {
          item.nameMode = "manual";
          item.selectedName = "";
        }
      }

      const box = document.createElement("div");
      box.className = "dept-box";

      const hdr = document.createElement("div");
      hdr.className = "dept-box-hdr";
      const titleSpan = document.createElement("span");
      titleSpan.textContent = `Lãnh đạo phê duyệt ${idx + 1}`;
      hdr.appendChild(titleSpan);

      if (listRef.length > 1) {
        const delBtn = document.createElement("button");
        delBtn.type = "button";
        delBtn.className = "btn-remove-row";
        delBtn.textContent = "✕ Xóa";
        delBtn.onclick = async () => {
          const ok = await confirmGalDelete(`Lãnh đạo phê duyệt ${idx + 1} (${item.role || ""})`);
          if (!ok) return;
          listRef.splice(idx, 1);
          renderApproverListUI(containerId, listRef, onUpdateCb);
          if (onUpdateCb) onUpdateCb();
        };
        hdr.appendChild(delBtn);
      }
      box.appendChild(hdr);

      const grid = document.createElement("div");
      grid.className = "grid-2";

      const colRole = document.createElement("div");
      const lblRole = document.createElement("label");
      lblRole.textContent = "Chức danh:";
      const selRole = document.createElement("select");
      APPROVER_ROLES.forEach((r) => {
        const opt = document.createElement("option");
        opt.value = r;
        opt.textContent = r;
        selRole.appendChild(opt);
      });
      selRole.value = item.role;
      selRole.onchange = () => {
        item.role = selRole.value;
        const nextNames = getApproverNamesByRole(item.role);
        if (nextNames.length > 0) {
          item.nameMode = "dir";
          item.selectedName = nextNames[0];
        } else {
          item.nameMode = "manual";
          item.selectedName = "";
        }
        renderApproverListUI(containerId, listRef, onUpdateCb);
        if (onUpdateCb) onUpdateCb();
      };
      colRole.appendChild(lblRole);
      colRole.appendChild(selRole);

      const colName = document.createElement("div");
      const lblName = document.createElement("label");
      lblName.textContent = "Họ và tên:";
      const selName = document.createElement("select");

      names.forEach((nm) => {
        const opt = document.createElement("option");
        opt.value = nm;
        opt.textContent = nm;
        selName.appendChild(opt);
      });
      const optNone = document.createElement("option");
      optNone.value = OPT_NONE;
      optNone.textContent = "— Không ghi tên (chỉ ghi chức danh) —";
      selName.appendChild(optNone);

      const optManual = document.createElement("option");
      optManual.value = OPT_MANUAL;
      optManual.textContent = "✏️ Nhập tay họ tên khác...";
      selName.appendChild(optManual);

      if (item.nameMode === "none") selName.value = OPT_NONE;
      else if (item.nameMode === "manual") selName.value = OPT_MANUAL;
      else selName.value = item.selectedName;

      const manualInp = document.createElement("input");
      manualInp.type = "text";
      manualInp.className = "manual-name-inp";
      manualInp.placeholder = "Nhập họ tên (tự lưu vào danh bạ)...";
      manualInp.value = item.manualName || "";
      manualInp.style.display = item.nameMode === "manual" ? "block" : "none";

      selName.onchange = () => {
        if (selName.value === OPT_NONE) {
          item.nameMode = "none";
          manualInp.style.display = "none";
        } else if (selName.value === OPT_MANUAL) {
          item.nameMode = "manual";
          manualInp.style.display = "block";
          manualInp.focus();
        } else {
          item.nameMode = "dir";
          item.selectedName = selName.value;
          manualInp.style.display = "none";
        }
        if (onUpdateCb) onUpdateCb();
      };

      manualInp.oninput = () => {
        item.manualName = manualInp.value;
        if (onUpdateCb) onUpdateCb();
      };

      colName.appendChild(lblName);
      colName.appendChild(selName);
      colName.appendChild(manualInp);

      grid.appendChild(colRole);
      grid.appendChild(colName);
      box.appendChild(grid);
      container.appendChild(box);
    });
  }

  // =========================================================================
  // 2. BỘ CHỌN 5 NHÓM TỔ CHỨC, THÀNH PHẦN KÝ & NƠI NHẬN (HEADER, CHỮ KÝ, MẪU)
  // =========================================================================
  function getStandardRoleChoicesForContext(orgGroup, profileId, levelId, unitId) {
    const catalog = PCDT.getSignerRoleCatalog ? PCDT.getSignerRoleCatalog() : [];
    let base = [];
    if (profileId === "pcdt") {
      if (levelId === "dept" || levelId === "unit") {
        const slug = String(unitId || "vp").replace(/^dept_/i, "").toLowerCase();
        base = catalog.filter((r) => r.group === "dept" && r.deptCode === slug);
      } else {
        base = catalog.filter((r) => r.key === "gd" || r.key === "pgd");
      }
    } else if (profileId === "dang") {
      base = catalog.filter((r) => r.khoi === "dang");
    } else if (profileId === "congdoan") {
      base = catalog.filter((r) => r.khoi === "congdoan");
    } else if (profileId === "doan") {
      base = catalog.filter((r) => r.khoi === "doan");
    } else {
      base = catalog.filter((r) => r.key === "gd" || r.key === "pgd");
    }

    // Bổ sung tự động mọi chức danh tùy chỉnh mà người dùng tự nhập trong Danh bạ người ký CSV
    const seenApp = new Set(base.map((r) => normText(r.approvalTitle || r.label)));
    const allSigners = PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : [];
    const curSlug = String(unitId || "").replace(/^dept_/i, "").toLowerCase();
    allSigners.forEach((s) => {
      if (s.group === "team") return;
      const matchesContext =
        profileId === "pcdt"
          ? levelId === "dept" || levelId === "unit"
            ? s.group === "dept" && s.deptCode === curSlug
            : s.group === "approver" && s.khoi === "pcdt"
          : s.khoi === profileId;
      if (!matchesContext) return;
      const appTitle = String(s.approvalTitle || "").trim();
      if (!appTitle || seenApp.has(normText(appTitle))) return;
      seenApp.add(normText(appTitle));
      base.push({
        key: `dyn_${s.id}`,
        label: appTitle,
        group: s.group,
        khoi: s.khoi,
        deptCode: s.deptCode || "",
        approvalTitle: appTitle,
        issuingTitle: s.title || appTitle.toUpperCase()
      });
    });

    if (base.length === 0) {
      base = catalog.filter((r) => r.key === "gd" || r.key === "pgd");
    }
    return base;
  }

  function populateNameDropdownFromSpec(selEl, manualInp, spec) {
    if (!selEl) return;
    const names = getNamesByRoleSpec(spec);
    selEl.innerHTML = "";
    names.forEach((nm) => {
      const opt = document.createElement("option");
      opt.value = nm;
      opt.textContent = nm;
      selEl.appendChild(opt);
    });
    const optNone = document.createElement("option");
    optNone.value = OPT_NONE;
    optNone.textContent = "— Không ghi tên —";
    selEl.appendChild(optNone);

    const optManual = document.createElement("option");
    optManual.value = OPT_MANUAL;
    optManual.textContent = "✏️ Nhập tay họ tên khác...";
    selEl.appendChild(optManual);

    if (names.length > 0) {
      selEl.value = names[0];
      if (manualInp) {
        manualInp.style.display = "none";
        manualInp.value = "";
      }
    } else {
      selEl.value = OPT_MANUAL;
      if (manualInp) {
        manualInp.style.display = "block";
        manualInp.value = "";
      }
    }
  }

  function readNameDropdownValue(selEl, manualInp) {
    if (!selEl) return { name: "", isManual: false };
    if (selEl.value === OPT_NONE) return { name: "", isManual: false };
    if (selEl.value === OPT_MANUAL) return { name: String((manualInp && manualInp.value) || "").trim(), isManual: true };
    return { name: String(selEl.value || "").trim(), isManual: false };
  }

  function populateStdLevelsForGroup(orgGrp, preferredLvl) {
    const lvlWrap = document.getElementById("stdLevelWrap");
    const lvlSel = document.getElementById("stdLevelSel");
    const unitLbl = document.getElementById("stdUnitLabel");
    if (!lvlSel) return;

    if (orgGrp === "team") {
      stdProfileId = "pcdt";
      stdLevelId = "team";
      if (lvlWrap) lvlWrap.style.display = "none";
      if (unitLbl) unitLbl.textContent = "Chọn Tổ trực thuộc Công ty:";
      return;
    }

    stdProfileId = orgGrp;
    if (lvlWrap) lvlWrap.style.display = "block";
    if (unitLbl) unitLbl.textContent = orgGrp === "pcdt" ? "Phòng / Đơn vị soạn thảo:" : "Đơn vị ban hành:";

    const def = PCDT.getProfileDefinition ? PCDT.getProfileDefinition(stdProfileId) : { levels: [{ id: "company", label: "Cấp Công ty" }] };
    const levels = (def.levels || []).slice();
    lvlSel.innerHTML = "";
    levels.forEach((l) => {
      const opt = document.createElement("option");
      opt.value = l.id;
      opt.textContent = l.label;
      lvlSel.appendChild(opt);
    });
    stdLevelId = levels.some((l) => l.id === preferredLvl) ? preferredLvl : (levels[0] ? levels[0].id : "company");
    lvlSel.value = stdLevelId;
  }

  function populateStdUnits(pid, lvl, preferredUid) {
    const sel = document.getElementById("stdUnitSel");
    if (!sel) return;
    const options = PCDT.getUnitOptionsForLevel ? PCDT.getUnitOptionsForLevel(pid, lvl) : [];
    sel.innerHTML = "";
    options.forEach((o) => {
      const opt = document.createElement("option");
      opt.value = o.id;
      opt.textContent = o.label;
      sel.appendChild(opt);
    });
    if (options.some((o) => o.id === preferredUid)) {
      stdUnitId = preferredUid;
    } else if (options.length > 0) {
      stdUnitId = options[0].id;
    } else {
      stdUnitId = "";
    }
    sel.value = stdUnitId;
  }

  function populateTeamSignLabelDatalist() {
    const dl = document.getElementById("stdTeamLabelDatalist");
    if (!dl) return;
    dl.innerHTML = "";
    const labels = PCDT.getSavedTeamSignLabels ? PCDT.getSavedTeamSignLabels() : [];
    labels.forEach((lbl) => {
      const o = document.createElement("option");
      o.value = lbl;
      dl.appendChild(o);
    });
  }

  function loadTeamSignMembersFromDirectory(teamId) {
    const teams = PCDT.getCompanyTeams ? PCDT.getCompanyTeams() : [];
    const curTeam = teams.find((t) => t.id === teamId);
    stdTeamLayout = (curTeam && curTeam.layout) || (/chuyên\s+gia/i.test(curTeam?.name || "") ? "split2" : "grid2");
    stdTeamShowHeading = curTeam && typeof curTeam.showHeading === "boolean" ? curTeam.showHeading : stdTeamLayout === "grid2";
    stdTeamHeadingText = (curTeam && curTeam.headingText) || (curTeam ? `${curTeam.name}./.` : "TỔ THẨM ĐỊNH./.");

    const saved = PCDT.getTeamSigners ? PCDT.getTeamSigners(teamId) : [];
    if (saved.length > 0) {
      const hasExplicitOrd = saved.some((s) => {
        const m = PCDT.parseTeamMemberMeta ? PCDT.parseTeamMemberMeta(s.note) : { order: null };
        return m.order !== null;
      });
      stdTeamSignMembers = saved.map((s) => {
        const meta = PCDT.parseTeamMemberMeta ? PCDT.parseTeamMemberMeta(s.note) : { srcDept: "", srcRole: "", honorific: "Ông" };
        return {
          id: s.id || "",
          checked: true,
          teamRole: s.approvalTitle || "Thành viên",
          deptSlug: meta.srcDept || "dt",
          deptRole: meta.srcRole || "",
          wordTitle: (s.title || "").replace(/\r?\n/g, " / ").trim(),
          name: s.name || "",
          honorific: meta.honorific || "Ông",
          isAdhoc: false
        };
      });
      // Mặc định Kiểu 1 (Lưới 2 cột Tổ Thẩm định) khi chưa sắp thủ công: đặt Tổ trưởng ở vị trí cuối cùng bên phải (như Ảnh 2)
      if (!hasExplicitOrd && stdTeamLayout === "grid2" && stdTeamSignMembers.length >= 2) {
        const leadIdx = stdTeamSignMembers.findIndex((m) => /tổ\s+trưởng|chủ\s+tịch/i.test(m.teamRole));
        if (leadIdx >= 0 && leadIdx !== stdTeamSignMembers.length - 1) {
          const [lead] = stdTeamSignMembers.splice(leadIdx, 1);
          stdTeamSignMembers.push(lead);
        }
      }
    } else {
      const defSlug = (curTeam && curTeam.deptSlug) || "dt";
      const sources = PCDT.getTeamMemberSourceOptions ? PCDT.getTeamMemberSourceOptions() : (PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : []);
      const uObj = sources.find((u) => u.slug === defSlug) || sources[0];
      const deptSigners = uObj && uObj.slug === "ktt"
        ? (PCDT.getSignersByOrgGroup ? PCDT.getSignersByOrgGroup("ktt") : [])
        : (PCDT.getDeptSigners ? PCDT.getDeptSigners(uObj ? uObj.slug : "dt") : []);
      const firstNamed = deptSigners.find((d) => String(d.name || "").trim()) || deptSigners[0];
      const rawRole = (firstNamed && firstNamed.approvalTitle) || "Trưởng phòng";
      const wordTitle = PCDT.buildShortTeamSignTitle
        ? PCDT.buildShortTeamSignTitle(rawRole, uObj ? uObj.slug : "dt", uObj ? uObj.name : "", uObj ? uObj.code : "", "Tổ trưởng").replace(/\r?\n/g, " / ")
        : "TỔ TRƯỞNG / TP. QLĐT";
      stdTeamSignMembers = [{
        id: "",
        checked: true,
        teamRole: "Tổ trưởng",
        deptSlug: uObj ? uObj.slug : "dt",
        deptRole: rawRole,
        wordTitle,
        name: (firstNamed && firstNamed.name) || "",
        honorific: "Ông",
        isAdhoc: true
      }];
    }
    populateTeamSignLabelDatalist();
  }

  function renderTeamSignMembersUI() {
    const wrap = document.getElementById("stdTeamMembersSignWrap");
    const regWrap = document.getElementById("stdRegularSignerWrap");
    const container = document.getElementById("stdTeamSignListContainer");
    if (!wrap || !container) return;

    const isTeamSignMode = (stdOrgGroup === "team" || stdLevelId === "team") && mode !== "header" && !(selectedCode === "BM12" && mode !== "signature");
    wrap.style.display = isTeamSignMode ? "block" : "none";
    if (regWrap && mode !== "header" && !(selectedCode === "BM12" && mode !== "signature")) {
      regWrap.style.display = isTeamSignMode ? "none" : "block";
    }
    if (!isTeamSignMode) return;

    // Đồng bộ nút kiểu bố cục & dòng tiêu đề Tổ
    const bGrid = document.getElementById("btnTeamLayGrid2");
    const bSplit = document.getElementById("btnTeamLaySplit2");
    if (bGrid) bGrid.classList.toggle("active", stdTeamLayout === "grid2");
    if (bSplit) bSplit.classList.toggle("active", stdTeamLayout === "split2");
    const headWrap = document.getElementById("stdTeamHeadingWrap");
    if (headWrap) headWrap.style.display = stdTeamLayout === "grid2" ? "block" : "none";
    const chkHead = document.getElementById("chkTeamShowHeading");
    if (chkHead) chkHead.checked = stdTeamShowHeading;
    const inpHead = document.getElementById("stdTeamHeadingText");
    if (inpHead) {
      inpHead.value = stdTeamHeadingText;
      inpHead.style.display = stdTeamShowHeading ? "block" : "none";
    }

    const sources = PCDT.getTeamMemberSourceOptions
      ? PCDT.getTeamMemberSourceOptions()
      : (PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : []);
    container.innerHTML = "";

    stdTeamSignMembers.forEach((mem, idx) => {
      const rowBox = document.createElement("div");
      rowBox.style.cssText = "border:1px solid #cbd5e1;background:#fff;border-radius:7px;padding:8px 10px;margin-bottom:7px;";

      const hdr = document.createElement("div");
      hdr.className = "dept-box-hdr";
      hdr.style.marginBottom = "6px";

      const leftGrp = document.createElement("div");
      leftGrp.style.cssText = "display:flex;align-items:center;gap:6px;flex-wrap:wrap;";

      const chk = document.createElement("input");
      chk.type = "checkbox";
      chk.style.width = "auto";
      chk.checked = mem.checked;
      chk.onchange = () => {
        mem.checked = chk.checked;
        markGalDirty();
        updateTemplatePreview();
      };
      const posSpan = document.createElement("span");
      posSpan.style.cssText = "font-size:11px;font-weight:800;color:#64748b;";
      posSpan.textContent = `#${idx + 1}`;

      const roleSel = document.createElement("select");
      roleSel.style.cssText = "width:auto;padding:2px 6px;font-size:11px;font-weight:700;color:#0f766e;";
      ["Tổ trưởng", "Tổ phó", "Thành viên", "Thư ký"].forEach((r) => {
        const o = document.createElement("option");
        o.value = r;
        o.textContent = r;
        roleSel.appendChild(o);
      });
      if (!["Tổ trưởng", "Tổ phó", "Thành viên", "Thư ký"].includes(mem.teamRole)) {
        const o = document.createElement("option");
        o.value = mem.teamRole || "Thành viên";
        o.textContent = mem.teamRole || "Thành viên";
        roleSel.appendChild(o);
      }
      roleSel.value = mem.teamRole || "Thành viên";
      roleSel.onchange = () => {
        mem.teamRole = roleSel.value;
        const uObj = sources.find((u) => u.slug === mem.deptSlug);
        if (PCDT.buildShortTeamSignTitle && uObj) {
          mem.wordTitle = PCDT.buildShortTeamSignTitle(mem.deptRole || "Trưởng phòng", uObj.slug, uObj.name, uObj.code, mem.teamRole).replace(/\r?\n/g, " / ");
        }
        markGalDirty();
        renderTeamSignMembersUI();
        updateTemplatePreview();
      };

      leftGrp.appendChild(chk);
      leftGrp.appendChild(posSpan);
      leftGrp.appendChild(roleSel);
      hdr.appendChild(leftGrp);

      const actGrp = document.createElement("div");
      actGrp.style.cssText = "display:flex;align-items:center;gap:4px;";

      const upBtn = document.createElement("button");
      upBtn.type = "button";
      upBtn.className = "btn-remove-row";
      upBtn.style.cssText = "color:#1d5bd6;border-color:#bfdbfe;padding:2px 6px;";
      upBtn.textContent = "▲";
      upBtn.title = "Đưa lên trước";
      upBtn.disabled = idx === 0;
      upBtn.onclick = () => {
        if (idx <= 0) return;
        const tmp = stdTeamSignMembers[idx - 1];
        stdTeamSignMembers[idx - 1] = stdTeamSignMembers[idx];
        stdTeamSignMembers[idx] = tmp;
        markGalDirty();
        renderTeamSignMembersUI();
        updateTemplatePreview();
      };

      const dnBtn = document.createElement("button");
      dnBtn.type = "button";
      dnBtn.className = "btn-remove-row";
      dnBtn.style.cssText = "color:#1d5bd6;border-color:#bfdbfe;padding:2px 6px;";
      dnBtn.textContent = "▼";
      dnBtn.title = "Đưa xuống sau";
      dnBtn.disabled = idx === stdTeamSignMembers.length - 1;
      dnBtn.onclick = () => {
        if (idx >= stdTeamSignMembers.length - 1) return;
        const tmp = stdTeamSignMembers[idx + 1];
        stdTeamSignMembers[idx + 1] = stdTeamSignMembers[idx];
        stdTeamSignMembers[idx] = tmp;
        markGalDirty();
        renderTeamSignMembersUI();
        updateTemplatePreview();
      };

      actGrp.appendChild(upBtn);
      actGrp.appendChild(dnBtn);

      if (stdTeamSignMembers.length > 1) {
        const del = document.createElement("button");
        del.type = "button";
        del.className = "btn-remove-row";
        del.textContent = "✕ Xóa";
        del.onclick = async () => {
          const ok = await confirmGalDelete(`${mem.wordTitle || mem.teamRole}: ${mem.name || "(chưa tên)"}`);
          if (!ok) return;
          stdTeamSignMembers.splice(idx, 1);
          markGalDirty();
          renderTeamSignMembersUI();
          updateTemplatePreview();
        };
        actGrp.appendChild(del);
      }
      hdr.appendChild(actGrp);
      rowBox.appendChild(hdr);

      const grid = document.createElement("div");
      grid.className = "grid-3";

      // Cột 1: Chọn Kế toán trưởng / Phòng Ban
      const c1 = document.createElement("div");
      const l1 = document.createElement("label");
      l1.textContent = "Phòng / Ban / KTT:";
      const sDept = document.createElement("select");
      sources.forEach((u) => {
        const o = document.createElement("option");
        o.value = u.slug;
        o.textContent = u.slug === "ktt" ? "💼 KẾ TOÁN TRƯỞNG" : `${u.name} (/${u.code})`;
        sDept.appendChild(o);
      });
      if (sources.some((u) => u.slug === mem.deptSlug)) sDept.value = mem.deptSlug;
      sDept.onchange = () => {
        mem.deptSlug = sDept.value;
        const uObj = sources.find((u) => u.slug === mem.deptSlug);
        const deptSigners = mem.deptSlug === "ktt"
          ? (PCDT.getSignersByOrgGroup ? PCDT.getSignersByOrgGroup("ktt") : [])
          : (PCDT.getDeptSigners ? PCDT.getDeptSigners(mem.deptSlug) : []);
        const firstNamed = deptSigners.find((d) => String(d.name || "").trim()) || deptSigners[0];
        const rawRole = (firstNamed && firstNamed.approvalTitle) || (mem.deptSlug === "ktt" ? "Kế toán trưởng" : "Trưởng phòng");
        mem.deptRole = rawRole;
        mem.wordTitle = PCDT.buildShortTeamSignTitle
          ? PCDT.buildShortTeamSignTitle(rawRole, mem.deptSlug, uObj ? uObj.name : "", uObj ? uObj.code : "", mem.teamRole).replace(/\r?\n/g, " / ")
          : rawRole.toUpperCase();
        mem.name = (firstNamed && firstNamed.name) || "";
        markGalDirty();
        renderTeamSignMembersUI();
        updateTemplatePreview();
      };
      c1.appendChild(l1);
      c1.appendChild(sDept);

      // Cột 2: Đề mục viết tắt in trên Word (hỗ trợ chọn gợi ý & dấu / để xuống 2 dòng như TỔ TRƯỞNG / TP. QLĐT)
      const c2 = document.createElement("div");
      const l2 = document.createElement("label");
      l2.textContent = stdTeamLayout === "split2" ? "Danh xưng (Ông/Bà):" : "Đề mục in trên tên (/ = xuống dòng):";
      if (stdTeamLayout === "split2") {
        const sHon = document.createElement("select");
        ["Ông", "Bà"].forEach((h) => {
          const o = document.createElement("option");
          o.value = h;
          o.textContent = h;
          sHon.appendChild(o);
        });
        sHon.value = mem.honorific || "Ông";
        sHon.onchange = () => {
          mem.honorific = sHon.value;
          markGalDirty();
          updateTemplatePreview();
        };
        c2.appendChild(l2);
        c2.appendChild(sHon);
      } else {
        const inpTitle = document.createElement("input");
        inpTitle.type = "text";
        inpTitle.setAttribute("list", "stdTeamLabelDatalist");
        inpTitle.value = mem.wordTitle || "";
        inpTitle.placeholder = "VD: TP. QLĐT, TP. KỸ THUẬT, THIẾT LẬP";
        inpTitle.oninput = () => {
          mem.wordTitle = inpTitle.value;
          markGalDirty();
          updateTemplatePreview();
        };
        c2.appendChild(l2);
        c2.appendChild(inpTitle);
      }

      // Cột 3: Họ và tên
      const c3 = document.createElement("div");
      const l3 = document.createElement("label");
      l3.textContent = "Họ và tên:";
      const inpName = document.createElement("input");
      inpName.type = "text";
      inpName.value = mem.name || "";
      inpName.placeholder = "VD: Nguyễn Văn A";
      inpName.oninput = () => {
        mem.name = inpName.value;
        markGalDirty();
        updateTemplatePreview();
      };
      c3.appendChild(l3);
      c3.appendChild(inpName);

      grid.appendChild(c1);
      grid.appendChild(c2);
      grid.appendChild(c3);
      rowBox.appendChild(grid);
      container.appendChild(rowBox);
    });
  }

  function collectActiveTeamSignersForWord() {
    if (stdOrgGroup !== "team" && stdLevelId !== "team") return null;
    const active = stdTeamSignMembers
      .filter((m) => m.checked && (String(m.wordTitle || "").trim() || String(m.name || "").trim()))
      .map((m) => ({
        title: String(m.wordTitle || "THÀNH VIÊN").replace(/\s*\/\s*/g, "\n").trim().toUpperCase(),
        name: String(m.name || "").trim(),
        teamRole: m.teamRole || "Thành viên",
        honorific: m.honorific || "Ông"
      }));
    if (active.length === 0) return null;

    const teams = PCDT.getCompanyTeams ? PCDT.getCompanyTeams() : [];
    const curTeam = teams.find((t) => t.id === stdUnitId);
    const teamName = (curTeam && curTeam.name) || "TỔ THẨM ĐỊNH";
    const recTxt = (document.getElementById("stdRecipientsText")?.value || "").trim();
    const colsPerRow = Number(document.getElementById("stdTeamColsSel")?.value || (curTeam && curTeam.colsPerRow) || 2) || 2;
    const leaderAtBottom = document.getElementById("chkTeamLeaderBottom")
      ? document.getElementById("chkTeamLeaderBottom").checked
      : (curTeam ? Boolean(curTeam.leaderAtBottom) : true);
    return {
      layout: stdTeamLayout,
      teamName,
      showHeading: stdTeamShowHeading,
      headingText: stdTeamHeadingText,
      colsPerRow,
      leaderAtBottom,
      includeRecipients: selectedCode !== "BM18" && Boolean(recTxt),
      members: active
    };
  }

  function syncStdSignerRolesAndRecipients(resetRecipients = true) {
    const roles = getStandardRoleChoicesForContext(stdOrgGroup, stdProfileId, stdLevelId, stdUnitId);
    const roleSel = document.getElementById("stdSignerRoleSel");
    const nameSel = document.getElementById("stdSignerNameSel");
    const manualInp = document.getElementById("stdSignerManualName");
    const badge = document.getElementById("stdIssuingTitleBadge");

    if (roleSel) {
      roleSel.innerHTML = "";
      roles.forEach((r) => {
        const opt = document.createElement("option");
        opt.value = r.key;
        opt.textContent = r.label;
        roleSel.appendChild(opt);
      });
      const optOther = document.createElement("option");
      optOther.value = "__other_role__";
      optOther.textContent = "✏️ Với vai trò khác (tự nhập)...";
      roleSel.appendChild(optOther);

      // Áp dụng gợi ý thông minh theo Chức danh hiện tại của người dùng mặc định
      const smart = PCDT.resolveSmartDefaultSignerForActiveRole
        ? PCDT.resolveSmartDefaultSignerForActiveRole(stdOrgGroup, stdProfileId, stdLevelId, stdUnitId, roles)
        : null;
      if (smart && smart.isCustomMode) {
        stdSignerRoleKey = "__other_role__";
      } else if (smart && smart.signerRoleKey && roles.some((r) => r.key === smart.signerRoleKey)) {
        stdSignerRoleKey = smart.signerRoleKey;
      } else {
        stdSignerRoleKey = roles.some((r) => r.key === stdSignerRoleKey) ? stdSignerRoleKey : (roles[0] ? roles[0].key : "gd");
      }

      roleSel.value = stdSignerRoleKey;
      const manTitleWrap = document.getElementById("stdSignerManualTitleWrap");
      const manTitleInp = document.getElementById("stdSignerManualTitle");
      if (stdSignerRoleKey === "__other_role__") {
        if (manTitleWrap) manTitleWrap.style.display = "block";
        const typedTitle = (manTitleInp && manTitleInp.value.trim()) || "NGƯỜI KÝ";
        if (badge) badge.textContent = typedTitle.replace(/\s*\|\s*/g, " / ").toUpperCase();
        populateNameDropdownFromSpec(nameSel, manualInp, null);
        if (nameSel && manualInp) {
          nameSel.value = OPT_MANUAL;
          manualInp.style.display = "block";
        }
      } else {
        if (manTitleWrap) manTitleWrap.style.display = "none";
        const spec = roles.find((r) => r.key === stdSignerRoleKey) || roles[0];
        if (badge && spec) badge.textContent = spec.issuingTitle.replace(/\n/g, " / ");
        populateNameDropdownFromSpec(nameSel, manualInp, spec);
        if (smart && smart.preferredSignerName && nameSel) {
          if (Array.from(nameSel.options).some((o) => o.value === smart.preferredSignerName)) {
            nameSel.value = smart.preferredSignerName;
            if (manualInp) manualInp.style.display = "none";
          } else {
            nameSel.value = OPT_MANUAL;
            if (manualInp) {
              manualInp.style.display = "block";
              manualInp.value = smart.preferredSignerName;
            }
          }
        }
      }
    }

    renderTeamSignMembersUI();

    const chairRoleSel = document.getElementById("stdChairRoleSel");
    const chairNameSel = document.getElementById("stdChairNameSel");
    const chairManualInp = document.getElementById("stdChairManualName");
    if (chairRoleSel) {
      const allCat = PCDT.getSignerRoleCatalog ? PCDT.getSignerRoleCatalog() : [];
      const curCode = String(stdUnitId || "").replace(/^dept_/i, "");
      const chairRoles = allCat.filter((r) => r.group === "approver" || r.deptCode === curCode || r.deptCode === stdUnitId);
      chairRoleSel.innerHTML = "";
      chairRoles.forEach((r) => {
        const opt = document.createElement("option");
        opt.value = r.key;
        opt.textContent = r.label;
        chairRoleSel.appendChild(opt);
      });
      stdChairRoleKey = chairRoles.some((r) => r.key === stdChairRoleKey) ? stdChairRoleKey : (chairRoles[0] ? chairRoles[0].key : "gd");
      chairRoleSel.value = stdChairRoleKey;
      const chairSpec = chairRoles.find((r) => r.key === stdChairRoleKey) || chairRoles[0];
      populateNameDropdownFromSpec(chairNameSel, chairManualInp, chairSpec);
    }

    if (resetRecipients) {
      const recEl = document.getElementById("stdRecipientsText");
      if (recEl) {
        const copyCount = (document.getElementById("stdCopyCountInput")?.value || "").trim();
        if (selectedCode === "BM12" && mode !== "signature" && mode !== "header") {
          recEl.value = "- Thành phần tham dự;\n- Lưu: VT, Hồ sơ.";
        } else {
          let suggested = PCDT.buildSuggestedRecipientsForUnit
            ? PCDT.buildSuggestedRecipientsForUnit(stdProfileId, stdLevelId, stdUnitId, "", copyCount)
            : "- Như trên;\n- Lưu: VT.";
          if (selectedCode === "BM1" && mode !== "signature" && mode !== "header" && !/Như\s+Điều/i.test(suggested)) {
            suggested = "- Như Điều 3;\n" + suggested;
          }
          recEl.value = suggested;
        }
      }
    }
  }

  function switchStdOrgGroup(orgGrp, preferredLevel = "", preferredUnit = "") {
    stdOrgGroup = orgGrp || "pcdt";
    document.querySelectorAll("#stdOrgGroupPills .grp-pill").forEach((b) => {
      b.classList.toggle("active", b.getAttribute("data-grp") === stdOrgGroup);
    });
    populateStdLevelsForGroup(stdOrgGroup, preferredLevel);
    populateStdUnits(stdProfileId, stdLevelId, preferredUnit);
    if (stdOrgGroup === "team" || stdLevelId === "team") {
      loadTeamSignMembersFromDirectory(stdUnitId);
    } else {
      stdTeamSignMembers = [];
    }
    syncStdSignerRolesAndRecipients(true);
    updateTemplatePreview();
  }

  // =========================================================================
  // 3. BỘ LỌC PHÒNG/BAN & NGƯỜI KÝ (TỜ TRÌNH / BÁO CÁO NỘI BỘ BM19-BM23)
  // =========================================================================
  function getDeptRoleChoices(slug) {
    const s = String(slug || "").toLowerCase();
    if (s === "vp") {
      return [
        { key: "truong", label: "Chánh Văn phòng", wordTitle: "CHÁNH VĂN PHÒNG", approvalTitle: "Chánh Văn phòng" },
        { key: "pho", label: "Phó Chánh Văn phòng", wordTitle: "KT. CHÁNH VĂN PHÒNG\nPHÓ CHÁNH VĂN PHÒNG", approvalTitle: "Phó Chánh Văn phòng" }
      ];
    }
    if (s === "qlda") {
      return [
        { key: "truong", label: "Trưởng Ban", wordTitle: "TRƯỞNG BAN", approvalTitle: "Trưởng Ban Quản lý dự án" },
        { key: "pho", label: "Phó Trưởng Ban", wordTitle: "KT. TRƯỞNG BAN\nPHÓ TRƯỞNG BAN", approvalTitle: "Phó Trưởng Ban Quản lý dự án" }
      ];
    }
    const dObj = (PCDT.PCDT_DEPARTMENTS || []).find((d) => d.id === s);
    const shortName = dObj ? String(dObj.name || "").replace(/^Phòng\s+/i, "").trim() : s.toUpperCase();
    return [
      { key: "truong", label: "Trưởng phòng", wordTitle: "TRƯỞNG PHÒNG", approvalTitle: `Trưởng phòng ${shortName}` },
      { key: "pho", label: "Phó Trưởng phòng", wordTitle: "KT. TRƯỞNG PHÒNG\nPHÓ TRƯỞNG PHÒNG", approvalTitle: `Phó Trưởng phòng ${shortName}` }
    ];
  }

  function createDeptItem(slug, roleType = "truong") {
    const depts = PCDT.PCDT_DEPARTMENTS || [];
    const validSlug = depts.some((d) => d.id === slug) ? slug : (depts[0] ? depts[0].id : "vp");
    const names = getDeptSignerNamesByRole(validSlug, roleType);
    if (names.length > 0) {
      return { slug: validSlug, roleType, nameMode: "dir", selectedName: names[0], manualName: "" };
    }
    return { slug: validSlug, roleType, nameMode: "manual", selectedName: "", manualName: "" };
  }

  function pickNextDeptSlug(existingList) {
    const depts = PCDT.PCDT_DEPARTMENTS || [];
    const used = new Set(existingList.map((d) => d.slug));
    const unused = depts.find((d) => !used.has(d.id));
    return unused ? unused.id : (depts[0] ? depts[0].id : "kt");
  }

  function resolveDeptItemForWord(item) {
    const base = PCDT.resolveDeptEntryForInternal
      ? PCDT.resolveDeptEntryForInternal(item.slug)
      : { slug: item.slug, code: String(item.slug || "VP").toUpperCase(), name: `PHÒNG ${String(item.slug || "VP").toUpperCase()}`, signerTitle: "TRƯỞNG PHÒNG", signerName: "" };
    const roleChoice = getDeptRoleChoices(item.slug).find((r) => r.key === item.roleType) || getDeptRoleChoices(item.slug)[0];
    let signerName = "";
    let isManual = false;
    if (item.nameMode === "none") signerName = "";
    else if (item.nameMode === "manual") {
      signerName = String(item.manualName || "").trim();
      isManual = true;
    } else {
      signerName = String(item.selectedName || "").trim();
    }

    return {
      slug: item.slug,
      code: base.code,
      name: base.name,
      signerTitle: roleChoice.wordTitle,
      approvalTitle: roleChoice.approvalTitle,
      signerName,
      isManual
    };
  }

  function renderInternalDeptsUI() {
    const container = document.getElementById("intDeptsContainer");
    if (!container) return;
    container.innerHTML = "";

    const isBM19 = selectedCode === "BM19";
    const visibleDepts = isBM19 ? intDeptsList.slice(0, 1) : intDeptsList;
    const allDepts = PCDT.PCDT_DEPARTMENTS || [];

    visibleDepts.forEach((item, idx) => {
      const roleChoices = getDeptRoleChoices(item.slug);
      const names = getDeptSignerNamesByRole(item.slug, item.roleType);
      if (item.nameMode === "dir" && !names.includes(item.selectedName)) {
        if (names.length > 0) {
          item.selectedName = names[0];
        } else {
          item.nameMode = "manual";
          item.selectedName = "";
        }
      }

      const box = document.createElement("div");
      box.className = "dept-box";

      const hdr = document.createElement("div");
      hdr.className = "dept-box-hdr";
      const hdrTxt = document.createElement("span");
      hdrTxt.textContent = idx === 0
        ? "Phòng/Ban soạn thảo (luôn ký bên PHẢI — mặc định ⭐ Phòng của tôi)"
        : `Phòng/Ban đồng trình ${idx} (xếp sang bên TRÁI)`;
      hdr.appendChild(hdrTxt);

      if (idx > 0 && !isBM19) {
        const delBtn = document.createElement("button");
        delBtn.type = "button";
        delBtn.className = "btn-remove-row";
        delBtn.textContent = "✕ Xóa";
        delBtn.onclick = async () => {
          const ok = await confirmGalDelete(`Phòng/Ban đồng trình ${idx}`);
          if (!ok) return;
          intDeptsList.splice(idx, 1);
          renderInternalDeptsUI();
          updateTemplatePreview();
        };
        hdr.appendChild(delBtn);
      }
      box.appendChild(hdr);

      const grid = document.createElement("div");
      grid.className = "grid-3";

      const colDept = document.createElement("div");
      const lblDept = document.createElement("label");
      lblDept.textContent = "Phòng/Ban:";
      const selDept = document.createElement("select");
      allDepts.forEach((d) => {
        const opt = document.createElement("option");
        opt.value = d.id;
        opt.textContent = `${d.name} (/${d.code})`;
        selDept.appendChild(opt);
      });
      selDept.value = item.slug;
      selDept.onchange = () => {
        item.slug = selDept.value;
        const nextNames = getDeptSignerNamesByRole(item.slug, item.roleType);
        if (nextNames.length > 0) {
          item.nameMode = "dir";
          item.selectedName = nextNames[0];
        } else {
          item.nameMode = "manual";
          item.selectedName = "";
        }
        renderInternalDeptsUI();
        updateTemplatePreview();
      };
      colDept.appendChild(lblDept);
      colDept.appendChild(selDept);

      const colRole = document.createElement("div");
      const lblRole = document.createElement("label");
      lblRole.textContent = "Người ký (Trưởng / Phó):";
      const selRole = document.createElement("select");
      roleChoices.forEach((rc) => {
        const opt = document.createElement("option");
        opt.value = rc.key;
        opt.textContent = rc.label;
        selRole.appendChild(opt);
      });
      selRole.value = item.roleType;
      selRole.onchange = () => {
        item.roleType = selRole.value;
        const nextNames = getDeptSignerNamesByRole(item.slug, item.roleType);
        if (nextNames.length > 0) {
          item.nameMode = "dir";
          item.selectedName = nextNames[0];
        } else {
          item.nameMode = "manual";
          item.selectedName = "";
        }
        renderInternalDeptsUI();
        updateTemplatePreview();
      };
      colRole.appendChild(lblRole);
      colRole.appendChild(selRole);

      const colName = document.createElement("div");
      const lblName = document.createElement("label");
      lblName.textContent = "Họ và tên người ký:";
      const selName = document.createElement("select");
      names.forEach((nm) => {
        const opt = document.createElement("option");
        opt.value = nm;
        opt.textContent = nm;
        selName.appendChild(opt);
      });
      const optNone = document.createElement("option");
      optNone.value = OPT_NONE;
      optNone.textContent = "— Không ghi tên —";
      selName.appendChild(optNone);

      const optManual = document.createElement("option");
      optManual.value = OPT_MANUAL;
      optManual.textContent = "✏️ Nhập tay họ tên khác...";
      selName.appendChild(optManual);

      if (item.nameMode === "none") selName.value = OPT_NONE;
      else if (item.nameMode === "manual") selName.value = OPT_MANUAL;
      else selName.value = item.selectedName;

      const manualInp = document.createElement("input");
      manualInp.type = "text";
      manualInp.className = "manual-name-inp";
      manualInp.placeholder = "Nhập họ tên (tự lưu vào danh bạ)...";
      manualInp.value = item.manualName || "";
      manualInp.style.display = item.nameMode === "manual" ? "block" : "none";

      selName.onchange = () => {
        if (selName.value === OPT_NONE) {
          item.nameMode = "none";
          manualInp.style.display = "none";
        } else if (selName.value === OPT_MANUAL) {
          item.nameMode = "manual";
          manualInp.style.display = "block";
          manualInp.focus();
        } else {
          item.nameMode = "dir";
          item.selectedName = selName.value;
          manualInp.style.display = "none";
        }
        updateTemplatePreview();
      };
      manualInp.oninput = () => {
        item.manualName = manualInp.value;
        updateTemplatePreview();
      };

      colName.appendChild(lblName);
      colName.appendChild(selName);
      colName.appendChild(manualInp);

      grid.appendChild(colDept);
      grid.appendChild(colRole);
      grid.appendChild(colName);
      box.appendChild(grid);

      if (idx === 0 && !isBM19) {
        const specWrap = document.createElement("div");
        specWrap.className = "specialist-toggle";

        const chkLbl = document.createElement("label");
        chkLbl.className = "chk-line";
        const chk = document.createElement("input");
        chk.type = "checkbox";
        chk.checked = intSpecialistEnabled;
        const chkTxt = document.createElement("span");
        chkTxt.textContent = "Bổ sung người ký Chuyên viên phòng soạn thảo (ký bên trái Trưởng/Phó phòng)";
        chkLbl.appendChild(chk);
        chkLbl.appendChild(chkTxt);
        specWrap.appendChild(chkLbl);

        const specFields = document.createElement("div");
        specFields.className = "specialist-fields";
        specFields.style.display = intSpecialistEnabled ? "grid" : "none";

        const colSpecTitle = document.createElement("div");
        const l1 = document.createElement("label");
        l1.textContent = "Chức vụ trên Word:";
        const badge = document.createElement("div");
        badge.className = "badge-title-readonly";
        badge.textContent = "CHUYÊN VIÊN";
        colSpecTitle.appendChild(l1);
        colSpecTitle.appendChild(badge);

        const colSpecName = document.createElement("div");
        const l2 = document.createElement("label");
        l2.textContent = "Họ và tên Chuyên viên (tự nhớ lần dùng gần nhất):";
        const specInp = document.createElement("input");
        specInp.type = "text";
        specInp.placeholder = "VD: Nguyễn Văn A";
        specInp.value = intSpecialistName;
        specInp.oninput = () => {
          intSpecialistName = specInp.value;
          saveSpecialistName(intSpecialistName);
          updateTemplatePreview();
        };
        colSpecName.appendChild(l2);
        colSpecName.appendChild(specInp);

        specFields.appendChild(colSpecTitle);
        specFields.appendChild(colSpecName);
        specWrap.appendChild(specFields);

        chk.onchange = () => {
          intSpecialistEnabled = chk.checked;
          specFields.style.display = intSpecialistEnabled ? "grid" : "none";
          if (intSpecialistEnabled) specInp.focus();
          updateTemplatePreview();
        };

        box.appendChild(specWrap);
      }

      container.appendChild(box);
    });
  }

  // =========================================================================
  // 4. XEM TRƯỚC TRỰC QUAN
  // =========================================================================
  function formatParentLinesHtml(text) {
    const lines = PCDT.splitBalancedAgencyLines ? PCDT.splitBalancedAgencyLines(text, 24) : [String(text || "").toUpperCase()];
    return lines.map((l) => `<div>${esc(l)}</div>`).join("");
  }

  function formatIssuingAgencyHtml(text) {
    const lines = PCDT.formatAgencyNameLines ? PCDT.formatAgencyNameLines(String(text || "").toUpperCase()) : [String(text || "").toUpperCase()];
    return lines.map((l) => `<div><strong>${esc(l)}</strong></div>`).join("");
  }

  function updateApprovalOnlyPreview() {
    const previewEl = document.getElementById("appOnlyPreview");
    if (!previewEl) return;
    const blanks = Number(document.getElementById("appOnlyBlanks").value) || 11;
    const resolved = approvalOnlyList.map(getApproverResolved);
    previewEl.innerHTML = resolved
      .map((ap) => {
        const heading = `Ý kiến phê duyệt của ${ap.role}${ap.name ? " " + ap.name : ""}`;
        return `<div style="margin:6px 0;">${esc(heading)}<div style="font-weight:normal;font-size:11px;color:#64748b;">(${blanks} dòng đơn trống ký số D-Office)</div></div>`;
      })
      .join("");
  }

  function formatPreviewSignerBlock(title, name) {
    const tHtml = esc(title || "").replace(/\r?\n/g, "<br/>");
    const nHtml = name
      ? `<div style="margin-top:6px;font-weight:bold;">${highlightRedPlaceholdersHtml(name)}</div>`
      : `<div style="margin-top:6px;color:#94a3b8;font-style:italic;">(không ghi tên)</div>`;
    return `<div style="text-align:center;padding:4px 6px;"><div style="font-weight:bold;font-size:12px;">${tHtml}</div>${nHtml}</div>`;
  }

  function renderCoSigningPreviewRows(list, isMultiDept = false) {
    const rows = PCDT.arrangeCoSigningRows ? PCDT.arrangeCoSigningRows(list) : [list];
    return rows
      .map((chunk) => {
        const cols = chunk.length === 1 ? "1fr 1fr" : `repeat(${chunk.length}, 1fr)`;
        const cells = chunk.length === 1
          ? `<div></div>` + formatPreviewSignerBlock((chunk[0].signerTitle || chunk[0].title) + (isMultiDept && chunk[0].code ? ` (${chunk[0].code})` : ""), chunk[0].signerName !== undefined ? chunk[0].signerName : chunk[0].name)
          : chunk.map((d) => formatPreviewSignerBlock((d.signerTitle || d.title) + (isMultiDept && d.code ? ` (${d.code})` : ""), d.signerName !== undefined ? d.signerName : d.name)).join("");
        return `<div style="display:grid;grid-template-columns:${cols};gap:6px;margin-top:6px;">${cells}</div>`;
      })
      .join("");
  }

  function buildStandardSigPreviewHtml(recTxt) {
    const recBlock = `<div style="font-size:11.5px;text-align:left;padding:4px 6px;"><strong><em>Nơi nhận:</em></strong><br/>${esc(recTxt).replace(/\r?\n/g, "<br/>")}</div>`;
    if (stdOrgGroup === "team" || stdLevelId === "team") {
      const teamCfg = collectActiveTeamSignersForWord();
      if (!teamCfg || !teamCfg.members || teamCfg.members.length === 0) {
        return `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;text-align:center;color:#94a3b8;font-style:italic;">(Tích chọn ít nhất 1 thành viên Tổ để hiển thị khối chữ ký)</div>`;
      }
      if (teamCfg.layout === "split2") {
        let leadIdx = teamCfg.members.findIndex((m) => /tổ\s+trưởng|chủ\s+tịch/i.test(m.teamRole || ""));
        if (leadIdx < 0) leadIdx = teamCfg.members.length - 1;
        const leader = teamCfg.members[leadIdx];
        const others = teamCfg.members.filter((_, i) => i !== leadIdx);
        const leftRows = others.length > 0
          ? others.map((m) => `<div style="margin:6px 0;text-align:left;">- ${esc(m.honorific || "Ông")} ${esc(m.name || "[Họ tên]")}</div>`).join("")
          : `<div style="margin:6px 0;text-align:left;color:#94a3b8;">- [Thành viên]</div>`;
        const tName = esc(teamCfg.teamName || "TỔ CHUYÊN GIA");
        return (
          `<div style="display:grid;grid-template-columns:1.15fr 1fr;gap:12px;margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:8px;">` +
          `<div style="padding:4px 6px;"><div style="text-align:center;font-weight:bold;font-size:12px;margin-bottom:6px;">THÀNH VIÊN ${tName}</div>${leftRows}</div>` +
          formatPreviewSignerBlock(`TỔ TRƯỞNG\n${teamCfg.teamName || "TỔ CHUYÊN GIA"}`, leader ? leader.name : "") +
          `</div>` +
          (teamCfg.includeRecipients ? `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:4px;">${recBlock}</div>` : "")
        );
      }
      // Kiểu 1: Lưới 1..4 cột + tùy chọn Tổ trưởng cuối (bên phải Nơi nhận)
      let gridHtml = "";
      if (teamCfg.showHeading && String(teamCfg.headingText || "").trim()) {
        gridHtml += `<div style="text-align:center;font-weight:bold;font-size:12.5px;margin-bottom:6px;">${esc(teamCfg.headingText.toUpperCase())}</div>`;
      }
      const colsPerRow = Math.min(4, Math.max(1, Number(teamCfg.colsPerRow) || 2));
      const list = teamCfg.members;
      const leaderIdx = teamCfg.leaderAtBottom && list.length >= 2
        ? list.findIndex((m) => /tổ\s*trưởng|chủ\s*tịch/i.test(String(m.teamRole || m.title || "")))
        : -1;
      const leaderMember = leaderIdx >= 0 ? list[leaderIdx] : null;
      const gridList = leaderMember ? list.filter((_, idx) => idx !== leaderIdx) : list;
      for (let i = 0; i < gridList.length; i += colsPerRow) {
        let cells = "";
        for (let c = 0; c < colsPerRow; c++) {
          const m = gridList[i + c];
          cells += m ? formatPreviewSignerBlock(m.title, m.name) : `<div></div>`;
        }
        gridHtml += `<div style="display:grid;grid-template-columns:repeat(${colsPerRow},1fr);gap:8px;margin-top:6px;">${cells}</div>`;
      }
      if (leaderMember) {
        gridHtml += `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:10px;align-items:start;">${teamCfg.includeRecipients ? recBlock : "<div></div>"}${formatPreviewSignerBlock(leaderMember.title, leaderMember.name)}</div>`;
        return `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">${gridHtml}</div>`;
      }
      return (
        `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">${gridHtml}</div>` +
        (teamCfg.includeRecipients ? `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:4px;">${recBlock}</div>` : "")
      );
    }
    const roles = getStandardRoleChoicesForContext(stdOrgGroup, stdProfileId, stdLevelId, stdUnitId);
    const isCustomRole = stdSignerRoleKey === "__other_role__";
    const manTitleRaw = (document.getElementById("stdSignerManualTitle")?.value || "").trim().replace(/\s*\|\s*/g, "\n").toUpperCase();
    const spec = isCustomRole
      ? { issuingTitle: manTitleRaw || "NGƯỜI KÝ", approvalTitle: manTitleRaw || "Người ký" }
      : (roles.find((r) => r.key === stdSignerRoleKey) || (PCDT.findSignerRoleSpec ? PCDT.findSignerRoleSpec(stdSignerRoleKey) : null));
    const sigNameObj = readNameDropdownValue(document.getElementById("stdSignerNameSel"), document.getElementById("stdSignerManualName"));
    return (
      `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">` +
      (selectedCode === "BM18" && mode !== "signature" ? `<div></div>` : recBlock) +
      formatPreviewSignerBlock(spec ? spec.issuingTitle : "GIÁM ĐỐC", sigNameObj.name) +
      `</div>`
    );
  }

  function updateTemplatePreview() {
    const prevEl = document.getElementById("tplLivePreview");
    if (!prevEl) return;

    // 1. Xem trước riêng cho mode=header (Chèn Quốc hiệu & Cơ quan)
    if (mode === "header") {
      const info = PCDT.resolveIssuingInfo ? PCDT.resolveIssuingInfo(stdProfileId, stdLevelId, stdUnitId) : {};
      const def = PCDT.getProfileDefinition ? PCDT.getProfileDefinition(stdProfileId) : { mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", mottoSub: "Độc lập - Tự do - Hạnh phúc" };
      const docType = document.getElementById("stdHeaderDocTypeSel")?.value || "Công văn";
      const vvHtml = docType === "Công văn" ? `<div style="text-align:left;font-size:12px;margin-top:2px;">V/v <span class="ph-red">[Trích yếu nội dung Công văn]</span></div>` : "";
      prevEl.innerHTML =
        `<div style="display:flex;justify-content:space-between;gap:14px;">` +
        `<div style="text-align:center;flex:1;">${formatParentLinesHtml(info.parentAgency || "")}${formatIssuingAgencyHtml(info.agencyName || "")}<div style="margin-top:4px;">Số: .../${esc(info.codeSuffix || "")}</div>${vvHtml}</div>` +
        `<div style="text-align:center;flex:1;"><strong>${esc(def.mottoTop)}</strong>${def.mottoSub ? `<div><strong>${esc(def.mottoSub)}</strong></div>` : ""}<div style="margin-top:6px;font-style:italic;">${esc(info.location || "Địa danh")}, ngày ... tháng ... năm ...</div></div>` +
        `</div>`;
      return;
    }

    // 2. Xem trước riêng cho mode=signature (Chèn Nơi nhận & Chữ ký)
    if (mode === "signature") {
      const recTxt = (document.getElementById("stdRecipientsText")?.value || "").trim();
      prevEl.innerHTML = buildStandardSigPreviewHtml(recTxt);
      return;
    }

    const meta = (PCDT.QD739_TEMPLATES || []).find((t) => t.code === selectedCode) || { title: selectedCode };
    const isInternal = ["BM19", "BM20", "BM21", "BM22", "BM23"].includes(selectedCode);

    // 3. Xem trước cho Văn bản nội bộ (BM19-BM23)
    if (isInternal) {
      const isBM19 = selectedCode === "BM19";
      const activeDepts = (isBM19 ? intDeptsList.slice(0, 1) : intDeptsList).map(resolveDeptItemForWord);
      const primary = activeDepts[0];
      const parentCty = (PCDT.getAgencyNameByLevelFromHierarchy && PCDT.getAgencyNameByLevelFromHierarchy("pcdt", 3)) || "ĐƠN VỊ MẪU";

      let html =
        `<div style="display:flex;justify-content:space-between;gap:12px;">` +
        `<div style="text-align:center;flex:1;">${formatParentLinesHtml(parentCty)}${formatIssuingAgencyHtml(primary.name)}<div>Số: .../${esc(primary.code)}</div></div>` +
        `<div style="text-align:center;flex:1;"><strong>CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</strong><div><strong>Độc lập - Tự do - Hạnh phúc</strong></div></div>` +
        `</div>`;

      if (!isBM19) {
        html += `<div style="text-align:center;margin-top:8px;"><strong>${esc(intDocHeading)}</strong><div><strong>Về việc <span class="ph-red">[Trích yếu nội dung trình / báo cáo]</span></strong></div><em>Kính gửi: Giám đốc Đơn vị</em></div>`;
      }

      const recHtml = `<div style="font-size:11.5px;text-align:left;padding:4px 6px;"><strong><em>Nơi nhận:</em></strong><br/>- Như trên;<br/>- Lưu: ${esc(activeDepts.map((d) => d.code).join(", "))}.</div>`;

      if (isBM19 || (!intSpecialistEnabled && activeDepts.length === 1)) {
        html += `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">` +
          recHtml +
          formatPreviewSignerBlock(primary.signerTitle, primary.signerName) +
          `</div>`;
      } else if (intSpecialistEnabled) {
        html += `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">` +
          formatPreviewSignerBlock("CHUYÊN VIÊN", intSpecialistName) +
          formatPreviewSignerBlock(primary.signerTitle + (activeDepts.length > 1 ? ` (${primary.code})` : ""), primary.signerName) +
          `</div>`;
        if (activeDepts.length > 1) {
          html += renderCoSigningPreviewRows(activeDepts.slice(1), true);
        }
      } else {
        html += `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">${renderCoSigningPreviewRows(activeDepts, true)}</div>`;
      }

      if (!isBM19) {
        const apps = intApproversList.map(getApproverResolved);
        const blanks = Number(document.getElementById("intAppBlanks").value) || 11;
        html += `<div style="margin-top:8px;text-align:center;font-weight:bold;color:#1d5bd6;">` +
          apps.map((ap) => `<div>Ý kiến phê duyệt của ${esc(ap.role)}${ap.name ? " " + esc(ap.name) : ""} <span style="font-weight:normal;font-size:11px;color:#64748b;">(${blanks} dòng)</span></div>`).join("") +
          `</div>`;
        if (intSpecialistEnabled || activeDepts.length > 1) {
          html += `<div style="margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:4px;">${recHtml}</div>`;
        }
      }

      prevEl.innerHTML = html;
      return;
    }

    // 4. Xem trước cho các mẫu hành chính (BM1-BM18)
    const info = PCDT.resolveIssuingInfo ? PCDT.resolveIssuingInfo(stdProfileId, stdLevelId, stdUnitId) : {};
    const def = PCDT.getProfileDefinition ? PCDT.getProfileDefinition(stdProfileId) : { mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", mottoSub: "Độc lập - Tự do - Hạnh phúc" };
    const titleDisplay =
      selectedCode === "BM6"
        ? (document.getElementById("bm6DocTypeSelect").value || "Kế hoạch").toUpperCase()
        : selectedCode === "BM18"
        ? (document.getElementById("bm18LetterSelect").value || "THƯ CHÚC MỪNG")
        : meta.title.toUpperCase();

    let sigBlockHtml = "";
    if (selectedCode === "BM12") {
      const secName = (document.getElementById("stdSecretaryName")?.value || "").trim() || "[Họ và tên Thư ký]";
      const chairVal = readNameDropdownValue(document.getElementById("stdChairNameSel"), document.getElementById("stdChairManualName"));
      sigBlockHtml =
        `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:8px;border-top:1px dotted #cbd5e1;padding-top:6px;">` +
        formatPreviewSignerBlock("THƯ KÝ", secName) +
        formatPreviewSignerBlock("CHỦ TỌA", chairVal.name || "[Họ và tên Chủ tọa]") +
        `</div>`;
    } else {
      const recTxt = (document.getElementById("stdRecipientsText")?.value || "").trim();
      sigBlockHtml = buildStandardSigPreviewHtml(recTxt);
    }

    prevEl.innerHTML =
      `<div style="display:flex;justify-content:space-between;gap:12px;">` +
      `<div style="text-align:center;flex:1;">${formatParentLinesHtml(info.parentAgency || "")}${formatIssuingAgencyHtml(info.agencyName || "")}<div>Số: .../${esc(info.codeSuffix || "")}</div></div>` +
      `<div style="text-align:center;flex:1;"><strong>${esc(def.mottoTop)}</strong>${def.mottoSub ? `<div><strong>${esc(def.mottoSub)}</strong></div>` : ""}</div>` +
      `</div>` +
      `<div style="text-align:center;margin-top:10px;font-weight:bold;">${esc(titleDisplay)}</div>` +
      `<div style="text-align:center;font-size:12px;"><span class="ph-red">[Các nội dung gợi ý sẽ tự tô đỏ trong Word để dễ nhận biết và chỉnh sửa]</span></div>` +
      sigBlockHtml;
  }

  function updateHeadingButtons() {
    document.getElementById("btnIntTypeTTr").classList.toggle("active", intDocHeading === "TỜ TRÌNH");
    document.getElementById("btnIntTypeBC").classList.toggle("active", intDocHeading === "BÁO CÁO");
  }

  function selectTemplate(code) {
    selectedCode = code;
    const meta = (PCDT.QD739_TEMPLATES || []).find((t) => t.code === code) || { title: code, desc: "" };
    document.getElementById("selTplTitle").textContent = meta.title;
    document.getElementById("selTplDesc").textContent = meta.desc;

    document.getElementById("optBm6Box").style.display = code === "BM6" ? "block" : "none";
    document.getElementById("optBm18Box").style.display = code === "BM18" ? "block" : "none";

    const isInternal = ["BM19", "BM20", "BM21", "BM22", "BM23"].includes(code);
    document.getElementById("optInternalBox").style.display = isInternal ? "block" : "none";
    document.getElementById("optStandardSignerBox").style.display = isInternal ? "none" : "block";

    if (!isInternal) {
      const isBM12 = code === "BM12";
      document.getElementById("stdHeaderDocTypeWrap").style.display = "none";
      document.getElementById("stdRegularSignerWrap").style.display = isBM12 ? "none" : "block";
      document.getElementById("stdTeamMembersSignWrap").style.display = "none";
      document.getElementById("stdMinutesSignerWrap").style.display = isBM12 ? "block" : "none";
      document.getElementById("stdRecipientsWrap").style.display = code === "BM18" ? "none" : "block";
      syncStdSignerRolesAndRecipients(true);
      updateTemplatePreview();
    } else {
      const isBM19 = code === "BM19";
      document.getElementById("intHeadingRow").style.display = isBM19 ? "none" : "grid";
      document.getElementById("intAddDeptWrap").style.display = isBM19 ? "none" : "block";
      document.getElementById("intApproversWrap").style.display = isBM19 ? "none" : "block";

      const userProf = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : { defaultUnitId: "vp" };
      const homeSlug = String(userProf.defaultUnitId || "vp").replace(/^dept_/i, "");

      if (code === "BM19" || code === "BM20") {
        if (intDeptsList.length === 0) intDeptsList = [createDeptItem(homeSlug, "truong")];
        if (intApproversList.length === 0) intApproversList = [createApproverItem("Giám đốc")];
      } else if (code === "BM21") {
        if (intDeptsList.length < 2) {
          intDeptsList = [createDeptItem(homeSlug, "truong")];
          intDeptsList.push(createDeptItem(pickNextDeptSlug(intDeptsList), "truong"));
        }
        if (intApproversList.length === 0) intApproversList = [createApproverItem("Phó Giám đốc")];
      } else if (code === "BM22") {
        if (intDeptsList.length === 0) intDeptsList = [createDeptItem(homeSlug, "truong")];
        if (intApproversList.length < 2) {
          intApproversList = [createApproverItem("Phó Giám đốc"), createApproverItem("Giám đốc")];
        }
      } else if (code === "BM23") {
        while (intDeptsList.length < 3) {
          intDeptsList.push(createDeptItem(intDeptsList.length === 0 ? homeSlug : pickNextDeptSlug(intDeptsList), "truong"));
        }
        if (intApproversList.length < 2) {
          intApproversList = [createApproverItem("Phó Giám đốc"), createApproverItem("Giám đốc")];
        }
      }

      updateHeadingButtons();
      renderInternalDeptsUI();
      renderApproverListUI("intApproversContainer", intApproversList, updateTemplatePreview);
      updateTemplatePreview();
    }

    renderTemplateList();
  }

  function renderTemplateList() {
    const listDiv = document.getElementById("galTplList");
    if (!listDiv) return;
    const q = (document.getElementById("galSearchInput").value || "").trim().toLowerCase();
    const items = (PCDT.QD739_TEMPLATES || []).filter((t) => {
      if (activeGroup !== "all" && t.group !== activeGroup) return false;
      if (!q) return true;
      return t.title.toLowerCase().includes(q) || t.desc.toLowerCase().includes(q) || t.code.toLowerCase().includes(q);
    });

    listDiv.innerHTML = "";
    items.forEach((t) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "tpl-item" + (t.code === selectedCode ? " active" : "");
      btn.innerHTML = `<div class="tpl-item-title">${esc(t.title)}</div><div class="tpl-item-desc">${esc(t.desc)}</div>`;
      btn.onclick = () => selectTemplate(t.code);
      listDiv.appendChild(btn);
    });
  }

  async function autoSaveManualNames(entries) {
    if (!PCDT.upsertSignerToDirectoryAndPersist) return;
    for (const entry of entries) {
      if (!entry || !entry.name) continue;
      try {
        await PCDT.upsertSignerToDirectoryAndPersist(entry);
      } catch (_e) {}
    }
  }

  async function buildStandardSignerPayloadAndSaveManual() {
    if (stdOrgGroup === "team" || stdLevelId === "team") {
      // Tự động lưu nhớ vị trí, đề mục & kiểu bố cục của Tổ này cho những lần sau
      await persistCurrentTeamOrderPrefs(false);
      const teamCfg = collectActiveTeamSignersForWord();
      if (teamCfg && teamCfg.members && teamCfg.members.length > 0) {
        return { signerOverride: teamCfg.members[0], teamSigners: teamCfg };
      }
      return { signerOverride: { title: "TỔ TRƯỞNG", name: "" }, teamSigners: null };
    }

    const roles = getStandardRoleChoicesForContext(stdOrgGroup, stdProfileId, stdLevelId, stdUnitId);
    const isCustomRole = stdSignerRoleKey === "__other_role__";
    const manTitleRaw = (document.getElementById("stdSignerManualTitle")?.value || "").trim().replace(/\s*\|\s*/g, "\n").toUpperCase();
    const primarySpec = isCustomRole
      ? { group: stdLevelId === "dept" ? "dept" : "approver", khoi: stdProfileId, deptCode: String(stdUnitId || "").replace(/^dept_/i, ""), issuingTitle: manTitleRaw || "NGƯỜI KÝ", approvalTitle: manTitleRaw || "Người ký" }
      : (roles.find((r) => r.key === stdSignerRoleKey) || roles[0]);
    const sigVal = readNameDropdownValue(document.getElementById("stdSignerNameSel"), document.getElementById("stdSignerManualName"));
    const signerOverride = {
      title: (primarySpec && primarySpec.issuingTitle) || "GIÁM ĐỐC",
      name: sigVal.name
    };

    const manualList = [];
    if (sigVal.isManual && sigVal.name && primarySpec) {
      manualList.push({
        group: primarySpec.group,
        khoi: primarySpec.khoi,
        deptCode: primarySpec.deptCode,
        title: primarySpec.issuingTitle,
        approvalTitle: primarySpec.approvalTitle,
        name: sigVal.name
      });
    }

    await autoSaveManualNames(manualList);
    return { signerOverride, teamSigners: null };
  }

  async function handleInsertClick() {
    const insertBtn = document.getElementById("btnGalInsert");
    if (insertBtn) insertBtn.disabled = true;
    try {
      // 1. Mode: Chèn Ý kiến phê duyệt
      if (mode === "approval") {
        const resolved = approvalOnlyList.map(getApproverResolved);
        const manualEntries = resolved
          .filter((a) => a.isManual && a.name)
          .map((a) => ({ approvalTitle: a.role, name: a.name }));
        await autoSaveManualNames(manualEntries);

        const blankLines = Number(document.getElementById("appOnlyBlanks").value) || 11;
        saveStoredNumber(APPROVAL_BLANKS_STORAGE_KEY, blankLines, 4, 15);
        sendToParent({
          type: "INSERT_APPROVAL",
          approvers: resolved.map((a) => ({ role: a.role, name: a.name })),
          blankLines
        });
        return;
      }

      // 2. Mode: Chèn Quốc hiệu & Cơ quan (5 nhóm tổ chức)
      if (mode === "header") {
        const infoOverride = PCDT.resolveIssuingInfo ? PCDT.resolveIssuingInfo(stdProfileId, stdLevelId, stdUnitId) : null;
        const docType = document.getElementById("stdHeaderDocTypeSel")?.value || "Công văn";
        sendToParent({ type: "INSERT_HEADER", profileId: stdProfileId, docType, infoOverride });
        return;
      }

      // 3. Mode: Chèn Nơi nhận & Chữ ký (5 nhóm tổ chức + nhiều thành viên Tổ)
      if (mode === "signature") {
        const { signerOverride, teamSigners } = await buildStandardSignerPayloadAndSaveManual();
        const recipientsOverride = (document.getElementById("stdRecipientsText")?.value || "").trim();
        sendToParent({
          type: "INSERT_SIGNATURE",
          profileId: stdProfileId,
          docType: "Công văn",
          signerOverride,
          recipientsOverride,
          teamSigners
        });
        return;
      }

      // 4. Mode: Tạo mẫu QĐ 739 (gallery / single / internal)
      const isInternal = ["BM19", "BM20", "BM21", "BM22", "BM23"].includes(selectedCode);
      const opts = {};
      let finalCode = selectedCode;

      if (!isInternal) {
        opts.profileId = stdProfileId;
        opts.infoOverride = PCDT.resolveIssuingInfo ? PCDT.resolveIssuingInfo(stdProfileId, stdLevelId, stdUnitId) : null;

        if (selectedCode === "BM6") {
          opts.customDocType = document.getElementById("bm6DocTypeSelect").value || "Kế hoạch";
        } else if (selectedCode === "BM18") {
          opts.letterType = document.getElementById("bm18LetterSelect").value || "THƯ CHÚC MỪNG";
        }

        if (selectedCode === "BM12") {
          opts.secretaryName = (document.getElementById("stdSecretaryName")?.value || "").trim();
          const chairSpec = PCDT.findSignerRoleSpec ? PCDT.findSignerRoleSpec(stdChairRoleKey) : null;
          const chairVal = readNameDropdownValue(document.getElementById("stdChairNameSel"), document.getElementById("stdChairManualName"));
          opts.signerOverride = { title: "CHỦ TỌA", name: chairVal.name };
          if (chairVal.isManual && chairVal.name && chairSpec) {
            await autoSaveManualNames([{
              group: chairSpec.group,
              khoi: chairSpec.khoi,
              deptCode: chairSpec.deptCode,
              title: chairSpec.issuingTitle,
              approvalTitle: chairSpec.approvalTitle,
              name: chairVal.name
            }]);
          }
        } else {
          const { signerOverride, teamSigners } = await buildStandardSignerPayloadAndSaveManual();
          opts.signerOverride = signerOverride;
          if (teamSigners) opts.teamSigners = teamSigners;
        }

        if (selectedCode !== "BM18") {
          opts.recipientsOverride = (document.getElementById("stdRecipientsText")?.value || "").trim();
        }
      } else {
        opts.profileId = "pcdt";
        const isBM19 = selectedCode === "BM19";
        const depts = (isBM19 ? intDeptsList.slice(0, 1) : intDeptsList).map(resolveDeptItemForWord);
        opts.depts = depts;
        opts.docHeading = intDocHeading;
        const signBlanks = Number(document.getElementById("intSignBlanks").value) || 7;
        const approvalBlanks = Number(document.getElementById("intAppBlanks").value) || 11;
        saveStoredNumber(SIGN_BLANKS_STORAGE_KEY, signBlanks, 4, 10);
        saveStoredNumber(APPROVAL_BLANKS_STORAGE_KEY, approvalBlanks, 4, 15);
        opts.signBlanks = signBlanks;
        opts.approvalBlanks = approvalBlanks;

        const manualEntries = depts
          .filter((d) => d.isManual && d.signerName)
          .map((d) => ({
            group: "dept",
            khoi: "pcdt",
            deptCode: d.slug,
            title: d.signerTitle,
            approvalTitle: d.approvalTitle,
            name: d.signerName
          }));

        if (!isBM19) {
          opts.specialist = {
            enabled: intSpecialistEnabled,
            title: "CHUYÊN VIÊN",
            name: String(intSpecialistName || "").trim()
          };
          const resolvedApps = intApproversList.map(getApproverResolved);
          resolvedApps.forEach((ap) => {
            if (ap.isManual && ap.name) {
              manualEntries.push({ approvalTitle: ap.role, name: ap.name });
            }
          });
          opts.approvers = resolvedApps.map((a) => ({ role: a.role, name: a.name }));

          if (depts.length === 1 && opts.approvers.length === 1) finalCode = "BM20";
          else if (depts.length === 2) finalCode = "BM21";
          else if (depts.length === 1 && opts.approvers.length >= 2) finalCode = "BM22";
          else finalCode = "BM23";
        }

        await autoSaveManualNames(manualEntries);
      }

      sendToParent({ type: "INSERT_QD739", code: finalCode, opts });
    } finally {
      if (insertBtn) insertBtn.disabled = false;
    }
  }

  async function initGallery() {
    if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);

    const params = new URLSearchParams(window.location.search || "");
    mode = params.get("mode") || "gallery";
    const initialTpl = (params.get("tpl") || "BM2").toUpperCase();

    // Khôi phục số dòng ký trình & dòng phê duyệt gần nhất
    const savedSignBlanks = loadStoredNumber(SIGN_BLANKS_STORAGE_KEY, 7, 4, 10);
    const savedAppBlanks = loadStoredNumber(APPROVAL_BLANKS_STORAGE_KEY, 11, 4, 15);
    document.getElementById("appOnlyBlanks").value = savedAppBlanks;
    document.getElementById("intSignBlanks").value = savedSignBlanks;
    document.getElementById("intAppBlanks").value = savedAppBlanks;

    const userProf = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : { defaultProfileId: "pcdt", defaultLevel: "company", defaultUnitId: "vp" };
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    const homeSlug = String((activeRole && activeRole.unitId) || userProf.defaultUnitId || "vp").replace(/^dept_/i, "");
    const defaultRole = APPROVER_ROLES.find((r) => normText(r) === normText(userProf.defaultApprovalRole)) || "Giám đốc";
    const rawOrgGroup = activeRole ? activeRole.orgGroup : (userProf.defaultProfileId || "pcdt");
    const initOrgGroup = rawOrgGroup === "team" ? "pcdt" : rawOrgGroup;
    const initLevel = activeRole ? (activeRole.orgGroup === "team" ? "team" : activeRole.level) : (userProf.defaultLevel || "company");
    const initUnit = activeRole ? activeRole.unitId : (userProf.defaultUnitId || "vp");

    function renderGalUserRoleBar() {
      const bar = document.getElementById("galUserRoleBar");
      const pills = document.getElementById("galUserRolePills");
      const nmLbl = document.getElementById("galUserRoleNameLbl");
      if (!bar || !pills) return;
      const curProf = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
      const uRoles = PCDT.getUserRoles ? PCDT.getUserRoles() : [];
      if (uRoles.length === 0) {
        bar.style.display = "none";
        return;
      }
      bar.style.display = "block";
      if (nmLbl) nmLbl.textContent = `👤 ${curProf.userName || "Chức danh của bạn"} — Chọn vai trò mặc định:`;
      pills.innerHTML = "";
      const grpIco = { pcdt: "⚡", dang: "🚩", congdoan: "🤝", doan: "🔵", team: "👥" };
      const curAct = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
      const isOther = Boolean(curProf.customRoleActive);
      uRoles.forEach((r) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "grp-pill" + (!isOther && curAct && curAct.id === r.id ? " active" : "");
        b.textContent = `${grpIco[r.orgGroup] || "📌"} ${r.roleTitle}${r.saveCode ? ` (${r.saveCode})` : ""}`;
        b.onclick = () => {
          if (PCDT.setActiveUserRole) PCDT.setActiveUserRole(r.id);
          renderGalUserRoleBar();
          switchStdOrgGroup(r.orgGroup, r.level, r.unitId);
          if (["BM19", "BM20", "BM21", "BM22", "BM23"].includes(selectedCode) && r.orgGroup === "pcdt") {
            const slug = String(r.unitId || "vp").replace(/^dept_/i, "");
            intDeptsList[0] = createDeptItem(slug, "truong");
            intSpecialistName = curProf.userName || loadSavedSpecialistName();
            renderInternalDeptsUI();
            updateTemplatePreview();
          }
        };
        pills.appendChild(b);
      });
      const bOther = document.createElement("button");
      bOther.type = "button";
      bOther.className = "grp-pill" + (isOther ? " active" : "");
      bOther.textContent = "✏️ Với vai trò khác...";
      bOther.onclick = () => {
        if (PCDT.setActiveUserRole) PCDT.setActiveUserRole("__other__");
        renderGalUserRoleBar();
        stdSignerRoleKey = "__other_role__";
        syncStdSignerRolesAndRecipients(false);
        updateTemplatePreview();
        const manTitle = document.getElementById("stdSignerManualTitle");
        if (manTitle) manTitle.focus();
      };
      pills.appendChild(bOther);
    }
    renderGalUserRoleBar();

    approvalOnlyList = [createApproverItem(defaultRole)];
    intDeptsList = [createDeptItem(homeSlug, "truong")];
    intSpecialistEnabled = Boolean(activeRole && activeRole.orgGroup === "pcdt" && PCDT.isDirectSigningUserRole && !PCDT.isDirectSigningUserRole(activeRole.roleTitle) && userProf.userName);
    intSpecialistName = (userProf.userName || "").trim() || loadSavedSpecialistName();
    intApproversList = [createApproverItem(defaultRole)];

    // Events: 5 nhóm tổ chức pill bar + 2 nút Phạm vi văn bản (Đi bên ngoài / Nội bộ)
    const syncStdScopeButtons = (scope) => {
      const ext = document.getElementById("btnStdScopeExternal");
      const intl = document.getElementById("btnStdScopeInternal");
      if (ext) ext.classList.toggle("btn-primary", scope === "external");
      if (intl) intl.classList.toggle("btn-primary", scope === "internal");
    };
    const applyStdScope = (scope) => {
      syncStdScopeButtons(scope);
      const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
      const rule = PCDT.resolveAllowedContextForRoleAndScope
        ? PCDT.resolveAllowedContextForRoleAndScope(activeRole, scope, stdOrgGroup)
        : { constrained: false };
      if (scope === "external" && stdOrgGroup === "team") {
        switchStdOrgGroup("pcdt", "company", "");
        return;
      }
      const lvlSel = document.getElementById("stdLevelSel");
      const opts = lvlSel ? Array.from(lvlSel.options).map((o) => o.value) : [];
      const targetLvl =
        rule.constrained && rule.allowedLevels && rule.allowedLevels.length && opts.includes(rule.allowedLevels[0])
          ? rule.allowedLevels[0]
          : scope === "external"
            ? (opts.includes("company") ? "company" : opts[0])
            : (opts.find((v) => v === "dept" || v === "branch") || opts[opts.length - 1]);
      if (lvlSel && targetLvl && lvlSel.value !== targetLvl) {
        lvlSel.value = targetLvl;
        lvlSel.onchange({ target: lvlSel });
      }
      if (rule.constrained && rule.fixedUnitId) {
        const unitSel = document.getElementById("stdUnitSel");
        const cleanFix = String(rule.fixedUnitId).replace(/^dept_/i, "");
        if (unitSel) {
          const matchOpt = Array.from(unitSel.options).find((o) => o.value === rule.fixedUnitId || o.value === cleanFix);
          if (matchOpt) {
            unitSel.value = matchOpt.value;
            unitSel.onchange({ target: unitSel });
          }
        }
      }
    };
    if (document.getElementById("btnStdScopeExternal")) {
      document.getElementById("btnStdScopeExternal").onclick = () => applyStdScope("external");
    }
    if (document.getElementById("btnStdScopeInternal")) {
      document.getElementById("btnStdScopeInternal").onclick = () => applyStdScope("internal");
    }
    document.querySelectorAll("#stdOrgGroupPills .grp-pill").forEach((btn) => {
      btn.onclick = () => switchStdOrgGroup(btn.getAttribute("data-grp"));
    });
    document.getElementById("stdLevelSel").onchange = (e) => {
      stdLevelId = e.target.value;
      const slug = String(stdUnitId || "").replace(/^dept_/i, "");
      const candidate = stdProfileId === "pcdt" && stdLevelId === "dept" ? `dept_${slug}` : slug;
      populateStdUnits(stdProfileId, stdLevelId, candidate);
      syncStdSignerRolesAndRecipients(true);
      updateTemplatePreview();
    };
    document.getElementById("stdUnitSel").onchange = (e) => {
      stdUnitId = e.target.value;
      if (stdOrgGroup === "team" || stdLevelId === "team") {
        loadTeamSignMembersFromDirectory(stdUnitId);
      }
      syncStdSignerRolesAndRecipients(true);
      updateTemplatePreview();
    };
    document.getElementById("stdHeaderDocTypeSel").onchange = updateTemplatePreview;

    document.getElementById("stdSignerRoleSel").onchange = (e) => {
      stdSignerRoleKey = e.target.value;
      const roles = getStandardRoleChoicesForContext(stdOrgGroup, stdProfileId, stdLevelId, stdUnitId);
      const badge = document.getElementById("stdIssuingTitleBadge");
      const manTitleWrap = document.getElementById("stdSignerManualTitleWrap");
      const manTitleInp = document.getElementById("stdSignerManualTitle");
      const nameSel = document.getElementById("stdSignerNameSel");
      const manualNameInp = document.getElementById("stdSignerManualName");
      if (stdSignerRoleKey === "__other_role__") {
        if (manTitleWrap) manTitleWrap.style.display = "block";
        const t = (manTitleInp && manTitleInp.value.trim()) || "NGƯỜI KÝ";
        if (badge) badge.textContent = t.replace(/\s*\|\s*/g, " / ").toUpperCase();
        populateNameDropdownFromSpec(nameSel, manualNameInp, null);
        if (nameSel && manualNameInp) {
          nameSel.value = OPT_MANUAL;
          manualNameInp.style.display = "block";
        }
        if (manTitleInp) manTitleInp.focus();
      } else {
        if (manTitleWrap) manTitleWrap.style.display = "none";
        const spec = roles.find((r) => r.key === stdSignerRoleKey) || roles[0];
        if (badge && spec) badge.textContent = spec.issuingTitle.replace(/\n/g, " / ");
        populateNameDropdownFromSpec(nameSel, manualNameInp, spec);
      }
      updateTemplatePreview();
    };
    document.getElementById("stdSignerManualTitle").oninput = () => {
      const badge = document.getElementById("stdIssuingTitleBadge");
      const raw = document.getElementById("stdSignerManualTitle").value.trim().replace(/\s*\|\s*/g, " / ").toUpperCase();
      if (badge) badge.textContent = raw || "NGƯỜI KÝ";
      updateTemplatePreview();
    };
    document.getElementById("stdSignerNameSel").onchange = (e) => {
      const mInp = document.getElementById("stdSignerManualName");
      const isMan = e.target.value === OPT_MANUAL;
      mInp.style.display = isMan ? "block" : "none";
      if (isMan) mInp.focus();
      updateTemplatePreview();
    };
    document.getElementById("stdSignerManualName").oninput = updateTemplatePreview;

    document.getElementById("btnTeamLayGrid2").onclick = () => {
      stdTeamLayout = "grid2";
      markGalDirty();
      renderTeamSignMembersUI();
      updateTemplatePreview();
    };
    document.getElementById("btnTeamLaySplit2").onclick = () => {
      stdTeamLayout = "split2";
      markGalDirty();
      renderTeamSignMembersUI();
      updateTemplatePreview();
    };
    document.getElementById("chkTeamShowHeading").onchange = (e) => {
      stdTeamShowHeading = e.target.checked;
      markGalDirty();
      renderTeamSignMembersUI();
      updateTemplatePreview();
    };
    document.getElementById("stdTeamHeadingText").oninput = (e) => {
      stdTeamHeadingText = e.target.value;
      markGalDirty();
      updateTemplatePreview();
    };
    document.getElementById("btnSaveTeamOrderPrefs").onclick = () => persistCurrentTeamOrderPrefs(true);

    document.getElementById("btnAddTeamMember").onclick = () => {
      const sources = PCDT.getTeamMemberSourceOptions
        ? PCDT.getTeamMemberSourceOptions()
        : (PCDT.getAllSubordinateUnitsForDirectory ? PCDT.getAllSubordinateUnitsForDirectory() : []);
      const usedSlugs = new Set(stdTeamSignMembers.map((m) => m.deptSlug));
      const nextUnit = sources.find((u) => !usedSlugs.has(u.slug)) || sources[0] || { slug: "kt", name: "PHÒNG KỸ THUẬT", code: "KT" };
      const deptSigners = nextUnit.slug === "ktt"
        ? (PCDT.getSignersByOrgGroup ? PCDT.getSignersByOrgGroup("ktt") : [])
        : (PCDT.getDeptSigners ? PCDT.getDeptSigners(nextUnit.slug) : []);
      const firstNamed = deptSigners.find((d) => String(d.name || "").trim()) || deptSigners[0];
      const rawRole = (firstNamed && firstNamed.approvalTitle) || (nextUnit.slug === "ktt" ? "Kế toán trưởng" : "Trưởng phòng");
      const newTeamRole = stdTeamSignMembers.length === 0 ? "Tổ trưởng" : "Thành viên";
      const wordTitle = PCDT.buildShortTeamSignTitle
        ? PCDT.buildShortTeamSignTitle(rawRole, nextUnit.slug, nextUnit.name, nextUnit.code, newTeamRole).replace(/\r?\n/g, " / ")
        : rawRole.toUpperCase();
      stdTeamSignMembers.push({
        id: "",
        checked: true,
        teamRole: newTeamRole,
        deptSlug: nextUnit.slug,
        deptRole: rawRole,
        wordTitle,
        name: (firstNamed && firstNamed.name) || "",
        honorific: "Ông",
        isAdhoc: true
      });
      markGalDirty();
      renderTeamSignMembersUI();
      updateTemplatePreview();
    };

    document.getElementById("stdChairRoleSel").onchange = (e) => {
      stdChairRoleKey = e.target.value;
      const spec = PCDT.findSignerRoleSpec ? PCDT.findSignerRoleSpec(stdChairRoleKey) : null;
      populateNameDropdownFromSpec(document.getElementById("stdChairNameSel"), document.getElementById("stdChairManualName"), spec);
      updateTemplatePreview();
    };
    document.getElementById("stdChairNameSel").onchange = (e) => {
      const mInp = document.getElementById("stdChairManualName");
      const isMan = e.target.value === OPT_MANUAL;
      mInp.style.display = isMan ? "block" : "none";
      if (isMan) mInp.focus();
      updateTemplatePreview();
    };
    document.getElementById("stdChairManualName").oninput = updateTemplatePreview;
    document.getElementById("stdSecretaryName").oninput = updateTemplatePreview;
    document.getElementById("stdRecipientsText").oninput = updateTemplatePreview;
    if (document.getElementById("stdCopyCountInput")) {
      document.getElementById("stdCopyCountInput").oninput = () => {
        syncStdSignerRolesAndRecipients(true);
        updateTemplatePreview();
      };
    }
    if (document.getElementById("stdTeamColsSel")) {
      document.getElementById("stdTeamColsSel").onchange = () => {
        markGalDirty();
        updateTemplatePreview();
      };
    }
    if (document.getElementById("chkTeamLeaderBottom")) {
      document.getElementById("chkTeamLeaderBottom").onchange = () => {
        markGalDirty();
        updateTemplatePreview();
      };
    }
    if (document.getElementById("btnGalFullscreen")) {
      const isFs = new URLSearchParams(window.location.search).get("fs") === "1";
      if (isFs) document.getElementById("btnGalFullscreen").textContent = "❐ Thu gọn";
      document.getElementById("btnGalFullscreen").onclick = () => {
        if (!sendToParent({ type: "TOGGLE_FULLSCREEN" })) {
          try {
            if (!document.fullscreenElement && document.documentElement.requestFullscreen) document.documentElement.requestFullscreen();
            else if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen();
          } catch (_e) {}
        }
      };
    }

    // Events: Chèn Ý kiến phê duyệt độc lập
    document.getElementById("btnAddApprovalOnly").onclick = () => {
      approvalOnlyList.push(createApproverItem(pickNextApproverRole(approvalOnlyList)));
      renderApproverListUI("appOnlyListContainer", approvalOnlyList, updateApprovalOnlyPreview);
      updateApprovalOnlyPreview();
    };
    document.getElementById("appOnlyBlanks").oninput = (e) => {
      saveStoredNumber(APPROVAL_BLANKS_STORAGE_KEY, e.target.value, 4, 15);
      updateApprovalOnlyPreview();
    };

    // Events: Tờ trình / Báo cáo nội bộ
    document.getElementById("btnIntTypeTTr").onclick = () => {
      intDocHeading = "TỜ TRÌNH";
      updateHeadingButtons();
      updateTemplatePreview();
    };
    document.getElementById("btnIntTypeBC").onclick = () => {
      intDocHeading = "BÁO CÁO";
      updateHeadingButtons();
      updateTemplatePreview();
    };
    document.getElementById("btnAddIntDept").onclick = () => {
      intDeptsList.push(createDeptItem(pickNextDeptSlug(intDeptsList), "truong"));
      renderInternalDeptsUI();
      updateTemplatePreview();
    };
    document.getElementById("btnAddIntApprover").onclick = () => {
      intApproversList.push(createApproverItem(pickNextApproverRole(intApproversList)));
      renderApproverListUI("intApproversContainer", intApproversList, updateTemplatePreview);
      updateTemplatePreview();
    };
    document.getElementById("intSignBlanks").oninput = (e) => {
      saveStoredNumber(SIGN_BLANKS_STORAGE_KEY, e.target.value, 4, 10);
      updateTemplatePreview();
    };
    document.getElementById("intAppBlanks").oninput = (e) => {
      saveStoredNumber(APPROVAL_BLANKS_STORAGE_KEY, e.target.value, 4, 15);
      updateTemplatePreview();
    };

    document.getElementById("bm6DocTypeSelect").onchange = updateTemplatePreview;
    document.getElementById("bm18LetterSelect").onchange = updateTemplatePreview;

    document.getElementById("galSearchInput").oninput = renderTemplateList;
    document.querySelectorAll("#galFilterPills .pill").forEach((p) => {
      p.onclick = () => {
        activeGroup = p.getAttribute("data-grp") || "all";
        document.querySelectorAll("#galFilterPills .pill").forEach((x) => x.classList.toggle("active", x === p));
        renderTemplateList();
      };
    });

    document.getElementById("btnGalInsert").onclick = handleInsertClick;
    document.getElementById("btnGalClose").onclick = requestCloseGalDialog;
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        e.preventDefault();
        if (activeGalModalResolve) closeGalModal("stay");
        else requestCloseGalDialog();
      }
    });

    // Khởi tạo nhóm tổ chức mặc định từ Vai trò đang chọn / ⭐ Phòng của tôi
    switchStdOrgGroup(initOrgGroup, initLevel, initUnit);

    // Chuyển giao diện theo mode
    if (mode === "approval") {
      document.getElementById("galIcon").textContent = "✍️";
      document.getElementById("galTitle").textContent = "CHÈN Ý KIẾN PHÊ DUYỆT CỦA LÃNH ĐẠO";
      document.getElementById("galSub").textContent = "Chọn chức danh để lọc Họ và tên từ danh bạ (nhớ số dòng D-Office gần nhất)";
      document.getElementById("galLeftCol").classList.add("hidden");
      document.getElementById("templateConfigPane").style.display = "none";
      document.getElementById("approvalOnlyPane").style.display = "block";
      renderApproverListUI("appOnlyListContainer", approvalOnlyList, updateApprovalOnlyPreview);
      updateApprovalOnlyPreview();
    } else if (mode === "header") {
      document.getElementById("galIcon").textContent = "🏛️";
      document.getElementById("galTitle").textContent = "CHÈN QUỐC HIỆU & CƠ QUAN BAN HÀNH";
      document.getElementById("galSub").textContent = "Chọn khối Chuyên môn, Đảng, Công đoàn, Đoàn Thanh niên hoặc Các Tổ trực thuộc Công ty";
      document.getElementById("galLeftCol").classList.add("hidden");
      document.getElementById("approvalOnlyPane").style.display = "none";
      document.getElementById("templateConfigPane").style.display = "block";
      document.getElementById("tplHeaderSummaryCard").style.display = "none";
      document.getElementById("optInternalBox").style.display = "none";
      document.getElementById("optStandardSignerBox").style.display = "block";
      document.getElementById("stdBoxTitle").textContent = "Chọn Cơ quan ban hành & Loại văn bản";
      document.getElementById("stdHeaderDocTypeWrap").style.display = "block";
      document.getElementById("stdRegularSignerWrap").style.display = "none";
      document.getElementById("stdTeamMembersSignWrap").style.display = "none";
      document.getElementById("stdMinutesSignerWrap").style.display = "none";
      document.getElementById("stdRecipientsWrap").style.display = "none";
      updateTemplatePreview();
    } else if (mode === "signature") {
      document.getElementById("galIcon").textContent = "✒️";
      document.getElementById("galTitle").textContent = "CHÈN NƠI NHẬN & KHỐI CHỮ KÝ";
      document.getElementById("galSub").textContent = "Chọn khối/tổ chức, Chức danh & Họ tên người ký (tự động KT. / TM., hỗ trợ nhiều thành viên Tổ)";
      document.getElementById("galLeftCol").classList.add("hidden");
      document.getElementById("approvalOnlyPane").style.display = "none";
      document.getElementById("templateConfigPane").style.display = "block";
      document.getElementById("tplHeaderSummaryCard").style.display = "none";
      document.getElementById("optInternalBox").style.display = "none";
      document.getElementById("optStandardSignerBox").style.display = "block";
      document.getElementById("stdBoxTitle").textContent = "Chọn Thành phần ký & Nơi nhận";
      document.getElementById("stdHeaderDocTypeWrap").style.display = "none";
      document.getElementById("stdRegularSignerWrap").style.display = "block";
      document.getElementById("stdMinutesSignerWrap").style.display = "none";
      document.getElementById("stdRecipientsWrap").style.display = "block";
      syncStdSignerRolesAndRecipients(true);
      updateTemplatePreview();
    } else if (mode === "internal") {
      document.getElementById("galIcon").textContent = "📑";
      document.getElementById("galTitle").textContent = "TỜ TRÌNH / BÁO CÁO NỘI BỘ PHÒNG BAN (D-OFFICE)";
      document.getElementById("galSub").textContent = "Phòng soạn thảo luôn ký bên phải · Đồng trình xếp bên trái · Tự lưu tên mới vào danh bạ";
      document.getElementById("galLeftCol").classList.add("hidden");
      document.getElementById("approvalOnlyPane").style.display = "none";
      document.getElementById("templateConfigPane").style.display = "block";
      document.getElementById("tplHeaderSummaryCard").style.display = "none";
      selectTemplate("BM20");
    } else if (mode === "single") {
      const meta = (PCDT.QD739_TEMPLATES || []).find((t) => t.code === initialTpl) || { title: initialTpl, desc: "" };
      document.getElementById("galIcon").textContent = "📄";
      document.getElementById("galTitle").textContent = `TẠO MẪU ${meta.title.toUpperCase()} (QĐ 739/EVN)`;
      document.getElementById("galSub").textContent = "Chọn nhanh 5 nhóm tổ chức, Thành phần ký (tự động KT.) và Nơi nhận trước khi chèn vào Word";
      document.getElementById("galLeftCol").classList.add("hidden");
      document.getElementById("approvalOnlyPane").style.display = "none";
      document.getElementById("templateConfigPane").style.display = "block";
      document.getElementById("tplHeaderSummaryCard").style.display = "none";
      selectTemplate(initialTpl);
    } else {
      document.getElementById("approvalOnlyPane").style.display = "none";
      document.getElementById("templateConfigPane").style.display = "block";
      selectTemplate("BM2");
    }
  }

  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    Office.onReady(() => initGallery());
  } else {
    document.addEventListener("DOMContentLoaded", initGallery);
  }
})();
