window.PCDT = window.PCDT || {};

/**
 * Trợ lý Soạn thảo AI & Điền biểu mẫu (v3.0) — Dialog 2 cột
 * - Cột trái: chế độ, mẫu Prompt, văn bản mẫu, tài liệu nguồn đa định dạng (trích xuất cục bộ), yêu cầu bổ sung
 * - Cột phải: Xem đẹp NĐ 30 / QĐ 739, Chỉnh sửa Markdown, Biểu mẫu (điền bảng), Phân tích & Bảo mật
 * - Gửi lệnh về Word host qua Office.context.ui.messageParent: INSERT_COMPOSED_DOC / REPLACE_SELECTION_OOXML / APPLY_TABLE_FILL_PLAN
 */
(function (PCDT) {
  const AUTOSAVE_KEY = "pcdt_composer_autosave_v30";
  const MAX_FILE_BYTES = 40 * 1024 * 1024;
  const DOC_TYPES = [
    "Kế hoạch", "Báo cáo", "Tờ trình", "Công văn", "Quyết định", "Thông báo",
    "Nghị quyết", "Chương trình", "Hướng dẫn", "Tờ trình nội bộ"
  ];

  const state = {
    mode: "standard",
    bloc: "pcdt",
    level: "company",
    unit: "",
    prompts: [],
    currentPromptId: "",
    attachments: [],
    srcEdited: false,
    styleSample: null,
    wordCtx: null,
    draft: "",
    analysis: "",
    shieldSession: null,
    tablePlan: null,
    historyId: "",
    running: false,
    abortCtrl: null,
    dirty: false,
    timerHandle: null,
    startedAt: 0,
    zoom: 100,
    lastFocusedInput: null,
    peDirty: false,
    renderPending: false,
    streaming: false,
    scope: "external"
  };

  const $ = (id) => document.getElementById(id);
  const engine = () => PCDT.AiComposerEngine;
  const shield = () => PCDT.PrivacyShield;

  function esc(s) {
    return String(s ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function normText(str) {
    return String(str || "").normalize("NFC").replace(/uỷ/g, "ủy").replace(/\s+/g, " ").trim().toLowerCase();
  }

  function setStage(text, isErr = false) {
    const el = $("stageText");
    if (!el) return;
    el.classList.toggle("err", Boolean(isErr));
    el.innerHTML = state.running && !isErr ? `<span class="spinner"></span>${esc(text)}` : esc(text);
    el.title = text;
  }

  function isInOfficeDialog() {
    return (
      typeof Office !== "undefined" &&
      Office.context &&
      Office.context.ui &&
      typeof Office.context.ui.messageParent === "function"
    );
  }

  function sendToParent(obj) {
    if (isInOfficeDialog()) {
      try {
        Office.context.ui.messageParent(JSON.stringify(obj));
        return true;
      } catch (err) {
        setStage("Không gửi được lệnh về Word: " + err.message, true);
        return false;
      }
    }
    return false;
  }

  // =========================================================================
  // MODAL XÁC NHẬN DÙNG CHUNG (xóa / thoát khi chưa lưu / Vision Cloud)
  // =========================================================================
  function confirmModal({ title = "Xác nhận", message = "", buttons = [] }) {
    return new Promise((resolve) => {
      const bd = $("cmpModalBackdrop");
      $("cmpModalTitle").textContent = title;
      $("cmpModalMsg").textContent = message;
      const actions = $("cmpModalActions");
      actions.innerHTML = "";
      const finish = (val) => {
        bd.classList.remove("show");
        bd._resolver = null;
        resolve(val);
      };
      bd._resolver = finish;
      (buttons.length ? buttons : [{ label: "Đóng", value: false }]).forEach((b) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn " + (b.cls || "");
        btn.textContent = b.label;
        btn.onclick = () => finish(b.value);
        actions.appendChild(btn);
      });
      bd.classList.add("show");
      const last = actions.lastElementChild;
      if (last) setTimeout(() => last.focus(), 30);
    });
  }

  async function askConfirmDelete(what) {
    return await confirmModal({
      title: "Xác nhận xóa",
      message: `Bạn có chắc chắn muốn xóa ${what}?\nThao tác này không thể hoàn tác.`,
      buttons: [
        { label: "Hủy", value: false },
        { label: "🗑️ Xóa", cls: "btn-danger", value: true }
      ]
    });
  }

  // =========================================================================
  // HỒ SƠ ĐƠN VỊ: KHỐI / CẤP / ĐƠN VỊ / LOẠI VĂN BẢN / NGƯỜI KÝ / NƠI NHẬN
  // =========================================================================
  function profileIdForBloc() {
    return state.bloc === "team" ? "pcdt" : state.bloc;
  }

  function populateLevels(preferredLevel) {
    const sel = $("fmtLevelSel");
    sel.innerHTML = "";
    if (state.bloc === "team") {
      sel.innerHTML = `<option value="team">Tổ trực thuộc Công ty</option>`;
      state.level = "team";
      sel.disabled = true;
      $("fmtUnitLabel").textContent = "Chọn Tổ trực thuộc";
      return;
    }
    sel.disabled = false;
    $("fmtUnitLabel").textContent =
      state.bloc === "pcdt"
        ? state.level === "company"
          ? "Phòng tham mưu (số /PCĐT-...)"
          : state.level === "dept"
          ? "Phòng đứng tên nội bộ"
          : "Đơn vị trực thuộc ban hành"
        : "Đơn vị ban hành";
    const def = PCDT.getProfileDefinition ? PCDT.getProfileDefinition(state.bloc) : { levels: [] };
    let levels = (def.levels || []).filter((l) => l.id !== "team");
    if (levels.length === 0) levels.push({ id: "company", label: "Cấp Công ty" });

    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    const rule = PCDT.resolveAllowedContextForRoleAndScope
      ? PCDT.resolveAllowedContextForRoleAndScope(activeRole, state.scope, state.bloc)
      : { constrained: false };
    if (rule.constrained && Array.isArray(rule.allowedLevels)) {
      const filtered = levels.filter((l) => rule.allowedLevels.includes(l.id));
      if (filtered.length > 0) levels = filtered;
      if (state.scope === "internal" && rule.allowTeamInInternal && !levels.some((l) => l.id === "team")) {
        levels.push({ id: "team", label: "Tổ trực thuộc Công ty (Tổ Thẩm định / CG)" });
      }
    }

    levels.forEach((l) => {
      const o = document.createElement("option");
      o.value = l.id;
      o.textContent = l.label;
      sel.appendChild(o);
    });
    state.level = levels.some((l) => l.id === preferredLevel) ? preferredLevel : levels[0].id;
    sel.value = state.level;
  }

  function populateUnits(preferredUnit) {
    const sel = $("fmtUnitSel");
    sel.innerHTML = "";
    let options = [];
    if (state.bloc === "team") {
      options = (PCDT.getCompanyTeams ? PCDT.getCompanyTeams() : []).map((t) => ({ id: t.id, label: t.name }));
    } else {
      options = PCDT.getUnitOptionsForLevel ? PCDT.getUnitOptionsForLevel(state.bloc, state.level) : [];
    }
    options.forEach((o) => {
      const opt = document.createElement("option");
      opt.value = o.id;
      opt.textContent = o.label;
      sel.appendChild(opt);
    });
    const cleanPref = String(preferredUnit || "").replace(/^dept_/i, "");
    const matchedUnit = options.find((o) => o.id === preferredUnit) || options.find((o) => o.id === cleanPref);
    state.unit = matchedUnit ? matchedUnit.id : options[0] ? options[0].id : "";
    sel.value = state.unit;
  }

  function populateDocTypes(preferred) {
    const sel = $("fmtDocTypeSel");
    const list = DOC_TYPES.slice();
    if (preferred && !list.includes(preferred)) list.push(preferred);
    sel.innerHTML = list.map((d) => `<option value="${esc(d)}">${esc(d)}</option>`).join("");
    sel.value = preferred && list.includes(preferred) ? preferred : "Kế hoạch";
  }

  function getRoleChoices() {
    const catalog = PCDT.getSignerRoleCatalog ? PCDT.getSignerRoleCatalog() : [];
    const pid = profileIdForBloc();
    let base = [];
    if (state.bloc === "team") return [];
    if (pid === "pcdt") {
      if (state.level === "dept" || state.level === "unit") {
        const slug = String(state.unit || "vp").replace(/^dept_/i, "").toLowerCase();
        base = catalog.filter((r) => r.group === "dept" && r.deptCode === slug);
      } else {
        base = catalog.filter((r) => r.key === "gd" || r.key === "pgd");
      }
    } else {
      base = catalog.filter((r) => r.khoi === pid);
    }
    const seen = new Set(base.map((r) => normText(r.approvalTitle || r.label)));
    const curSlug = String(state.unit || "").replace(/^dept_/i, "").toLowerCase();
    (PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : []).forEach((s) => {
      if (s.group === "team") return;
      const matches =
        pid === "pcdt"
          ? state.level === "dept" || state.level === "unit"
            ? s.group === "dept" && s.deptCode === curSlug
            : s.group === "approver" && s.khoi === "pcdt"
          : s.khoi === pid;
      const appTitle = String(s.approvalTitle || "").trim();
      if (!matches || !appTitle || seen.has(normText(appTitle))) return;
      seen.add(normText(appTitle));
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
      if (pid === "pcdt" && state.level === "unit") {
        base = [
          { key: `unit_gd_${curSlug}`, label: "Giám đốc (Trưởng đơn vị)", group: "unit", khoi: "pcdt", deptCode: curSlug, approvalTitle: "Giám đốc", issuingTitle: "GIÁM ĐỐC" },
          { key: `unit_pgd_${curSlug}`, label: "Phó Giám đốc đơn vị", group: "unit", khoi: "pcdt", deptCode: curSlug, approvalTitle: "Phó Giám đốc", issuingTitle: "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC" }
        ];
      } else {
        base = catalog.filter((r) => r.key === "gd" || r.key === "pgd");
      }
    }
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    const rule = PCDT.resolveAllowedContextForRoleAndScope
      ? PCDT.resolveAllowedContextForRoleAndScope(activeRole, state.scope, state.bloc)
      : { constrained: false };
    if (rule.constrained) {
      if (rule.signerMode === "bgd") {
        const bgdOnly = base.filter((r) => r.key === "gd" || r.key === "pgd" || /^(?:giám đốc|phó giám đốc)$/i.test(String(r.approvalTitle || "").trim()));
        if (bgdOnly.length > 0) return bgdOnly;
      } else if (rule.signerMode === "dept_head") {
        const headOnly = base.filter((r) => /^(?:trưởng phòng|phó trưởng phòng|chánh văn phòng|phó chánh văn phòng|tổ trưởng|tổ phó)/i.test(String(r.approvalTitle || r.label || "").trim()));
        if (headOnly.length > 0) return headOnly;
      } else if (rule.signerMode === "unit_head") {
        const unitOnly = base.filter((r) => /^(?:giám đốc|phó giám đốc)/i.test(String(r.approvalTitle || r.label || "").trim()));
        if (unitOnly.length > 0) return unitOnly;
      }
    }
    return base;
  }

  function namesForRole(spec) {
    if (!spec) return [];
    const list = PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : [];
    const target = normText(spec.approvalTitle || spec.label);
    const out = [];
    const seen = new Set();
    list.forEach((s) => {
      if (s.group === "team") return;
      const nm = String(s.name || "").trim();
      if (!nm || seen.has(nm)) return;
      const sameRole = normText(s.approvalTitle || "") === target || normText(s.title || "") === normText(spec.issuingTitle || "");
      const sameDept = spec.deptCode ? s.deptCode === spec.deptCode : true;
      if (sameRole && sameDept) {
        seen.add(nm);
        out.push(nm);
      }
    });
    return out;
  }

  function renderUserRoleSwitcher() {
    const sel = $("cmpUserRoleSel");
    if (!sel) return;
    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
    const allRoles = PCDT.getUserRoles ? PCDT.getUserRoles() : [];
    if (allRoles.length === 0) {
      sel.style.display = "none";
      sel.innerHTML = "";
      return;
    }
    const curBloc = $("cmpBlocSel") ? $("cmpBlocSel").value : (state.bloc || "pcdt");
    const blocRoles = allRoles.filter((r) => r.orgGroup === curBloc || (curBloc !== "team" && r.profileId === curBloc));
    const active = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    sel.style.display = "inline-block";
    if (blocRoles.length === 0) {
      sel.innerHTML = `<option value="__other__">👤 Chưa khai báo (Người khác / tự chọn)</option>`;
      sel.value = "__other__";
      return;
    }
    sel.innerHTML =
      blocRoles
        .map((r) => {
          const prefix = r.isPrimary ? "⭐ " : "👤 ";
          const code = r.saveCode ? ` (${r.saveCode})` : "";
          return `<option value="${esc(r.id)}">${esc(prefix + (r.roleTitle || r.unitId) + code)}</option>`;
        })
        .join("") + `<option value="__other__">✏️ Với vai trò khác (người khác)...</option>`;
    const validActive = active && blocRoles.some((r) => r.id === active.id);
    sel.value = prof.customRoleActive ? "__other__" : (validActive ? active.id : blocRoles[0].id);
  }

  function syncScopeButtonsUI() {
    const ext = $("btnFmtScopeExternal");
    const intl = $("btnFmtScopeInternal");
    if (!ext || !intl) return;
    const isExt = state.level === "company" || state.level === "unit";
    ext.classList.toggle("btn-soft", isExt);
    intl.classList.toggle("btn-soft", !isExt);
  }

  function populateSigners() {
    const roleSel = $("fmtSignerRoleSel");
    const nameSel = $("fmtSignerNameSel");
    const manual = $("fmtSignerManual");
    const manualTitle = $("fmtSignerManualTitle");
    roleSel.innerHTML = "";
    nameSel.innerHTML = "";

    if (state.bloc === "team") {
      const members = PCDT.getTeamSigners ? PCDT.getTeamSigners(state.unit) : [];
      roleSel.innerHTML = `<option value="team">Thành viên Tổ (bố cục đã lưu)</option>`;
      nameSel.innerHTML = `<option value="team">${members.length} thành viên đã khai báo</option>`;
      roleSel.disabled = true;
      nameSel.disabled = true;
      manual.style.display = "none";
      if (manualTitle) manualTitle.style.display = "none";
      return;
    }
    roleSel.disabled = false;
    nameSel.disabled = false;
    const roles = getRoleChoices();
    roles.forEach((r) => {
      const o = document.createElement("option");
      o.value = r.key;
      o.textContent = r.label;
      roleSel.appendChild(o);
    });
    const otherOpt = document.createElement("option");
    otherOpt.value = "__other_role__";
    otherOpt.textContent = "✏️ Với vai trò khác (tự nhập)...";
    roleSel.appendChild(otherOpt);

    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : null;
    const smart = PCDT.resolveSmartDefaultSignerForActiveRole
      ? PCDT.resolveSmartDefaultSignerForActiveRole(state.bloc, profileIdForBloc(), state.level, state.unit, roles)
      : null;
    let preferredKey = roles[0] ? roles[0].key : "";
    let preferredName = "";
    if (smart && smart.signerRoleKey) {
      preferredKey = smart.signerRoleKey;
      preferredName = smart.preferredSignerName || "";
    } else if (prof && prof.defaultSignerId && (!smart || !smart.isCustomMode)) {
      const sig = (PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : []).find((s) => s.id === prof.defaultSignerId);
      if (sig) {
        const m = roles.find((r) => normText(r.approvalTitle) === normText(sig.approvalTitle || ""));
        if (m) preferredKey = m.key;
      }
    }
    roleSel.value = preferredKey;
    refreshSignerNames(preferredName);
  }

  function refreshSignerNames(preferredName = "") {
    const roleVal = $("fmtSignerRoleSel").value;
    const manualTitle = $("fmtSignerManualTitle");
    const nameSel = $("fmtSignerNameSel");
    const manual = $("fmtSignerManual");
    if (roleVal === "__other_role__") {
      if (manualTitle) manualTitle.style.display = "block";
      const allNames = [];
      const seen = new Set();
      (PCDT.getSignersDirectory ? PCDT.getSignersDirectory() : []).forEach((s) => {
        const nm = String(s.name || "").trim();
        if (s.group !== "team" && nm && !seen.has(nm)) {
          seen.add(nm);
          allNames.push(nm);
        }
      });
      nameSel.innerHTML =
        `<option value="__manual__">✏️ Nhập họ tên khác...</option>` +
        allNames.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join("") +
        `<option value="__none__">— Không ghi tên —</option>`;
      nameSel.value = "__manual__";
      manual.style.display = "block";
      return;
    }
    if (manualTitle) manualTitle.style.display = "none";
    const roles = getRoleChoices();
    const spec = roles.find((r) => r.key === roleVal) || roles[0];
    const names = namesForRole(spec);
    if (preferredName && !names.includes(preferredName)) names.unshift(preferredName);
    nameSel.innerHTML =
      names.map((n) => `<option value="${esc(n)}">${esc(n)}</option>`).join("") +
      `<option value="__none__">— Không ghi tên —</option><option value="__manual__">✏️ Nhập tay họ tên khác...</option>`;
    nameSel.value = preferredName && names.includes(preferredName) ? preferredName : names[0] || "__manual__";
    manual.style.display = nameSel.value === "__manual__" ? "block" : "none";
  }

  function refreshRecipients() {
    const pid = profileIdForBloc();
    const copyCount = ($("fmtCopyCount")?.value || "").trim();
    let rec = "";
    if (state.bloc === "team") {
      rec = PCDT.buildSuggestedRecipientsForUnit
        ? PCDT.buildSuggestedRecipientsForUnit("pcdt", "team", state.unit, "", copyCount)
        : "- Như trên;\n- Lưu: VT.";
    } else if (PCDT.buildSuggestedRecipientsForUnit) {
      rec = PCDT.buildSuggestedRecipientsForUnit(pid, state.level, state.unit, "", copyCount);
    }
    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : null;
    if (!copyCount && prof && prof.configured && !prof.customRoleActive && prof.customRecipients && prof.defaultProfileId === pid && prof.defaultUnitId === state.unit) {
      rec = prof.customRecipients;
    }
    $("fmtRecipients").value = rec || "- Như trên;\n- Lưu: VT.";
    updateFmtSummaryLine();
  }

  function updateFmtSummaryLine() {
    const el = $("fmtSummaryLine");
    if (!el) return;
    const docType = $("fmtDocTypeSel")?.value || "Kế hoạch";
    const info = getIssuingInfo();
    const unitName = info.agencyName || $("fmtUnitSel")?.selectedOptions?.[0]?.textContent || "Đơn vị";
    const sp = getSignerPayload();
    const signerTitle = sp && sp.teamSigners
      ? (sp.teamSigners.teamName || "Tổ ký")
      : ((sp && sp.signerOverride && sp.signerOverride.name) || (sp && sp.signerOverride && sp.signerOverride.title) || "Lãnh đạo ký");
    const recLines = ($("fmtRecipients")?.value || "").split(/\r?\n/).map((s) => s.trim()).filter(Boolean);
    const saveLine = recLines.find((l) => /Lưu:/i.test(l)) || "";
    el.textContent = `· ${docType} · ${unitName} · ${signerTitle.replace(/\n/g, " ")}${saveLine ? ` · ${saveLine.replace(/^-+\s*/, "")}` : ""}`;
  }

  function getIssuingInfo() {
    if (!PCDT.resolveIssuingInfo) return { scope: state.scope || "external", issueLevel: state.level || "" };
    const base = PCDT.resolveIssuingInfo(profileIdForBloc(), state.level, state.unit) || {};
    return { ...base, scope: state.scope || "external", issueLevel: state.level || base.issueLevel || "" };
  }

  function buildTeamSignersPayload() {
    const teams = PCDT.getCompanyTeams ? PCDT.getCompanyTeams() : [];
    const team = teams.find((t) => t.id === state.unit);
    const signers = PCDT.getTeamSigners ? PCDT.getTeamSigners(state.unit) : [];
    if (!team || signers.length === 0) return null;
    const members = signers.map((s) => {
      const meta = PCDT.parseTeamMemberMeta ? PCDT.parseTeamMemberMeta(s.note) : {};
      return {
        title: String(s.title || "THÀNH VIÊN").replace(/\s*\/\s*/g, "\n").trim().toUpperCase(),
        name: String(s.name || "").trim(),
        teamRole: s.approvalTitle || "Thành viên",
        honorific: meta.honorific || "Ông"
      };
    });
    return {
      layout: team.layout || (/chuyên\s+gia/i.test(team.name) ? "split2" : "grid2"),
      teamName: team.name,
      showHeading: typeof team.showHeading === "boolean" ? team.showHeading : team.layout !== "split2",
      headingText: team.headingText || `${team.name}./.`,
      colsPerRow: team.colsPerRow || 2,
      leaderAtBottom: typeof team.leaderAtBottom === "boolean" ? team.leaderAtBottom : true,
      includeRecipients: Boolean($("fmtRecipients").value.trim()),
      members
    };
  }

  function getSignerPayload() {
    if (state.bloc === "team" || state.level === "team") {
      const teamSigners = buildTeamSignersPayload();
      return {
        signerOverride: teamSigners ? teamSigners.members[0] : { title: "TỔ TRƯỞNG", name: "" },
        teamSigners
      };
    }
    const roleVal = $("fmtSignerRoleSel").value;
    const roles = getRoleChoices();
    const spec = roleVal === "__other_role__" ? null : roles.find((r) => r.key === roleVal) || roles[0];
    const nameVal = $("fmtSignerNameSel").value;
    let name = "";
    let isManual = false;
    if (nameVal === "__manual__") {
      name = $("fmtSignerManual").value.trim();
      isManual = true;
    } else if (nameVal !== "__none__") {
      name = nameVal;
    }
    const manualTitleTxt = $("fmtSignerManualTitle") ? $("fmtSignerManualTitle").value.trim() : "";
    const resolvedTitle = roleVal === "__other_role__"
      ? (manualTitleTxt ? manualTitleTxt.toUpperCase() : "NGƯỜI KÝ")
      : ((spec && spec.issuingTitle) || "GIÁM ĐỐC");
    return {
      signerOverride: { title: resolvedTitle, name },
      teamSigners: null,
      spec,
      isManual
    };
  }

  function getApproversPayload() {
    if (!$("fmtApprovalChk").checked) return null;
    const role = $("fmtApprovalRoleSel").value || "Phó Giám đốc";
    const approver = (PCDT.getApproverSigners ? PCDT.getApproverSigners() : []).find(
      (s) => normText(s.approvalTitle || "") === normText(role) && String(s.name || "").trim()
    );
    return [{ role, name: approver ? approver.name : "" }];
  }

  // =========================================================================
  // THƯ VIỆN MẪU PROMPT
  // =========================================================================
  function promptMatchesBloc(p) {
    if ($("promptShowAll").checked) return true;
    const b = String(p.bloc || "pcdt");
    if (state.bloc === "pcdt") return ["pcdt", "internal", "form"].includes(b);
    if (state.bloc === "team") return ["team", "form"].includes(b);
    if (state.bloc === "dang") return b === "dang";
    return ["congdoan", "doan"].includes(b);
  }

  function renderPromptSelect(keepId) {
    const sel = $("promptSel");
    let list = state.prompts.filter(promptMatchesBloc);
    if (list.length === 0) list = state.prompts.slice();
    sel.innerHTML = list.map((p) => `<option value="${esc(p.id)}">${esc(p.title)}</option>`).join("");
    const target = list.some((p) => p.id === keepId) ? keepId : list[0] ? list[0].id : "";
    sel.value = target;
    if (target !== state.currentPromptId) applyPromptSelection(target, true);
  }

  function currentPrompt() {
    return state.prompts.find((p) => p.id === state.currentPromptId) || null;
  }

  function applyPromptSelection(promptId, fillDirective) {
    state.currentPromptId = promptId;
    const p = currentPrompt();
    if (!p) return;
    if (p.docType) populateDocTypes(p.docType);
    if (p.bloc === "internal") {
      $("fmtApprovalChk").checked = true;
      if (state.bloc === "pcdt" && [...$("fmtLevelSel").options].some((o) => o.value === "dept") && state.level !== "dept") {
        state.level = "dept";
        $("fmtLevelSel").value = "dept";
        const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
        populateUnits(PCDT.findMatchingUnitIdForLevel ? PCDT.findMatchingUnitIdForLevel("pcdt", "dept", prof) : "");
        populateSigners();
        refreshRecipients();
      }
    }
    if (fillDirective && p.defaultDirective && !$("directiveInput").value.trim()) {
      $("directiveInput").value = p.defaultDirective;
    }
    renderPretty();
  }

  function openPromptEditor() {
    const p = currentPrompt();
    if (!p) return setStage("Chưa chọn mẫu Prompt nào.", true);
    $("peTitle").value = p.title || "";
    $("peDocType").value = p.docType || "";
    $("peCodeSuffix").value = p.codeSuffix || "";
    $("peDirective").value = p.defaultDirective || "";
    $("peSystem").value = p.systemPrompt || "";
    state.peDirty = false;
    $("promptEditModal").classList.add("show");
  }

  async function closePromptEditor(force = false) {
    if (!force && state.peDirty) {
      const ans = await confirmModal({
        title: "Mẫu Prompt chưa lưu",
        message: "Bạn đã sửa mẫu Prompt nhưng chưa lưu. Bạn muốn làm gì?",
        buttons: [
          { label: "Ở lại sửa tiếp", value: "stay" },
          { label: "Bỏ thay đổi", cls: "btn-danger", value: "discard" },
          { label: "💾 Lưu & đóng", cls: "btn-primary", value: "save" }
        ]
      });
      if (ans === "stay" || ans === undefined) return;
      if (ans === "save") return savePromptEditor();
    }
    state.peDirty = false;
    $("promptEditModal").classList.remove("show");
  }

  async function savePromptEditor() {
    const p = currentPrompt();
    if (!p) return;
    const updated = {
      ...p,
      title: $("peTitle").value.trim() || p.title,
      docType: $("peDocType").value.trim() || p.docType,
      codeSuffix: $("peCodeSuffix").value.trim(),
      defaultDirective: $("peDirective").value.trim(),
      systemPrompt: $("peSystem").value.trim() || p.systemPrompt
    };
    state.prompts = state.prompts.map((x) => (x.id === p.id ? updated : x));
    const res = await engine().savePromptTemplates(state.prompts);
    state.peDirty = false;
    $("promptEditModal").classList.remove("show");
    renderPromptSelect(p.id);
    applyPromptSelection(p.id, false);
    setStage(res.savedToDisk ? "✅ Đã lưu mẫu Prompt vào config/mau-prompt.json (dùng chung toàn đơn vị)." : "✅ Đã lưu mẫu Prompt trên máy này (chưa ghi được ra đĩa).");
  }

  // =========================================================================
  // TÀI LIỆU ĐÍNH KÈM: TRÍCH XUẤT CỤC BỘ, XEM TRANG PDF, OCR
  // =========================================================================
  function fileToBase64(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => {
        const s = String(r.result || "");
        resolve(s.slice(s.indexOf(",") + 1));
      };
      r.onerror = () => reject(new Error("Không đọc được tệp " + file.name));
      r.readAsDataURL(file);
    });
  }

  function formatSize(n) {
    if (n >= 1024 * 1024) return (n / 1024 / 1024).toFixed(1) + " MB";
    return Math.max(1, Math.round(n / 1024)) + " KB";
  }

  async function postExtract(filesPayload) {
    const isLocal = window.PCDT && typeof window.PCDT.isLocalOfflineServer === "function"
      ? window.PCDT.isLocalOfflineServer()
      : ["localhost", "127.0.0.1", "[::1]"].includes((window.location.hostname || "").toLowerCase());

    if (isLocal) {
      const resp = await fetch("/api/docs/extract", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ files: filesPayload })
      });
      if (resp.status !== 404 && resp.status !== 405) {
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok || !data.ok) {
          throw new Error(data.error || `Máy chủ trích xuất trả lỗi HTTP ${resp.status}. Hãy kiểm tra offline-server đang chạy (bản mới nhất).`);
        }
        return data.files || [];
      }
    }

    if (window.PCDT && typeof window.PCDT.extractDocClientSide === "function") {
      const results = [];
      for (const item of filesPayload || []) {
        results.push(await window.PCDT.extractDocClientSide(item));
      }
      return results;
    }
    throw new Error("Không hỗ trợ trích xuất tệp trên máy chủ tĩnh khi thiếu offline-server.");
  }

  function isVisualExt(name) {
    return /\.(pdf|png|jpe?g|webp|bmp|tiff?)$/i.test(name);
  }

  async function addFiles(fileList) {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;
    for (const f of files) {
      if (f.size > MAX_FILE_BYTES) {
        setStage(`Tệp "${f.name}" vượt quá 40 MB — bỏ qua.`, true);
        continue;
      }
      const att = {
        id: "att_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6),
        name: f.name,
        size: f.size,
        status: "loading",
        base64: "",
        result: null,
        error: ""
      };
      state.attachments.push(att);
      renderAttachments();
      try {
        att.base64 = await fileToBase64(f);
        const [res] = await postExtract([{ name: f.name, base64: att.base64 }]);
        att.result = res || { text: "" };
        att.status = "ok";
      } catch (err) {
        att.status = "error";
        att.error = err.message;
      }
      renderAttachments();
      rebuildSourceText(att);
    }
    markDirty();
    setStage(`Đã trích xuất ${state.attachments.filter((a) => a.status === "ok").length}/${state.attachments.length} tệp đính kèm (cục bộ).`);
  }

  function renderAttachments() {
    const list = $("attachList");
    list.innerHTML = "";
    if (state.attachments.length === 0) {
      list.innerHTML = '<span class="acc-hint" style="white-space:nowrap;">Kéo-thả hoặc bấm + Tệp (PDF, Word, Excel, Ảnh)</span>';
    }
    state.attachments.forEach((a) => {
      const row = document.createElement("div");
      row.className = "attach-item";
      let meta = formatSize(a.size);
      let extra = "";
      if (a.status === "loading") extra = `<span class="spinner"></span>đang trích xuất...`;
      else if (a.status === "error") extra = `<span class="warn">⚠ ${esc(a.error)}</span>`;
      else if (a.result) {
        const chars = String(a.result.text || "").length;
        meta += ` · ${chars.toLocaleString("vi-VN")} ký tự`;
        if (a.result.pageCount) meta += ` · ${a.result.pageCount} trang`;
        if (a.result.ocrUsed) {
          meta += a.result.ocrEngine === "tesseract-vie" ? " · OCR vi" : a.result.ocrEngine === "winrt-vi" ? " · WinRT vi" : " · OCR";
        }
        if (a.result.needsOcr && chars < 80) extra = `<span class="warn">Bản scan — cần OCR</span>`;
        if (a.result.warning) extra += ` <span class="warn" title="${esc(a.result.warning)}">⚠</span>`;
      }
      row.innerHTML = `<span>${isVisualExt(a.name) ? "🖼️" : "📄"}</span><span class="nm" title="${esc(a.name)}">${esc(a.name)}</span><span class="meta">${meta}</span>${extra ? `<span class="meta">${extra}</span>` : ""}`;
      const del = document.createElement("button");
      del.type = "button";
      del.className = "icon-btn";
      del.title = "Gỡ tệp đính kèm";
      del.textContent = "✕";
      del.onclick = async () => {
        if (!(await askConfirmDelete(`tệp đính kèm "${a.name}" khỏi phiên soạn thảo`))) return;
        state.attachments = state.attachments.filter((x) => x.id !== a.id);
        renderAttachments();
        rebuildSourceText(null, true);
        markDirty();
      };
      row.appendChild(del);
      list.appendChild(row);
    });
    $("attachCount").textContent = state.attachments.length ? `${state.attachments.length} tệp` : "";
    updateOcrBanner();
    if ($("pdfPagesView").style.display === "block") renderPdfPages();
  }

  function attachmentBlock(a) {
    const txt = String((a.result && a.result.text) || "").trim();
    if (!txt) return "";
    return `===== TỆP: ${a.name} =====\n${txt}`;
  }

  function rebuildSourceText(newAtt = null, forceFull = false) {
    const area = $("srcTextArea");
    if (state.srcEdited && newAtt && !forceFull) {
      const blk = attachmentBlock(newAtt);
      if (blk) area.value = (area.value.trim() ? area.value.trim() + "\n\n" : "") + blk;
      return;
    }
    area.value = state.attachments.map(attachmentBlock).filter(Boolean).join("\n\n");
    state.srcEdited = false;
  }

  function updateOcrBanner() {
    const visionBtn = $("btnVisionOcr");
    if (!visionBtn) return;
    const defaultTip = "Nhận diện chữ từ PDF / ảnh bằng AI Vision (ưu tiên Ollama Vision nội bộ).";
    const visuals = state.attachments.filter((a) => a.status === "ok" && isVisualExt(a.name) && a.result);
    const scans = visuals.filter((a) => a.result.needsOcr);
    if (scans.length === 0) {
      const localOcrFiles = visuals.filter((a) => a.result.ocrUsed && a.result.ocrEngine === "tesseract-vie");
      visionBtn.style.borderColor = "";
      visionBtn.style.background = "";
      if (localOcrFiles.length > 0) {
        visionBtn.title = `Đã tự động nhận diện tiếng Việt ngoại tuyến (Tesseract vi) cho ${localOcrFiles.length} tệp. Nếu bảng biểu phức tạp/mờ, bấm để dùng thêm AI Vision.`;
        return;
      }
      visionBtn.title = defaultTip;
      return;
    }
    const noLocal = scans.some((a) => !a.result.hasLocalViOcr && !a.result.hasViWinRtOcr);
    visionBtn.style.borderColor = "#f59e0b";
    visionBtn.style.background = "#fffbeb";
    visionBtn.title =
      `${scans.length} tệp là bản scan / ảnh chụp (${scans.map((a) => a.name).join(", ")}) cần tăng cường nhận diện chữ.` +
      (noLocal
        ? " Chưa có bộ OCR tiếng Việt: bấm để dùng AI Vision (ưu tiên Ollama Vision nội bộ), hoặc cài gói OCR tiếng Việt Windows rồi bấm Ép OCR."
        : "");
  }

  async function forceOcrAll() {
    const targets = state.attachments.filter((a) => a.base64 && isVisualExt(a.name));
    if (targets.length === 0) return setStage("Không có tệp PDF / ảnh nào để ép OCR.", true);
    setStage(`Đang kết xuất trang & OCR lại ${targets.length} tệp (Windows PDF Renderer)...`);
    for (const a of targets) {
      a.status = "loading";
      renderAttachments();
      try {
        const [res] = await postExtract([{ name: a.name, base64: a.base64, forceOcr: true, includePageImages: true, maxOcrPages: 35 }]);
        a.result = res;
        a.status = "ok";
      } catch (err) {
        a.status = "error";
        a.error = err.message;
      }
    }
    renderAttachments();
    rebuildSourceText(null, true);
    setStage("✅ Đã ép OCR xong. Kiểm tra lại nội dung ở tab Văn bản trích xuất.");
  }

  async function ensureRenderedPages(a) {
    if (a.result && Array.isArray(a.result.renderedPages) && a.result.renderedPages.length > 0) return;
    if (!a.base64) return;
    if (/\.pdf$/i.test(a.name)) {
      const resp = await fetch("/api/docs/render-pdf-pages", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ base64: a.base64, startPage: 1, maxPages: 8, renderWidth: 1300 })
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || !data.ok) throw new Error(data.error || `HTTP ${resp.status}`);
      a.result = a.result || {};
      a.result.renderedPages = (data.pages || []).map((p) => ({ page: p.page, pngBase64: p.pngBase64 }));
      if (!a.result.pageCount && data.totalPages) a.result.pageCount = data.totalPages;
    } else if (isVisualExt(a.name)) {
      a.result = a.result || {};
      const mime = /\.png$/i.test(a.name) ? "image/png" : "image/jpeg";
      a.result.renderedPages = [{ page: 1, pngBase64: a.base64, mimeType: mime }];
    }
  }

  async function renderPdfPages() {
    const view = $("pdfPagesView");
    const visuals = state.attachments.filter((a) => a.status === "ok" && isVisualExt(a.name));
    if (visuals.length === 0) {
      view.innerHTML = `<div class="hint">Chưa có tệp PDF / ảnh nào. Đính kèm tệp để xem trang.</div>`;
      return;
    }
    view.innerHTML = `<div class="hint"><span class="spinner"></span>Đang kết xuất trang...</div>`;
    let html = "";
    for (const a of visuals) {
      try {
        await ensureRenderedPages(a);
      } catch (err) {
        html += `<div class="hint" style="color:var(--danger)">${esc(a.name)}: ${esc(err.message)}</div>`;
        continue;
      }
      const pages = (a.result && a.result.renderedPages) || [];
      html += `<div class="hint" style="font-weight:700;margin:4px 0;">${esc(a.name)} (${pages.length} trang đã kết xuất)</div>`;
      pages.forEach((p) => {
        if (!p.pngBase64) return;
        html += `<img alt="Trang ${p.page}" style="width:${state.zoom}%" src="data:${p.mimeType || "image/png"};base64,${p.pngBase64}" />`;
      });
    }
    view.innerHTML = html || `<div class="hint">Không kết xuất được trang nào.</div>`;
  }

  function setSourceTab(which) {
    const isPdf = which === "pdf";
    $("srcTabText").classList.toggle("active", !isPdf);
    $("srcTabPdf").classList.toggle("active", isPdf);
    $("srcTextArea").style.display = isPdf ? "none" : "block";
    $("pdfPagesView").style.display = isPdf ? "block" : "none";
    if (isPdf) renderPdfPages();
  }

  async function runVisionOcr() {
    const scans = state.attachments.filter((a) => a.status === "ok" && isVisualExt(a.name));
    if (scans.length === 0) return setStage("Không có tệp PDF / ảnh nào để nhận diện AI Vision.", true);
    const doRun = async (allowCloud) => {
      startRunningUi("Đang chuẩn bị Vision OCR...");
      try {
        for (const a of scans) {
          await ensureRenderedPages(a);
          const pages = ((a.result && a.result.renderedPages) || []).map((p) => ({
            page: p.page,
            imageBase64: p.pngBase64,
            mimeType: p.mimeType || "image/png"
          }));
          const txt = await engine().runVisionOcrOnImages(pages, {
            allowCloudVisionOverride: allowCloud,
            signal: state.abortCtrl.signal,
            onStage: (s) => setStage(`${a.name}: ${s}`)
          });
          a.result.text = txt;
          a.result.needsOcr = false;
          a.result.ocrUsed = true;
        }
        renderAttachments();
        rebuildSourceText(null, true);
        setStage("✅ Đã nhận diện Vision OCR xong. Kiểm tra lại văn bản trích xuất trước khi soạn.");
      } finally {
        stopRunningUi();
      }
    };
    try {
      await doRun(false);
    } catch (err) {
      if (/Lớp 7/i.test(err.message)) {
        const ok = await confirmModal({
          title: "🛡️ Lớp 7 đang chặn gửi ảnh lên Cloud",
          message:
            "Ảnh / PDF scan sẽ được gửi NGUYÊN BẢN lên dịch vụ AI Cloud (không thể mã hóa nội dung trong ảnh).\n\nChỉ tiếp tục nếu đây là tài liệu CÔNG KHAI, không chứa thông tin mật / nhạy cảm.",
          buttons: [
            { label: "Hủy", value: false },
            { label: "Tôi xác nhận — gửi 1 lần", cls: "btn-danger", value: true }
          ]
        });
        if (ok) {
          try {
            await doRun(true);
          } catch (err2) {
            setStage("Lỗi Vision OCR: " + err2.message, true);
          }
        } else {
          setStage("Đã hủy Vision OCR.");
        }
      } else if (err.name === "AbortError") {
        setStage("Đã dừng Vision OCR.");
      } else {
        setStage("Lỗi Vision OCR: " + err.message, true);
      }
    }
  }

  async function pickStyleFile(file) {
    if (!file) return;
    setStage(`Đang đọc văn bản mẫu "${file.name}"...`);
    try {
      let text = "";
      if (/\.(txt|md)$/i.test(file.name)) {
        text = await file.text();
      } else {
        const b64 = await fileToBase64(file);
        const [res] = await postExtract([{ name: file.name, base64: b64 }]);
        text = (res && res.text) || "";
      }
      state.styleSample = { name: file.name, text: String(text || "").trim() };
      $("styleFileName").value = `${file.name} (${state.styleSample.text.length.toLocaleString("vi-VN")} ký tự)`;
      setStage("✅ Đã nạp văn bản mẫu văn phong.");
    } catch (err) {
      setStage("Không đọc được văn bản mẫu: " + err.message, true);
    }
  }

  // =========================================================================
  // NGỮ CẢNH WORD (VÙNG CHỌN / BẢNG)
  // =========================================================================
  function applyWordContext(ctx) {
    state.wordCtx = ctx && typeof ctx === "object" ? ctx : null;
    const box = $("wordCtxBox");
    const title = $("wordCtxTitle");
    const pre = $("wordCtxPreview");
    const c = state.wordCtx;
    if (!c || (!c.selectedText && !c.hasTable)) {
      box.classList.add("empty");
      title.textContent = "Chưa có vùng chọn / bảng từ Word";
      pre.textContent = "Bôi đen đoạn văn hoặc đặt con trỏ trong bảng ở Word, rồi bấm \"Đọc lại từ Word\".";
      return;
    }
    box.classList.remove("empty");
    const parts = [];
    if (c.selectedText) parts.push(`Vùng chọn: ${c.selectedText.length.toLocaleString("vi-VN")} ký tự`);
    if (c.hasTable) parts.push(`Bảng: ${c.tableRowCount} dòng × ${c.tableColCount} cột`);
    title.textContent = "✅ Đã nhận từ Word — " + parts.join(" · ");
    let preview = c.selectedText ? c.selectedText.slice(0, 600) : "";
    if (c.hasTable) {
      const head = (c.tableMatrix || []).slice(0, 4).map((r) => "| " + r.join(" | ") + " |").join("\n");
      preview += (preview ? "\n\n" : "") + head + (c.tableRowCount > 4 ? "\n..." : "");
    }
    pre.textContent = preview;
  }

  function reloadWordContextFromStorage() {
    applyWordContext(engine().getSavedWordContextForComposer());
  }

  function requestWordContextRefresh() {
    if (!sendToParent({ type: "CAPTURE_WORD_SELECTION" })) {
      reloadWordContextFromStorage();
      setStage("Chỉ đọc được vùng chọn khi mở Trợ lý từ trong Word.", true);
      return;
    }
    setStage("Đang đọc vùng chọn / bảng từ Word...");
    setTimeout(() => {
      reloadWordContextFromStorage();
      setStage("Đã cập nhật ngữ cảnh từ Word.");
    }, 1200);
  }

  // =========================================================================
  // BẢO MẬT 7 LỚP & NHÀ CUNG CẤP AI
  // =========================================================================
  function currentAiCfg() {
    return PCDT.getAiSettings ? PCDT.getAiSettings() : { provider: "gemini" };
  }

  function refreshProviderAndShieldBadges() {
    const ep = engine().resolveRuntimeAiEndpoint();
    const label = ep.provider === "gemini" ? "Gemini" : ep.provider === "ollama" ? "Ollama LAN" : "API tương thích OpenAI";
    $("providerBadge").textContent = `${label} · ${ep.model}`;
    const cfgShield = shield() ? shield().getShieldSettings() : { enabled: false };
    const active = shield() ? shield().isShieldActiveForAiConfig(currentAiCfg()) : false;
    const btn = $("shieldToggleBtn");
    btn.classList.remove("shield-on", "shield-off", "shield-na");
    if (!cfgShield.enabled) {
      btn.classList.add("shield-off");
      btn.textContent = "🛡️ Bảo mật 7 lớp: TẮT";
    } else if (active) {
      btn.classList.add("shield-on");
      btn.textContent = "🛡️ Bảo mật 7 lớp: BẬT";
    } else {
      btn.classList.add("shield-na");
      btn.textContent = "🛡️ Bảo mật: tự bỏ qua (AI nội bộ)";
    }
  }

  async function toggleShield() {
    if (!shield()) return;
    const cfg = shield().getShieldSettings();
    if (cfg.enabled) {
      const ok = await confirmModal({
        title: "Tắt Bảo mật ẩn danh 7 lớp?",
        message: "Khi TẮT, họ tên, số điện thoại, CCCD, tên nhà thầu, địa chỉ... sẽ được gửi NGUYÊN VĂN lên dịch vụ AI Cloud.\nChỉ tắt khi tài liệu hoàn toàn công khai.",
        buttons: [
          { label: "Giữ BẬT", cls: "btn-primary", value: false },
          { label: "Tắt bảo mật", cls: "btn-danger", value: true }
        ]
      });
      if (!ok) return;
    }
    shield().saveShieldSettings({ enabled: !cfg.enabled });
    refreshProviderAndShieldBadges();
    setStage(`Bảo mật ẩn danh 7 lớp đã ${cfg.enabled ? "TẮT" : "BẬT"}.`);
  }

  function populateMaskCategories() {
    const cats = shield() ? shield().MASK_CATEGORIES : [];
    $("maskCatSel").innerHTML = cats.map((c) => `<option value="${esc(c.id)}">${esc(c.label)}</option>`).join("");
  }

  function addMaskRuleFromSelection() {
    const el = state.lastFocusedInput || $("directiveInput");
    const phrase = String(el.value || "").slice(el.selectionStart || 0, el.selectionEnd || 0).trim();
    if (phrase.length < 2) {
      return setStage("Hãy bôi đen 1 cụm từ (≥ 2 ký tự) trong ô Yêu cầu hoặc Văn bản trích xuất trước khi bấm Đánh dấu mã hóa.", true);
    }
    const cfg = shield().getShieldSettings();
    const category = $("maskCatSel").value || "DU_LIEU_MAT";
    const rules = (cfg.customRules || []).filter((r) => normText(r.phrase) !== normText(phrase));
    rules.push({ phrase, category });
    shield().saveShieldSettings({ customRules: rules });
    setStage(`🛡️ Đã thêm quy tắc: "${phrase}" luôn được mã hóa thành [${category}_xx] trước khi gửi AI.`);
  }

  function renderMaskedTokens() {
    const view = $("maskedTokensView");
    const s = state.shieldSession;
    if (!s || !Array.isArray(s.entries) || s.entries.length === 0) {
      const active = shield() && shield().isShieldActiveForAiConfig(currentAiCfg());
      view.innerHTML = `<div class="hint">${active ? "Chưa có thông tin nào được mã hóa trong phiên này." : "Bảo mật đang tắt hoặc tự bỏ qua (AI nội bộ) — dữ liệu không được mã hóa."}</div>`;
      return;
    }
    view.innerHTML =
      `<div class="hint">${s.entries.length} giá trị nhạy cảm đã được thay bằng thẻ trước khi gửi AI và tự giải mã khi nhận kết quả.</div>` +
      `<table class="token-tbl"><thead><tr><th>Thẻ gửi AI</th><th>Giá trị gốc (chỉ trên máy này)</th><th>Loại</th></tr></thead><tbody>` +
      s.entries.map((e) => `<tr><td><code>${esc(e.token)}</code></td><td>${esc(e.original)}</td><td>${esc(e.category)}</td></tr>`).join("") +
      `</tbody></table>`;
  }

  // =========================================================================
  // XEM ĐẸP: MARKDOWN -> TRANG GIẤY NĐ 30 / QĐ 739
  // =========================================================================
  function inlineMd(s) {
    return esc(s)
      .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
      .replace(/\*([^*]+)\*/g, "<em>$1</em>");
  }

  function stripMd(s) {
    return String(s || "")
      .replace(/^\s*#{1,4}\s*/, "")
      .replace(/\*\*([^*]+)\*\*/g, "$1")
      .replace(/\*([^*]+)\*/g, "$1")
      .trim();
  }

  function mdToPaperHtml(md, docType, standardMode) {
    const lines = String(md || "").split(/\r?\n/);
    let html = "";
    let i = 0;
    let seenTitle = !standardMode;
    let justTitle = false;
    const isCV = docType === "Công văn";
    while (i < lines.length) {
      const t = lines[i].trim();
      if (!t || /^---+$/.test(t)) {
        i++;
        continue;
      }
      if (t.startsWith("|")) {
        const rows = [];
        while (i < lines.length && lines[i].trim().startsWith("|")) {
          const cells = lines[i].trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map((c) => c.trim());
          if (!cells.every((c) => /^:?-{2,}:?$/.test(c) || c === "")) rows.push(cells);
          i++;
        }
        if (rows.length) {
          html += `<table class="pp-tbl">` +
            rows.map((r, ri) => `<tr>${r.map((c) => (ri === 0 ? `<th>${inlineMd(c)}</th>` : `<td>${inlineMd(c)}</td>`)).join("")}</tr>`).join("") +
            `</table>`;
        }
        justTitle = false;
        continue;
      }
      const plain = stripMd(t);
      if (standardMode && isCV && !seenTitle && /^V\/v\b/i.test(plain)) {
        seenTitle = true;
        i++;
        continue;
      }
      if (!seenTitle && (/^#\s+/.test(t) || /^(KẾ HOẠCH|BÁO CÁO|TỜ TRÌNH|QUYẾT ĐỊNH|THÔNG BÁO|NGHỊ QUYẾT|CHƯƠNG TRÌNH|HƯỚNG DẪN)\b/i.test(plain))) {
        html += `<div class="pp-title">${esc(plain)}</div>`;
        seenTitle = true;
        justTitle = true;
        i++;
        continue;
      }
      if (justTitle && !/^(Kính gửi|Căn cứ|I\.|1\.|Điều\s+1)/i.test(plain)) {
        html += `<div class="pp-sub">${esc(plain)}</div>${docType !== "Quyết định" ? '<div class="pp-rule"></div>' : ""}`;
        justTitle = false;
        i++;
        continue;
      }
      justTitle = false;
      if (/^Kính\s+gửi\s*:/i.test(plain)) html += `<div class="pp-kg">${esc(plain)}</div>`;
      else if (/^(Căn\s+cứ|Xét\s+|Theo\s+đề\s+nghị)\b/i.test(plain)) html += `<p class="pp-cc">${inlineMd(t.replace(/^\s*#{1,4}\s*/, ""))}</p>`;
      else if (/^([IVX]+\.\s+|PHẦN\s+THỨ\s+)/i.test(plain) || /^\*\*[^*]+\*\*$/.test(t) || /^#{1,4}\s+/.test(t) || /^Điều\s+\d+[.:]/i.test(plain))
        html += `<p class="pp-h">${esc(plain)}</p>`;
      else html += `<p class="pp-p">${inlineMd(t.replace(/^[-•]\s+/, "- "))}</p>`;
      i++;
    }
    return html;
  }

  function buildPaperHeaderHtml(info, docType) {
    const year = new Date().getFullYear();
    const parent = String(info.parentAgency || "").trim();
    const agency = String(info.agencyName || "").trim();
    const isDang = profileIdForBloc() === "dang";
    const motto = isDang
      ? `<div class="motto1" style="text-decoration:underline;">ĐẢNG CỘNG SẢN VIỆT NAM</div>`
      : `<div class="motto1">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</div><div class="motto2">Độc lập - Tự do - Hạnh phúc</div>`;
    let vv = "";
    if (docType === "Công văn") {
      const m = String(state.draft || "").match(/^\s*(?:#\s*)?(V\/v\s+[^\r\n]+)/im);
      vv = `<div style="font-size:12px;margin-top:3px;">${esc(m ? stripMd(m[1]) : "V/v [Trích yếu]")}</div>`;
    }
    const soLine = PCDT.getDocCodeByType
      ? PCDT.getDocCodeByType(profileIdForBloc(), { ...info, scope: state.scope, issueLevel: state.level }, docType)
      : `Số: .../${info.codeSuffix || ""}`;
    const soDisplay = esc(soLine).replace(/\.\.\./g, "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;");
    return (
      `<div class="pp-hdr">` +
      `<div>${parent ? `<div class="parent" style="white-space:pre-line;">${esc(parent)}</div>` : ""}<div class="agency" style="white-space:pre-line;">${esc(agency || "TÊN CƠ QUAN BAN HÀNH")}</div><div class="rule"></div>` +
      `<div class="code">${soDisplay}</div>${vv}</div>` +
      `<div>${motto}<div class="date">${esc(info.location || "Địa danh")}, ngày &nbsp;&nbsp; tháng &nbsp;&nbsp; năm ${year}</div></div>` +
      `</div>`
    );
  }

  function buildPaperSignatureHtml() {
    const recTxt = $("fmtRecipients").value.trim();
    const recHtml = recTxt
      ? `<div class="pp-rec"><div class="t">Nơi nhận:</div>${recTxt.split(/\r?\n/).map((l) => `<div>${esc(l)}</div>`).join("")}</div>`
      : "<div></div>";
    const sp = getSignerPayload();
    if (sp.teamSigners) {
      const ts = sp.teamSigners;
      const heading = ts.showHeading && ts.headingText ? `<div style="text-align:center;font-weight:700;margin-top:14px;">${esc(String(ts.headingText).toUpperCase())}</div>` : "";
      const cols = Math.min(4, Math.max(1, Number(ts.colsPerRow) || 2));
      const leadIdx = ts.leaderAtBottom && ts.members.length >= 2
        ? ts.members.findIndex((m) => /tổ\s*trưởng|chủ\s*tịch/i.test(String(m.teamRole || m.title || "")))
        : -1;
      const leadMem = leadIdx >= 0 ? ts.members[leadIdx] : null;
      const gridMems = leadMem ? ts.members.filter((_, idx) => idx !== leadIdx) : ts.members;
      const cells = gridMems
        .map((m) => `<div>${esc(m.title).replace(/\n/g, "<br/>")}<div class="nm">${esc(m.name)}</div></div>`)
        .join("");
      const gridHtml = gridMems.length ? `<div class="pp-team" style="grid-template-columns:repeat(${cols},1fr);">${cells}</div>` : "";
      if (leadMem) {
        return `${heading}${gridHtml}<div class="pp-sig">${ts.includeRecipients ? recHtml : "<div></div>"}<div class="pp-signer">${esc(leadMem.title).replace(/\n/g, "<br/>")}<div class="nm">${esc(leadMem.name)}</div></div></div>`;
      }
      return `${heading}${gridHtml}${recTxt && ts.includeRecipients ? `<div style="margin-top:12px;">${recHtml}</div>` : ""}`;
    }
    const title = String(sp.signerOverride.title || "").split(/\r?\n/).map(esc).join("<br/>");
    let html = `<div class="pp-sig">${recHtml}<div class="pp-signer">${title}<div class="nm">${esc(sp.signerOverride.name || "")}</div></div></div>`;
    const approvers = getApproversPayload();
    if (approvers) {
      html += approvers
        .map((a) => `<div class="pp-approval"><strong>Ý KIẾN PHÊ DUYỆT CỦA ${esc(String(a.role).toUpperCase())}</strong><div style="height:60px;"></div><div style="text-align:right;font-weight:700;">${esc(a.name || "")}</div></div>`)
        .join("");
    }
    return html;
  }

  function renderPretty() {
    updateFmtSummaryLine();
    const paper = $("prettyPaper");
    if (!paper) return;
    const md = state.draft;
    if (!md.trim()) {
      const p = currentPrompt();
      paper.innerHTML = `<div class="empty-state"><div class="ico">📝</div><div style="font-weight:700;font-size:14px;color:#0f172a;">Sẵn sàng soạn thảo${p ? ` — ${esc(p.title)}` : ""}</div><div style="margin-top:6px;">Kết quả sẽ hiển thị trực tiếp tại đây theo thể thức NĐ 30/2020 &amp; QĐ 739/EVN (Quốc hiệu, tiêu đề, mục lớn, bảng biểu, Nơi nhận &amp; Chữ ký) và sẵn sàng chèn vào Word.</div></div>`;
      return;
    }
    const docType = $("fmtDocTypeSel").value;
    const standard = state.mode === "standard";
    const body = mdToPaperHtml(md, docType, standard);
    paper.innerHTML = standard
      ? buildPaperHeaderHtml(getIssuingInfo(), docType) + body + buildPaperSignatureHtml()
      : body;
    if (state.streaming) {
      const last = paper.querySelector("p:last-of-type, td:last-of-type");
      if (last) last.classList.add("stream-caret");
    }
  }

  function scheduleRender() {
    if (state.renderPending) return;
    state.renderPending = true;
    requestAnimationFrame(() => {
      state.renderPending = false;
      renderPretty();
    });
  }

  function setDraft(md, { fromEditor = false } = {}) {
    state.draft = String(md || "");
    if (!fromEditor) $("draftEditor").value = state.draft;
    scheduleRender();
  }

  function renderAnalysis() {
    $("analysisView").textContent = state.analysis.trim() || "Chưa có phân tích. Chọn mức \"Suy nghĩ kỹ\" hoặc \"Cực sâu\" để AI lập phân tích 5 bước trước khi soạn.";
    renderMaskedTokens();
  }

  function setView(view) {
    document.querySelectorAll("#viewTabs .seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.view === view));
    ["pretty", "edit", "form", "analysis"].forEach((v) => {
      $("view" + v.charAt(0).toUpperCase() + v.slice(1)).classList.toggle("active", v === view);
    });
    if (view === "analysis") renderAnalysis();
  }

  // =========================================================================
  // CHẠY AI: SOẠN / TINH CHỈNH / TỐI ƯU PROMPT / ĐIỀN BẢNG
  // =========================================================================
  function startRunningUi(stageText) {
    state.running = true;
    state.abortCtrl = new AbortController();
    state.startedAt = Date.now();
    $("btnRun").disabled = true;
    $("btnRefine").disabled = true;
    $("btnGenTablePlan").disabled = true;
    $("btnOptimizePrompt").disabled = true;
    $("btnStop").style.display = "inline-flex";
    clearInterval(state.timerHandle);
    state.timerHandle = setInterval(() => {
      const s = Math.floor((Date.now() - state.startedAt) / 1000);
      $("elapsedText").textContent = `⏱ ${Math.floor(s / 60)}:${String(s % 60).padStart(2, "0")}`;
    }, 500);
    setStage(stageText);
  }

  function stopRunningUi() {
    state.running = false;
    state.streaming = false;
    clearInterval(state.timerHandle);
    $("btnRun").disabled = false;
    $("btnRefine").disabled = false;
    $("btnGenTablePlan").disabled = false;
    $("btnOptimizePrompt").disabled = false;
    $("btnStop").style.display = "none";
    scheduleRender();
  }

  function deriveSubject(md) {
    const lines = String(md || "").split(/\r?\n/).map((l) => stripMd(l)).filter(Boolean);
    if (lines.length === 0) return "";
    const v = lines.find((l) => /^V\/v\b/i.test(l));
    if (v) return v;
    if (lines.length > 1 && /^(KẾ HOẠCH|BÁO CÁO|TỜ TRÌNH|QUYẾT ĐỊNH|THÔNG BÁO|NGHỊ QUYẾT)/i.test(lines[0])) {
      return `${lines[0]} ${lines[1]}`.slice(0, 160);
    }
    return lines[0].slice(0, 160);
  }

  async function saveCurrentToHistory() {
    if (!state.draft.trim()) return;
    try {
      const rec = await engine().saveHistoryEntry({
        id: state.historyId || undefined,
        mode: state.mode,
        bloc: state.bloc,
        promptId: state.currentPromptId,
        docType: $("fmtDocTypeSel").value,
        subject: deriveSubject(state.draft),
        directive: $("directiveInput").value,
        attachmentNames: state.attachments.map((a) => a.name),
        draftMarkdown: state.draft,
        analysisMarkdown: state.analysis
      });
      state.historyId = rec.id;
    } catch (_e) {}
  }

  function getUnitInfoForAi() {
    const info = getIssuingInfo();
    return {
      parentAgency: info.parentAgency || "",
      agencyName: info.agencyName || "",
      location: info.location || "Địa danh",
      codeSuffix: info.codeSuffix || ""
    };
  }

  function buildSourceTextForAi() {
    return $("srcTextArea").value.trim();
  }

  async function runCompose({ refine = "" } = {}) {
    if (state.running) return;
    const directive = $("directiveInput").value.trim();
    const src = buildSourceTextForAi();
    const sel = state.wordCtx && state.wordCtx.selectedText ? state.wordCtx.selectedText : "";

    if (refine && !state.draft.trim()) return setStage("Chưa có dự thảo để tinh chỉnh — hãy bấm Thực hiện AI trước.", true);
    if (!refine && state.mode === "selection" && !sel) {
      return setStage("Chế độ Sửa vùng chọn: hãy bôi đen đoạn văn trong Word rồi bấm \"Đọc lại từ Word\".", true);
    }
    if (!refine && state.mode === "freeform" && !directive && !src) {
      return setStage("Hãy nhập câu hỏi / yêu cầu hoặc đính kèm tài liệu cần phân tích.", true);
    }

    const ep = engine().resolveRuntimeAiEndpoint();
    if (ep.provider === "gemini" && !ep.apiKey) {
      return setStage("Chưa cấu hình Google Gemini API Key — bấm \"Cài đặt AI\" để nhập.", true);
    }

    startRunningUi(refine ? "Đang tinh chỉnh dự thảo cùng AI..." : "Đang chuẩn bị ngữ cảnh & mã hóa bảo mật...");
    state.streaming = true;
    state.tablePlan = state.mode === "selection" ? state.tablePlan : null;
    if (!refine) {
      state.analysis = "";
      setView("pretty");
    }
    const p = currentPrompt();
    let promptTemplate = p;
    if (state.mode === "freeform") {
      promptTemplate = {
        systemPrompt:
          "Bạn là chuyên gia tham mưu tổng hợp của Đơn vị. Trả lời câu hỏi / phân tích tài liệu chính xác, súc tích, có dẫn chứng từ tài liệu nguồn; trình bày Markdown rõ ràng (đề mục, gạch đầu dòng, bảng khi cần). Không bịa số liệu."
      };
    }

    try {
      const res = await engine().runComposerWorkflow({
        mode: state.mode,
        thinkingTier: $("thinkTierSel").value,
        promptTemplate,
        unitInfo: getUnitInfoForAi(),
        attachmentsText: src,
        styleSampleText: state.styleSample ? state.styleSample.text : "",
        selectedWordText: sel,
        directive,
        previousDraft: refine ? state.draft : "",
        refineInstruction: refine,
        shieldEnabled: true,
        existingShieldSession: state.shieldSession,
        signal: state.abortCtrl.signal,
        onStage: (s) => setStage(s),
        onStreamDraft: (txt) => setDraft(txt),
        onStreamAnalysis: (txt) => {
          state.analysis = txt;
          if ($("viewAnalysis").classList.contains("active")) $("analysisView").textContent = txt;
        }
      });
      state.streaming = false;
      setDraft(res.draftMarkdown);
      if (res.analysisMarkdown) state.analysis = res.analysisMarkdown;
      if (res.shieldSession) state.shieldSession = res.shieldSession;
      state.dirty = true;
      renderAnalysis();
      await saveCurrentToHistory();
      scheduleAutosave();
      const secs = Math.round((Date.now() - state.startedAt) / 1000);
      setStage(
        `✅ Hoàn tất sau ${secs}s` +
          (res.maskedCount ? ` · 🛡️ đã mã hóa ${res.maskedCount} thông tin nhạy cảm` : "") +
          ` · đã lưu vào Lịch sử. Kiểm tra rồi bấm "Chèn văn bản chuẩn vào Word".`
      );
      if (refine) $("refineInput").value = "";
    } catch (err) {
      state.streaming = false;
      if (err.name === "AbortError") setStage("⏹ Đã dừng. Phần dự thảo đã nhận được vẫn được giữ lại.");
      else setStage("Lỗi AI: " + err.message, true);
    } finally {
      stopRunningUi();
    }
  }

  async function optimizeDirective() {
    if (state.running) return;
    startRunningUi("Đang tối ưu yêu cầu chỉ đạo...");
    try {
      const active = shield() && shield().isShieldActiveForAiConfig(currentAiCfg());
      const session = active ? shield().createSession(state.shieldSession) : null;
      const mask = (t) => (active ? shield().maskText(t, session).maskedText : t);
      const raw = mask($("directiveInput").value.trim());
      const preview = mask(buildSourceTextForAi().slice(0, 2000));
      const out = await engine().optimizeDirectivePrompt(raw, $("fmtDocTypeSel").value, preview);
      const final = active ? shield().unmaskTextSmart(out, session) : out;
      if (session) state.shieldSession = session;
      if (final) $("directiveInput").value = final;
      setStage("✅ Đã tối ưu yêu cầu chỉ đạo. Có thể sửa thêm trước khi Thực hiện AI.");
    } catch (err) {
      setStage("Lỗi tối ưu Prompt: " + err.message, true);
    } finally {
      stopRunningUi();
    }
  }

  function renderTablePlan() {
    const view = $("tablePlanView");
    const plan = state.tablePlan;
    const ctx = state.wordCtx;
    if (!plan) {
      view.innerHTML = ctx && ctx.hasTable
        ? `<div class="hint">Bảng hiện tại: ${ctx.tableRowCount} dòng × ${ctx.tableColCount} cột. Bấm "Lập kế hoạch điền bảng".</div>`
        : `<div class="hint">Chưa nhận được bảng nào từ Word.</div>`;
      return;
    }
    const matrix = ((ctx && ctx.tableMatrix) || []).map((r) => r.slice());
    const patched = new Set();
    (plan.cellPatches || []).forEach((pt) => {
      const r = Number(pt.row);
      const c = Number(pt.col);
      if (matrix[r] && c >= 0) {
        while (matrix[r].length <= c) matrix[r].push("");
        matrix[r][c] = String(pt.value ?? "");
        patched.add(`${r}:${c}`);
      }
    });
    let html = `<div class="md-box" style="white-space:normal;"><strong>Tóm tắt:</strong> ${esc(plan.summary || "")}<br/>` +
      `<span class="hint">${(plan.cellPatches || []).length} ô được điền · ${(plan.appendRows || []).length} dòng nối thêm</span></div>`;
    html += `<table class="plan-tbl">`;
    matrix.forEach((r, ri) => {
      html += `<tr>${r.map((c, ci) => `<td class="${patched.has(`${ri}:${ci}`) ? "patched" : ""}">${esc(c)}</td>`).join("")}</tr>`;
    });
    (plan.appendRows || []).forEach((r) => {
      html += `<tr class="appended">${(Array.isArray(r) ? r : []).map((c) => `<td>${esc(c)}</td>`).join("")}</tr>`;
    });
    html += `</table>`;
    if (Array.isArray(plan.warnings) && plan.warnings.length) {
      html += `<div class="sec-title">⚠ Cảnh báo kiểm toán số liệu</div><ul class="warn-list">${plan.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>`;
    }
    html += `<div class="hint" style="margin-top:6px;">🟩 ô được điền · 🟦 dòng nối thêm. Bấm "📊 Điền vào bảng đang chọn" để ghi vào Word.</div>`;
    view.innerHTML = html;
  }

  async function generateTablePlan() {
    if (state.running) return;
    if (!state.wordCtx || !state.wordCtx.hasTable) {
      setView("form");
      renderTablePlan();
      return setStage("Hãy đặt con trỏ vào bảng trong Word rồi bấm \"Đọc lại từ Word\" trước.", true);
    }
    const src = buildSourceTextForAi();
    if (!src) return setStage("Hãy đính kèm tệp số liệu nguồn để AI điền bảng.", true);
    setView("form");
    startRunningUi("Đang đối chiếu số liệu & lập kế hoạch điền bảng...");
    try {
      state.tablePlan = await engine().generateTableFillPlan({
        tableMatrix: state.wordCtx.tableMatrix,
        attachmentsText: src,
        directive: $("directiveInput").value.trim()
      });
      renderTablePlan();
      setStage("✅ Đã lập kế hoạch điền bảng — kiểm tra ô tô xanh rồi bấm \"Điền vào bảng đang chọn\".");
    } catch (err) {
      setStage("Lỗi lập kế hoạch điền bảng: " + err.message, true);
    } finally {
      stopRunningUi();
    }
  }

  // =========================================================================
  // GỬI LỆNH VỀ WORD
  // =========================================================================
  async function copyDraft() {
    const txt = state.draft;
    if (!txt.trim()) return setStage("Chưa có nội dung để sao chép.", true);
    try {
      await navigator.clipboard.writeText(txt);
    } catch (_e) {
      const ta = document.createElement("textarea");
      ta.value = txt;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
    }
    setStage("📋 Đã sao chép bản dự thảo Markdown.");
  }

  async function insertDocToWord() {
    if (!state.draft.trim()) return setStage("Chưa có dự thảo để chèn.", true);
    const sp = getSignerPayload();
    if (sp.isManual && sp.signerOverride.name && sp.spec && PCDT.upsertSignerToDirectoryAndPersist) {
      try {
        await PCDT.upsertSignerToDirectoryAndPersist({
          group: sp.spec.group,
          khoi: sp.spec.khoi,
          deptCode: sp.spec.deptCode,
          title: sp.spec.issuingTitle,
          approvalTitle: sp.spec.approvalTitle,
          name: sp.signerOverride.name
        });
      } catch (_e) {}
    }
    const payload = {
      profileId: profileIdForBloc(),
      docType: $("fmtDocTypeSel").value,
      infoOverride: getIssuingInfo(),
      signerOverride: sp.signerOverride,
      recipientsOverride: $("fmtRecipients").value.trim(),
      teamSigners: sp.teamSigners,
      approvers: getApproversPayload(),
      approvalBlanks: 11,
      markdownBody: state.draft,
      bodyOnly: state.mode !== "standard"
    };
    if (!sendToParent({ type: "INSERT_COMPOSED_DOC", payload })) {
      await copyDraft();
      return setStage("Chưa kết nối Word (đang mở ngoài Word) — đã sao chép Markdown để dán thủ công.", true);
    }
    state.dirty = false;
    await saveCurrentToHistory();
    clearAutosave();
    setStage("📥 Đã gửi lệnh chèn văn bản chuẩn vào Word (1 lần Ctrl+Z để hoàn tác).");
  }

  function replaceSelectionInWord() {
    if (!state.draft.trim()) return setStage("Chưa có nội dung để thay thế.", true);
    const payload = { markdownBody: state.draft, profileId: profileIdForBloc(), docType: $("fmtDocTypeSel").value };
    if (!sendToParent({ type: "REPLACE_SELECTION_OOXML", payload })) {
      return setStage("Chỉ thay thế được vùng chọn khi mở Trợ lý từ trong Word.", true);
    }
    state.dirty = false;
    setStage("🔄 Đã gửi lệnh thay thế vùng đang chọn trong Word.");
  }

  async function applyTableToWord() {
    if (!state.tablePlan) {
      setView("form");
      return setStage("Chưa có kế hoạch điền bảng — bấm \"Lập kế hoạch điền bảng\" trước.", true);
    }
    const n = (state.tablePlan.cellPatches || []).length + (state.tablePlan.appendRows || []).length;
    if (n === 0) return setStage("Kế hoạch điền bảng rỗng — AI không tìm thấy dữ liệu phù hợp.", true);
    if (!sendToParent({ type: "APPLY_TABLE_FILL_PLAN", plan: state.tablePlan })) {
      return setStage("Chỉ điền được bảng khi mở Trợ lý từ trong Word.", true);
    }
    setStage(`📊 Đã gửi lệnh điền ${n} thay đổi vào bảng Word (giữ nguyên định dạng bảng).`);
  }

  // =========================================================================
  // LỊCH SỬ, PHIÊN MỚI, MẪU THỬ, TỰ LƯU & ĐÓNG AN TOÀN
  // =========================================================================
  async function renderHistoryList() {
    const list = await engine().loadComposerHistory();
    const q = normText($("historySearch").value);
    const items = list.filter((h) => !q || normText(`${h.subject} ${h.docType} ${h.directive} ${h.draftMarkdown}`).includes(q));
    const box = $("historyList");
    if (items.length === 0) {
      box.innerHTML = `<div class="hint">${list.length ? "Không có phiên nào khớp từ khóa." : "Chưa có phiên soạn thảo nào được lưu."}</div>`;
      return;
    }
    box.innerHTML = "";
    items.forEach((h) => {
      const row = document.createElement("div");
      row.className = "his-item";
      const d = new Date(h.createdAt);
      const when = isNaN(d) ? "" : d.toLocaleString("vi-VN");
      row.innerHTML =
        `<div class="info"><div class="t">${esc(h.subject || "(Chưa có trích yếu)")}</div>` +
        `<div class="m">${esc(h.docType || "")} · ${esc(when)} · ${esc((h.attachmentNames || []).length)} tệp nguồn</div>` +
        `<div class="p">${esc(String(h.draftMarkdown || "").slice(0, 220))}</div></div>`;
      row.querySelector(".info").onclick = () => restoreHistory(h);
      const del = document.createElement("button");
      del.type = "button";
      del.className = "icon-btn";
      del.title = "Xóa phiên này";
      del.textContent = "🗑️";
      del.onclick = async (e) => {
        e.stopPropagation();
        if (!(await askConfirmDelete(`phiên "${h.subject || h.docType}" khỏi Lịch sử`))) return;
        await engine().deleteHistoryEntry(h.id);
        if (state.historyId === h.id) state.historyId = "";
        renderHistoryList();
      };
      row.appendChild(del);
      box.appendChild(row);
    });
  }

  async function restoreHistory(h) {
    if (state.dirty && state.draft.trim()) {
      const ok = await confirmModal({
        title: "Khôi phục phiên cũ?",
        message: "Dự thảo hiện tại chưa được chèn vào Word. Dự thảo này đã tự lưu trong Lịch sử — bạn có muốn mở phiên đã chọn?",
        buttons: [
          { label: "Hủy", value: false },
          { label: "Mở phiên đã chọn", cls: "btn-primary", value: true }
        ]
      });
      if (!ok) return;
    }
    $("historyModal").classList.remove("show");
    setMode(h.mode || "standard");
    if (h.bloc && h.bloc !== state.bloc) {
      $("cmpBlocSel").value = h.bloc;
      onBlocChange();
    }
    if (h.promptId && state.prompts.some((p) => p.id === h.promptId)) {
      $("promptShowAll").checked = !state.prompts.filter(promptMatchesBloc).some((p) => p.id === h.promptId);
      renderPromptSelect(h.promptId);
    }
    if (h.docType) populateDocTypes(h.docType);
    $("directiveInput").value = h.directive || "";
    state.historyId = h.id;
    state.analysis = h.analysisMarkdown || "";
    state.shieldSession = null;
    setDraft(h.draftMarkdown || "");
    state.dirty = false;
    renderAnalysis();
    setStage(`🕘 Đã khôi phục phiên "${h.subject || h.docType}". (Tệp đính kèm gốc không được lưu — đính kèm lại nếu cần tinh chỉnh theo nguồn.)`);
  }

  async function newSession(skipConfirm = false) {
    if (!skipConfirm && (state.running || (state.dirty && state.draft.trim()))) {
      const ok = await confirmModal({
        title: "Bắt đầu phiên mới?",
        message: "Dự thảo hiện tại chưa chèn vào Word (đã tự lưu trong Lịch sử). Phiên mới sẽ xóa tệp đính kèm, yêu cầu và kết quả đang hiển thị.",
        buttons: [
          { label: "Hủy", value: false },
          { label: "＋ Phiên mới", cls: "btn-primary", value: true }
        ]
      });
      if (!ok) return;
    }
    if (state.running && state.abortCtrl) state.abortCtrl.abort();
    state.attachments = [];
    state.styleSample = null;
    state.srcEdited = false;
    state.analysis = "";
    state.shieldSession = null;
    state.tablePlan = null;
    state.historyId = "";
    state.dirty = false;
    $("styleFileName").value = "";
    $("srcTextArea").value = "";
    $("directiveInput").value = "";
    $("refineInput").value = "";
    renderAttachments();
    setDraft("");
    renderAnalysis();
    renderTablePlan();
    const p = currentPrompt();
    if (p && p.defaultDirective) $("directiveInput").value = p.defaultDirective;
    clearAutosave();
    setStage("Đã bắt đầu phiên soạn thảo mới.");
  }

  async function loadSample() {
    await newSession(false);
    if (state.dirty) return;
    $("cmpBlocSel").value = "pcdt";
    onBlocChange();
    setMode("standard");
    $("promptShowAll").checked = false;
    renderPromptSelect("pcdt_kehoach");
    $("srcTextArea").value =
      "===== TỆP: CV-mau-cap-tren.txt =====\n" +
      "CƠ QUAN CẤP TRÊN\nSố: 1234/CẤP TRÊN-KD\nV/v triển khai đợt cao điểm tiết kiệm điện năm 2026\n\n" +
      "Kính gửi: Các Công ty Điện lực trực thuộc.\n\n" +
      "1. Tổ chức tuyên truyền tiết kiệm điện đến 100% khách hàng sử dụng điện ngoài sinh hoạt trước ngày 30/6/2026.\n" +
      "2. Phấn đấu tiết kiệm tối thiểu 2,5% tổng điện thương phẩm so với cùng kỳ.\n" +
      "3. Kiểm tra, rà soát hệ thống chiếu sáng công cộng; báo cáo kết quả về Tổng công ty (Ban Kinh doanh) trước ngày 15 hằng tháng.\n" +
      "4. Đầu mối liên hệ: Ông Nguyễn Văn Nam, Phó Trưởng ban Kinh doanh, SĐT 0912345678.\n";
    state.srcEdited = true;
    $("directiveInput").value =
      "Xây dựng Kế hoạch triển khai của Công ty; giao Phòng Kinh doanh chủ trì, Văn phòng phối hợp tuyên truyền; các Điện lực trực thuộc báo cáo về Phòng Kinh doanh trước ngày 10 hằng tháng.";
    $("thinkTierSel").value = "fast";
    setStage("🧪 Đã nạp dữ liệu mẫu (có họ tên & SĐT để thử Bảo mật 7 lớp). Bấm \"Thực hiện AI\" để thử.");
  }

  let autosaveTimer = null;
  function scheduleAutosave() {
    clearTimeout(autosaveTimer);
    autosaveTimer = setTimeout(() => {
      try {
        if (!state.draft.trim()) return;
        localStorage.setItem(
          AUTOSAVE_KEY,
          JSON.stringify({
            ts: Date.now(),
            draft: state.draft,
            directive: $("directiveInput").value,
            promptId: state.currentPromptId,
            mode: state.mode,
            bloc: state.bloc,
            historyId: state.historyId
          })
        );
      } catch (_e) {}
    }, 800);
  }

  function clearAutosave() {
    clearTimeout(autosaveTimer);
    try {
      localStorage.removeItem(AUTOSAVE_KEY);
    } catch (_e) {}
  }

  const FS_SNAPSHOT_KEY = "pcdt_composer_fs_snapshot_v1";

  async function offerAutosaveRestore() {
    let fsSnap = null;
    try {
      fsSnap = JSON.parse(localStorage.getItem(FS_SNAPSHOT_KEY) || "null");
      localStorage.removeItem(FS_SNAPSHOT_KEY);
    } catch (_e) {}
    if (fsSnap && Date.now() - Number(fsSnap.ts || 0) < 30000) {
      if (fsSnap.bloc && fsSnap.bloc !== state.bloc) {
        $("cmpBlocSel").value = fsSnap.bloc;
        onBlocChange();
      }
      setMode(fsSnap.mode || "standard");
      if (fsSnap.promptId) renderPromptSelect(fsSnap.promptId);
      if (typeof fsSnap.srcText === "string") $("srcTextArea").value = fsSnap.srcText;
      $("directiveInput").value = fsSnap.directive || "";
      state.historyId = fsSnap.historyId || "";
      if (fsSnap.draft) {
        setDraft(fsSnap.draft);
        state.dirty = true;
      }
      return;
    }

    let saved = null;
    try {
      saved = JSON.parse(localStorage.getItem(AUTOSAVE_KEY) || "null");
    } catch (_e) {}
    if (!saved || !String(saved.draft || "").trim()) return;
    if (Date.now() - Number(saved.ts || 0) > 7 * 24 * 3600 * 1000) return clearAutosave();
    const ok = await confirmModal({
      title: "Khôi phục bản nháp chưa chèn?",
      message: `Phát hiện bản dự thảo chưa chèn vào Word từ ${new Date(saved.ts).toLocaleString("vi-VN")}.\nBạn có muốn mở lại để tiếp tục?`,
      buttons: [
        { label: "Bỏ qua", value: false },
        { label: "Khôi phục", cls: "btn-primary", value: true }
      ]
    });
    if (!ok) return clearAutosave();
    if (saved.bloc && saved.bloc !== state.bloc) {
      $("cmpBlocSel").value = saved.bloc;
      onBlocChange();
    }
    setMode(saved.mode || "standard");
    if (saved.promptId) renderPromptSelect(saved.promptId);
    $("directiveInput").value = saved.directive || "";
    state.historyId = saved.historyId || "";
    setDraft(saved.draft);
    state.dirty = true;
    setStage("Đã khôi phục bản nháp chưa chèn.");
  }

  function markDirty() {
    state.dirty = true;
    scheduleAutosave();
  }

  async function requestClose() {
    if (anyModalOpen()) return;
    const hasWork = state.running || (state.dirty && (state.draft.trim() || state.attachments.length));
    const ans = await confirmModal({
      title: hasWork ? "Đóng Trợ lý khi chưa chèn vào Word?" : "Đóng Trợ lý Soạn thảo AI?",
      message: state.running
        ? "AI đang xử lý. Đóng lúc này sẽ dừng tác vụ."
        : hasWork
          ? "Dự thảo / tài liệu đang làm chưa được chèn vào Word. Bạn muốn làm gì?"
          : "Bạn có chắc chắn muốn đóng cửa sổ Trợ lý Soạn thảo AI?",
      buttons: hasWork
        ? [
            { label: "Ở lại tiếp tục", value: "stay" },
            { label: "Đóng không lưu", cls: "btn-danger", value: "discard" },
            { label: "💾 Lưu vào Lịch sử & Đóng", cls: "btn-primary", value: "save" }
          ]
        : [
            { label: "Ở lại", value: "stay" },
            { label: "Đóng cửa sổ", cls: "btn-primary", value: "discard" }
          ]
    });
    if (ans === "stay" || ans === undefined) return;
    if (state.running && state.abortCtrl) state.abortCtrl.abort();
    if (ans === "save") {
      await saveCurrentToHistory();
      scheduleAutosave();
    } else if (hasWork) {
      clearAutosave();
    }
    if (!sendToParent({ type: "CLOSE_DIALOG" })) window.close();
  }

  function anyModalOpen() {
    return ["cmpModalBackdrop", "historyModal", "promptEditModal"].some((id) => $(id).classList.contains("show"));
  }

  // =========================================================================
  // CHẾ ĐỘ & KHỐI
  // =========================================================================
  function setMode(mode) {
    state.mode = mode;
    document.querySelectorAll("#modeTabs .seg-btn").forEach((b) => b.classList.toggle("active", b.dataset.mode === mode));
    $("promptRow").style.display = mode === "freeform" ? "none" : "flex";
    $("styleRow").style.display = mode === "standard" ? "flex" : "none";
    $("wordCtxBox").style.display = mode === "selection" ? "block" : "none";
    $("btnReplaceSel").style.display = mode === "standard" ? "none" : "inline-flex";
    $("btnApplyTable").style.display = mode === "selection" ? "inline-flex" : "none";
    $("btnInsertDoc").textContent = mode === "standard" ? "📥 Chèn văn bản chuẩn vào Word" : "📥 Chèn nội dung vào vị trí con trỏ";
    $("btnRun").textContent = mode === "freeform" ? "💬 Hỏi AI" : mode === "selection" ? "✨ Sửa bằng AI" : "🚀 Thực hiện AI";
    $("directiveInput").placeholder =
      mode === "freeform"
        ? "Nhập câu hỏi / yêu cầu phân tích tài liệu (VD: Tóm tắt các nhiệm vụ giao cho Công ty và thời hạn...)"
        : mode === "selection"
        ? "VD: Viết lại đoạn đã chọn chặt chẽ hơn, chuẩn văn phong hành chính; giữ nguyên số liệu..."
        : "VD: Bám sát mục tiêu và thời hạn của văn bản cấp trên; phân công rõ Phòng/Ban chủ trì, phối hợp...";
    if (mode === "selection") {
      reloadWordContextFromStorage();
      renderTablePlan();
    }
    renderPretty();
  }

  function onBlocChange(opts = {}) {
    state.bloc = $("cmpBlocSel").value === "team" ? "pcdt" : ($("cmpBlocSel").value || "pcdt");
    if ($("cmpBlocLogo") && PCDT.getBlocLogoPath) {
      $("cmpBlocLogo").src = PCDT.getBlocLogoPath(state.bloc);
    }
    if (!opts.fromUserRole && PCDT.getUserRoles && PCDT.setActiveUserRole) {
      const roles = PCDT.getUserRoles();
      if (roles.length > 0) {
        const curActive = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
        const curMatches = curActive && (curActive.orgGroup === state.bloc || (state.bloc !== "team" && curActive.profileId === state.bloc));
        if (!curMatches) {
          const match = roles.find((r) => r.orgGroup === state.bloc || (state.bloc !== "team" && r.profileId === state.bloc));
          PCDT.setActiveUserRole(match ? match.id : "__other__");
        }
        renderUserRoleSwitcher();
      }
    }
    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    const rule = PCDT.resolveAllowedContextForRoleAndScope
      ? PCDT.resolveAllowedContextForRoleAndScope(activeRole, state.scope, state.bloc)
      : { constrained: false };
    const roleMatch = activeRole && (activeRole.orgGroup === state.bloc || activeRole.profileId === state.bloc);
    const isHome = prof && prof.configured && prof.defaultProfileId === state.bloc;
    const prefLevel = rule.constrained && rule.allowedLevels && rule.allowedLevels.length
      ? rule.allowedLevels[0]
      : (roleMatch ? activeRole.level : isHome ? prof.defaultLevel : "company");
    const prefUnit = rule.constrained && rule.fixedUnitId
      ? rule.fixedUnitId
      : (roleMatch ? activeRole.unitId : isHome ? prof.defaultUnitId : "");
    populateLevels(prefLevel);
    $("fmtUnitLabel").textContent =
      state.bloc === "pcdt"
        ? state.level === "company"
          ? "Phòng tham mưu (số /PCĐT-...)"
          : state.level === "dept"
          ? "Phòng đứng tên nội bộ"
          : "Đơn vị trực thuộc ban hành"
        : state.bloc === "team"
        ? "Chọn Tổ trực thuộc"
        : "Đơn vị ban hành";
    populateUnits(prefUnit);
    populateSigners();
    refreshRecipients();
    syncScopeButtonsUI();
    if (state.bloc === "team") $("fmtApprovalChk").checked = false;
    renderPromptSelect(state.currentPromptId);
    renderPretty();
  }

  function initSplitter() {
    const sp = $("splitter");
    const left = $("colLeft");
    const wrap = $("bodyWrap");
    let dragging = false;
    sp.addEventListener("mousedown", (e) => {
      dragging = true;
      e.preventDefault();
      document.body.style.cursor = "col-resize";
    });
    window.addEventListener("mousemove", (e) => {
      if (!dragging) return;
      const rect = wrap.getBoundingClientRect();
      const pct = Math.min(70, Math.max(28, ((e.clientX - rect.left) / rect.width) * 100));
      left.style.width = pct + "%";
    });
    window.addEventListener("mouseup", () => {
      if (!dragging) return;
      dragging = false;
      document.body.style.cursor = "";
      try {
        localStorage.setItem("pcdt_composer_split_v30", left.style.width);
      } catch (_e) {}
    });
    const saved = localStorage.getItem("pcdt_composer_split_v30");
    if (saved && /%$/.test(saved)) left.style.width = saved;
  }

  // =========================================================================
  // KHỞI TẠO & GẮN SỰ KIỆN
  // =========================================================================
  function bindEvents() {
    document.querySelectorAll("#modeTabs .seg-btn").forEach((b) => (b.onclick = () => setMode(b.dataset.mode)));
    document.querySelectorAll("#viewTabs .seg-btn").forEach((b) => (b.onclick = () => setView(b.dataset.view)));

    $("cmpBlocSel").onchange = () => onBlocChange({ fromUserRole: false });
    if ($("cmpUserRoleSel")) {
      $("cmpUserRoleSel").onchange = () => {
        const val = $("cmpUserRoleSel").value;
        if (PCDT.setActiveUserRole) PCDT.setActiveUserRole(val);
        renderUserRoleSwitcher();
        if (val === "__other__") {
          if (state.bloc === "team") {
            $("cmpBlocSel").value = "pcdt";
            onBlocChange({ fromUserRole: true });
          }
          $("fmtSignerRoleSel").value = "__other_role__";
          refreshSignerNames();
          refreshRecipients();
          renderPretty();
          if ($("fmtSignerManualTitle")) $("fmtSignerManualTitle").focus();
          setStage("✏️ Đang ở chế độ Với vai trò khác — nhập chức danh & người ký tùy ý.");
        } else {
          const active = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
          if (active) {
            const targetBloc = active.orgGroup === "team" ? "team" : active.profileId || "pcdt";
            $("cmpBlocSel").value = ["pcdt", "dang", "congdoan", "doan", "team"].includes(targetBloc) ? targetBloc : "pcdt";
          }
          onBlocChange({ fromUserRole: true });
          if (active) setStage(`👤 Đã chuyển sang vai trò: ${active.roleTitle}`);
        }
      };
    }
    $("promptSel").onchange = () => {
      const prev = currentPrompt();
      const dir = $("directiveInput").value.trim();
      if (prev && dir === String(prev.defaultDirective || "").trim()) $("directiveInput").value = "";
      applyPromptSelection($("promptSel").value, true);
    };
    $("promptShowAll").onchange = () => renderPromptSelect(state.currentPromptId);
    $("btnEditPrompt").onclick = openPromptEditor;
    ["peTitle", "peDocType", "peCodeSuffix", "peDirective", "peSystem"].forEach((id) => ($(id).oninput = () => (state.peDirty = true)));
    $("btnPeSave").onclick = savePromptEditor;
    $("btnPeCancel").onclick = () => closePromptEditor(false);
    $("btnPeClose").onclick = () => closePromptEditor(false);

    $("btnPickStyle").onclick = () => $("styleFileInput").click();
    $("styleFileInput").onchange = (e) => {
      pickStyleFile(e.target.files[0]);
      e.target.value = "";
    };
    $("btnClearStyle").onclick = () => {
      state.styleSample = null;
      $("styleFileName").value = "";
    };

    const dz = $("dropZone");
    const colLeft = document.querySelector(".col-left");
    dz.onclick = () => $("attachInput").click();
    dz.onkeydown = (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        $("attachInput").click();
      }
    };
    $("attachInput").onchange = (e) => {
      addFiles(e.target.files);
      e.target.value = "";
    };
    // Chặn trình duyệt / WebView2 tự mở file khi kéo-thả vào bất kỳ vị trí nào
    ["dragover", "drop"].forEach((ev) => {
      window.addEventListener(ev, (e) => {
        if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes("Files")) {
          e.preventDefault();
        }
      });
    });
    const dropTargets = [dz, colLeft].filter(Boolean);
    dropTargets.forEach((target) => {
      ["dragenter", "dragover"].forEach((ev) =>
        target.addEventListener(ev, (e) => {
          e.preventDefault();
          e.stopPropagation();
          if (e.dataTransfer) e.dataTransfer.dropEffect = "copy";
          dz.classList.add("drag");
          if (colLeft) colLeft.classList.add("drag-over");
        })
      );
      target.addEventListener("dragleave", (e) => {
        e.preventDefault();
        if (e.relatedTarget && target.contains(e.relatedTarget)) return;
        dz.classList.remove("drag");
        if (colLeft) colLeft.classList.remove("drag-over");
      });
      target.addEventListener("drop", (e) => {
        e.preventDefault();
        e.stopPropagation();
        dz.classList.remove("drag");
        if (colLeft) colLeft.classList.remove("drag-over");
        const files = e.dataTransfer && e.dataTransfer.files;
        if (files && files.length) addFiles(files);
      });
    });

    $("srcTabText").onclick = () => setSourceTab("text");
    $("srcTabPdf").onclick = () => setSourceTab("pdf");
    $("pdfZoomIn").onclick = () => {
      state.zoom = Math.min(200, state.zoom + 15);
      document.querySelectorAll("#pdfPagesView img").forEach((img) => (img.style.width = state.zoom + "%"));
    };
    $("pdfZoomOut").onclick = () => {
      state.zoom = Math.max(40, state.zoom - 15);
      document.querySelectorAll("#pdfPagesView img").forEach((img) => (img.style.width = state.zoom + "%"));
    };
    $("btnForceOcr").onclick = forceOcrAll;
    $("btnVisionOcr").onclick = runVisionOcr;
    $("srcTextArea").oninput = () => {
      state.srcEdited = true;
      markDirty();
    };

    ["directiveInput", "srcTextArea"].forEach((id) => {
      $(id).addEventListener("focus", () => (state.lastFocusedInput = $(id)));
      $(id).addEventListener("mouseup", () => (state.lastFocusedInput = $(id)));
    });
    $("directiveInput").addEventListener("keydown", (e) => {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        runCompose();
      }
    });
    $("btnMaskSelection").onclick = addMaskRuleFromSelection;
    $("btnOptimizePrompt").onclick = optimizeDirective;
    $("btnRun").onclick = () => runCompose();
    $("btnStop").onclick = () => {
      if (state.abortCtrl) state.abortCtrl.abort();
    };

    $("btnRefreshWordCtx").onclick = requestWordContextRefresh;
    $("btnGenTablePlan").onclick = generateTablePlan;

    $("draftEditor").oninput = () => {
      setDraft($("draftEditor").value, { fromEditor: true });
      markDirty();
    };
    $("btnCopy").onclick = copyDraft;
    $("btnRefine").onclick = () => runCompose({ refine: $("refineInput").value.trim() || "Rà soát và hoàn thiện lại toàn văn chặt chẽ hơn." });
    $("refineInput").addEventListener("keydown", (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        if ($("refineInput").value.trim()) $("btnRefine").click();
      }
    });

    $("fmtToggle").onclick = () => {
      const body = $("fmtBody");
      body.classList.toggle("collapsed");
      $("fmtToggleIcon").textContent = body.classList.contains("collapsed") ? "Mở rộng ▸" : "Thu gọn ▾";
    };
    $("fmtLevelSel").onchange = () => {
      state.level = $("fmtLevelSel").value;
      const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
      populateUnits(PCDT.findMatchingUnitIdForLevel ? PCDT.findMatchingUnitIdForLevel(state.bloc, state.level, prof) : "");
      populateSigners();
      refreshRecipients();
      syncScopeButtonsUI();
      renderPretty();
    };
    if ($("btnFmtScopeExternal")) {
      $("btnFmtScopeExternal").onclick = () => {
        state.scope = "external";
        if (state.bloc === "team") {
          $("cmpBlocSel").value = "pcdt";
          return onBlocChange({ fromUserRole: false });
        }
        onBlocChange({ fromUserRole: true });
      };
    }
    if ($("btnFmtScopeInternal")) {
      $("btnFmtScopeInternal").onclick = () => {
        state.scope = "internal";
        onBlocChange({ fromUserRole: true });
      };
    }
    $("fmtUnitSel").onchange = () => {
      state.unit = $("fmtUnitSel").value;
      populateSigners();
      refreshRecipients();
      renderPretty();
    };
    $("fmtDocTypeSel").onchange = renderPretty;
    $("fmtSignerRoleSel").onchange = () => {
      refreshSignerNames();
      renderPretty();
    };
    $("fmtSignerNameSel").onchange = () => {
      $("fmtSignerManual").style.display = $("fmtSignerNameSel").value === "__manual__" ? "block" : "none";
      renderPretty();
    };
    if ($("fmtSignerManualTitle")) $("fmtSignerManualTitle").oninput = scheduleRender;
    $("fmtSignerManual").oninput = scheduleRender;
    if ($("fmtCopyCount")) $("fmtCopyCount").oninput = () => {
      refreshRecipients();
      scheduleRender();
    };
    $("fmtRecipients").oninput = scheduleRender;
    $("fmtApprovalChk").onchange = renderPretty;
    $("fmtApprovalRoleSel").onchange = renderPretty;

    $("btnInsertDoc").onclick = insertDocToWord;
    $("btnReplaceSel").onclick = replaceSelectionInWord;
    $("btnApplyTable").onclick = applyTableToWord;

    $("btnNewSession").onclick = () => newSession(false);
    $("btnSample").onclick = loadSample;
    $("btnHistory").onclick = () => {
      $("historySearch").value = "";
      $("historyModal").classList.add("show");
      renderHistoryList();
    };
    $("historySearch").oninput = renderHistoryList;
    $("btnHistoryClose").onclick = () => $("historyModal").classList.remove("show");
    $("btnHistoryClearAll").onclick = async () => {
      if (!(await askConfirmDelete("TOÀN BỘ lịch sử soạn thảo"))) return;
      await engine().clearAllHistory();
      state.historyId = "";
      renderHistoryList();
    };
    const saveFsSnap = () => {
      try {
        localStorage.setItem(
          FS_SNAPSHOT_KEY,
          JSON.stringify({
            ts: Date.now(),
            draft: state.draft,
            srcText: $("srcTextArea").value,
            directive: $("directiveInput").value,
            promptId: state.currentPromptId,
            mode: state.mode,
            bloc: state.bloc,
            historyId: state.historyId
          })
        );
      } catch (_e) {}
    };
    $("btnPromptMgr").onclick = () => {
      scheduleAutosave();
      saveFsSnap();
      if (!sendToParent({ type: "OPEN_SYSTEM_SETTINGS", tab: "rules", returnTo: "ai-composer" })) {
        window.open("system-settings.html?tab=rules&v=54", "_blank");
      }
    };
    $("btnAiSettings").onclick = () => {
      scheduleAutosave();
      saveFsSnap();
      if (!sendToParent({ type: "OPEN_SYSTEM_SETTINGS", tab: "ai", returnTo: "ai-composer" })) {
        window.open("system-settings.html?tab=ai&v=54", "_blank");
      }
    };
    if ($("btnCmpFullscreen")) {
      const isFs = new URLSearchParams(window.location.search).get("fs") === "1";
      if (isFs) $("btnCmpFullscreen").title = "Thu nhỏ về kích thước mặc định";
      $("btnCmpFullscreen").onclick = () => {
        try {
          localStorage.setItem(
            FS_SNAPSHOT_KEY,
            JSON.stringify({
              ts: Date.now(),
              draft: state.draft,
              srcText: $("srcTextArea").value,
              directive: $("directiveInput").value,
              promptId: state.currentPromptId,
              mode: state.mode,
              bloc: state.bloc,
              historyId: state.historyId
            })
          );
        } catch (_e) {}
        if (!sendToParent({ type: "TOGGLE_FULLSCREEN" })) {
          try {
            if (!document.fullscreenElement && document.documentElement.requestFullscreen) document.documentElement.requestFullscreen();
            else if (document.fullscreenElement && document.exitFullscreen) document.exitFullscreen();
          } catch (_e) {}
        }
      };
    }
    $("shieldToggleBtn").onclick = toggleShield;
    $("btnClose").onclick = requestClose;

    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        e.preventDefault();
        const bd = $("cmpModalBackdrop");
        if (bd.classList.contains("show")) {
          if (bd._resolver) bd._resolver(undefined);
          return;
        }
        if ($("promptEditModal").classList.contains("show")) return closePromptEditor(false);
        if ($("historyModal").classList.contains("show")) return $("historyModal").classList.remove("show");
        requestClose();
      } else if ((e.ctrlKey || e.metaKey) && (e.key === "n" || e.key === "N")) {
        e.preventDefault();
        newSession(false);
      }
    });

    window.addEventListener("storage", (e) => {
      if (e.key === engine().COMPOSER_WORD_CTX_KEY) reloadWordContextFromStorage();
      if (e.key === "pcdt_ai_settings_v2" || e.key === "pcdt_privacy_shield_v30" || e.key === "gemini_api_key") {
        refreshProviderAndShieldBadges();
      }
      if (e.key === "pcdt_user_dept_profile_v25") {
        renderUserRoleSwitcher();
        const active = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
        if (active) {
          const targetBloc = active.orgGroup === "team" ? "team" : active.profileId || "pcdt";
          if (["pcdt", "dang", "congdoan", "doan", "team"].includes(targetBloc)) $("cmpBlocSel").value = targetBloc;
        }
        onBlocChange();
      }
      if (e.key === "pcdt_prompt_templates_v30") {
        engine()
          .loadPromptTemplates(true)
          .then((list) => {
            state.prompts = list;
            renderPromptSelect(state.currentPromptId);
          });
      }
    });
    window.addEventListener("focus", refreshProviderAndShieldBadges);
  }

  function bindParentMessages() {
    try {
      if (
        typeof Office !== "undefined" &&
        Office.context &&
        Office.context.ui &&
        typeof Office.context.ui.addHandlerAsync === "function" &&
        Office.EventType &&
        Office.EventType.DialogParentMessageReceived
      ) {
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => {
          let msg = {};
          try {
            msg = JSON.parse(arg.message || "{}");
          } catch (_e) {}
          if (msg.type === "WORD_CONTEXT" && msg.ctx) {
            try {
              localStorage.setItem(engine().COMPOSER_WORD_CTX_KEY, JSON.stringify(msg.ctx));
            } catch (_e) {}
            applyWordContext(msg.ctx);
            renderTablePlan();
            setStage("Đã cập nhật vùng chọn / bảng từ Word.");
          } else if (msg.type === "ACTION_RESULT") {
            setStage(msg.message || (msg.ok ? "✅ Đã thực hiện trên Word." : "Lỗi khi thực hiện trên Word."), !msg.ok);
          }
        });
      }
    } catch (_e) {}
  }

  async function init() {
    bindEvents();
    initSplitter();
    populateMaskCategories();
    setStage("Đang nạp danh mục đơn vị, tri thức chức năng nhiệm vụ & mẫu Prompt...");
    try {
      if (PCDT.loadOrgCatalog) await PCDT.loadOrgCatalog(true);
    } catch (_e) {}
    try {
      if (PCDT.loadUnitDutiesFromServer) await PCDT.loadUnitDutiesFromServer(false);
      if (PCDT.loadInternalRulesFromServer) await PCDT.loadInternalRulesFromServer(false);
    } catch (_e) {}
    state.prompts = await engine().loadPromptTemplates(false);

    const prof = PCDT.getUserDeptProfile ? PCDT.getUserDeptProfile() : {};
    const activeRole = PCDT.getActiveUserRole ? PCDT.getActiveUserRole() : null;
    renderUserRoleSwitcher();
    const qs = new URLSearchParams(location.search);
    const rawStartBloc =
      qs.get("bloc") ||
      (activeRole ? (activeRole.orgGroup === "team" ? "pcdt" : activeRole.profileId) : prof && prof.configured ? prof.defaultProfileId : "pcdt");
    const startBloc = rawStartBloc === "team" ? "pcdt" : rawStartBloc;
    $("cmpBlocSel").value = ["pcdt", "dang", "congdoan", "doan"].includes(startBloc) ? startBloc : "pcdt";
    populateDocTypes("Kế hoạch");
    onBlocChange();

    const startMode = qs.get("mode");
    reloadWordContextFromStorage();
    const ctx = state.wordCtx;
    const recent = ctx && Date.now() - Number(ctx.capturedAt || 0) < 2 * 60 * 1000;
    if (["standard", "selection", "freeform"].includes(startMode)) setMode(startMode);
    else if (recent && (ctx.hasTable || (ctx.selectedText && ctx.selectedText.length > 20))) setMode("selection");
    else setMode("standard");

    refreshProviderAndShieldBadges();
    bindParentMessages();
    renderAnalysis();
    setDraft("");
    setStage("Sẵn sàng. Chọn mẫu, đính kèm tài liệu nguồn và bấm \"Thực hiện AI\" (Ctrl+Enter).");
    await offerAutosaveRestore();
  }

  PCDT.AiComposerUI = { init, state, mdToPaperHtml };

  function boot() {
    init().catch((err) => setStage("Lỗi khởi tạo Trợ lý: " + err.message, true));
  }
  if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
    let booted = false;
    const once = () => {
      if (booted) return;
      booted = true;
      boot();
    };
    Office.onReady(once);
    setTimeout(once, 2500);
  } else if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot);
  } else {
    boot();
  }
})(window.PCDT);
