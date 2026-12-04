window.PCDT = window.PCDT || {};

(function (PCDT) {
  const ACTIVE_PROFILE_KEY = "pcdt_active_profile_v2";
  const CUSTOM_PROFILES_KEY = "pcdt_profile_custom_info_v2";
  const TEMPLATE_OPTS_KEY = "pcdt_template_opts_v22";
  const CUSTOM_PRESETS_KEY = "pcdt_custom_unit_presets_v22";
  const SIGNERS_KEY = "pcdt_signers_directory_v22";

  const STANDARD_THREE_CAN_CU_PCDT = [
    "Căn cứ Quyết định số 235/QĐ-EVN ngày 14 tháng 4 năm 2010 của Tập đoàn Điện lực Việt Nam về việc đổi tên các Điện lực trực thuộc Tổng công ty Điện lực miền Nam;",
    "Căn cứ Quyết định số 201/QĐ-HĐTV ngày 05 tháng 8 năm 2025 của Hội đồng thành viên Tổng công ty Điện lực miền Nam về việc ban hành Quy chế tổ chức và hoạt động của Công ty Điện lực Đồng Tháp;",
    "Căn cứ Quyết định số 1677/QĐ-EVNSPC ngày 01 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc ban hành Quy chế phân cấp quản lý giữa Tổng Giám đốc và Giám đốc các đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam và Quyết định số 1824/QĐ-EVNSPC ngày 17 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc sửa đổi, bổ sung một số nội dung trong “Quy chế phân cấp thẩm quyền quản lý giữa Tổng Giám đốc và Giám đốc đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam” được ban hành theo Quyết định số 1677/QĐ-EVNSPC ngày 01/06/2025;"
  ];

  // 12 Phòng/Ban chức năng PC Đồng Tháp (dùng cho cả Cấp Công ty "/PCĐT-<Mã>" và Cấp Phòng "/<Mã>")
  const PCDT_DEPARTMENTS = [
    { id: "vp", code: "VP", name: "Văn phòng", upper: "VĂN PHÒNG", headTitle: "CHÁNH VĂN PHÒNG", authority: "CHÁNH VĂN PHÒNG" },
    { id: "tcns", code: "TCNS", name: "Phòng Tổ chức và Nhân sự", upper: "PHÒNG TỔ CHỨC VÀ NHÂN SỰ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG TỔ CHỨC VÀ NHÂN SỰ" },
    { id: "khvt", code: "KHVT", name: "Phòng Kế hoạch và Vật tư", upper: "PHÒNG KẾ HOẠCH VÀ VẬT TƯ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG KẾ HOẠCH VÀ VẬT TƯ" },
    { id: "tckt", code: "TCKT", name: "Phòng Tài chính Kế toán", upper: "PHÒNG TÀI CHÍNH KẾ TOÁN", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG TÀI CHÍNH KẾ TOÁN" },
    { id: "dt", code: "ĐT", name: "Phòng Quản lý đầu tư", upper: "PHÒNG QUẢN LÝ ĐẦU TƯ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG QUẢN LÝ ĐẦU TƯ" },
    { id: "kt", code: "KT", name: "Phòng Kỹ thuật", upper: "PHÒNG KỸ THUẬT", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG KỸ THUẬT" },
    { id: "kd", code: "KD", name: "Phòng Kinh doanh", upper: "PHÒNG KINH DOANH", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG KINH DOANH" },
    { id: "at", code: "AT", name: "Phòng An toàn", upper: "PHÒNG AN TOÀN", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG AN TOÀN" },
    { id: "dd", code: "ĐĐ", name: "Phòng Điều độ", upper: "PHÒNG ĐIỀU ĐỘ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG ĐIỀU ĐỘ" },
    { id: "kttt", code: "KTTT", name: "Phòng Kiểm tra, thanh tra và Pháp chế", upper: "PHÒNG KIỂM TRA, THANH TRA VÀ PHÁP CHẾ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG KIỂM TRA, THANH TRA VÀ PHÁP CHẾ" },
    { id: "vtcntt", code: "VTCNTT", name: "Phòng KHCN và Chuyển đổi số", upper: "PHÒNG KHOA HỌC CÔNG NGHỆ VÀ CHUYỂN ĐỔI SỐ", headTitle: "TRƯỞNG PHÒNG", authority: "TRƯỞNG PHÒNG KHCN VÀ CHUYỂN ĐỔI SỐ" },
    { id: "qlda", code: "QLDA", name: "Ban Quản lý dự án", upper: "BAN QUẢN LÝ DỰ ÁN", headTitle: "GIÁM ĐỐC BAN", authority: "GIÁM ĐỐC BAN QUẢN LÝ DỰ ÁN" }
  ];

  // Các Đơn vị trực thuộc mẫu (người dùng có thể bổ sung / cập nhật sau)
  const PCDT_SUB_UNITS = [
    { id: "unit_dcl", code: "ĐCL", label: "Điện lực Cao Lãnh (/ĐCL)", upper: "ĐIỆN LỰC CAO LÃNH" },
    { id: "unit_dsd", code: "ĐSĐ", label: "Điện lực Sa Đéc (/ĐSĐ)", upper: "ĐIỆN LỰC SA ĐÉC" },
    { id: "unit_dlbp", code: "ĐLBP", label: "Điện lực Bình Phú (/ĐLBP)", upper: "ĐIỆN LỰC BÌNH PHÚ" },
    { id: "unit_xnct", code: "XNCT", label: "Xí nghiệp Lưới điện cao thế Đồng Tháp (/XNCT)", upper: "XÍ NGHIỆP LƯỚI ĐIỆN CAO THẾ ĐỒNG THÁP" },
    { id: "unit_xndv", code: "XNDV", label: "Xí nghiệp Dịch vụ Điện lực Đồng Tháp (/XNDV)", upper: "XÍ NGHIỆP DỊCH VỤ ĐIỆN LỰC ĐỒNG THÁP" }
  ];

  // Giữ tương thích ngược PCDT_UNIT_PRESETS cho các module cũ
  const PCDT_UNIT_PRESETS = [
    {
      id: "pcdt_company",
      group: "Cấp Công ty",
      label: "Công ty Điện lực Đồng Tháp (Cấp Công ty)",
      parentAgency: "TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
      agencyName: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
      codeSuffix: "PCĐT-VP",
      decisionSuffix: "QĐ-PCĐT",
      authorityTitle: "GIÁM ĐỐC\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
      signerTitle: "GIÁM ĐỐC",
      signerName: "",
      recipients: "- Như trên;\n- Giám đốc, các PGĐ (để b/c);\n- Lưu: VT, VP."
    },
    ...PCDT_DEPARTMENTS.map((d) => ({
      id: `dept_${d.id}`,
      group: "12 Phòng/Ban",
      label: `${d.name} (/${d.code})`,
      parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
      agencyName: d.upper,
      codeSuffix: d.code,
      decisionSuffix: d.code,
      authorityTitle: d.authority,
      signerTitle: d.headTitle,
      signerName: "",
      recipients: `- Như trên;\n- Lưu: ${d.code}.`
    })),
    ...PCDT_SUB_UNITS.map((u) => ({
      id: u.id,
      group: "Đơn vị trực thuộc",
      label: u.label,
      parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
      agencyName: u.upper,
      codeSuffix: `${u.code}-TH`,
      decisionSuffix: `QĐ-${u.code}`,
      authorityTitle: `GIÁM ĐỐC ${u.upper}`,
      signerTitle: "GIÁM ĐỐC",
      signerName: "",
      recipients: "- Như trên;\n- Lưu: VT, TH."
    }))
  ];

  const PROFILES = {
    pcdt: {
      id: "pcdt",
      name: "PC Đồng Tháp (NĐ 30 & EVN)",
      shortName: "PCĐT / NĐ 30",
      regulation: "Nghị định 30/2020/NĐ-CP, QĐ 739/QĐ-EVN & CV 9975/PCĐT-VP",
      mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
      mottoSub: "Độc lập - Tự do - Hạnh phúc",
      hasStarSeparator: false,
      levels: [
        { id: "company", label: "Văn bản Công ty / Đi ra ngoài (GĐ, PGĐ ký — /PCĐT-<Phòng>)" },
        { id: "dept", label: "Văn bản nội bộ Phòng/Ban (Trưởng/Phó phòng ký — /<Mã phòng>)" },
        { id: "unit", label: "Đơn vị trực thuộc (Điện lực / Xí nghiệp)" },
        { id: "team", label: "Các Tổ trực thuộc Công ty (Tổ Thẩm định, Tổ Chuyên gia...)" }
      ],
      defaultInfo: {
        issueLevel: "company",
        unitId: "vp",
        presetId: "pcdt_company",
        parentAgency: "TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
        agencyName: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        location: "Đồng Tháp",
        codeSuffix: "PCĐT-VP",
        decisionSuffix: "QĐ-PCĐT",
        authorityTitle: "GIÁM ĐỐC\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        signerTitle: "GIÁM ĐỐC",
        signerName: "",
        recipients: "- Như trên;\n- Giám đốc, các PGĐ (để b/c);\n- Lưu: VT, VP."
      }
    },
    dang: {
      id: "dang",
      name: "Đảng ủy / Chi bộ (HD 05-HD/VPTW)",
      shortName: "Đảng (05-HD)",
      regulation: "Hướng dẫn 05-HD/VPTW & Quy định 4148-QĐ/VPTW",
      mottoTop: "ĐẢNG CỘNG SẢN VIỆT NAM",
      mottoSub: "",
      hasStarSeparator: true,
      levels: [
        { id: "company", label: "Cấp Đảng ủy Công ty (/ĐU)" },
        { id: "branch", label: "Cấp Chi bộ trực thuộc (/CB)" }
      ],
      defaultInfo: {
        issueLevel: "company",
        unitId: "dang_du",
        presetId: "dang_default",
        parentAgency: "ĐẢNG ỦY TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
        agencyName: "ĐẢNG ỦY CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        location: "Đồng Tháp",
        codeSuffix: "CV/ĐU",
        decisionSuffix: "QĐ/ĐU",
        authorityTitle: "BAN CHẤP HÀNH ĐẢNG BỘ\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        signerTitle: "T/M ĐẢNG ỦY\nBÍ THƯ",
        signerName: "",
        recipients: "- Như trên;\n- Các đ/c Ủy viên BCH Đảng bộ;\n- Các Chi bộ trực thuộc;\n- Lưu Văn phòng Đảng ủy."
      }
    },
    doan: {
      id: "doan",
      name: "Đoàn Thanh niên (HD 29-HD/TWĐTN)",
      shortName: "Đoàn TN (29-HD)",
      regulation: "Hướng dẫn 29-HD/TWĐTN về thể thức văn bản của Đoàn TNCS Hồ Chí Minh",
      mottoTop: "ĐOÀN TNCS HỒ CHÍ MINH",
      mottoSub: "",
      hasStarSeparator: false,
      levels: [
        { id: "company", label: "Cấp Đoàn cơ sở Công ty (/ĐTN)" },
        { id: "branch", label: "Cấp Chi đoàn trực thuộc (/CĐ)" }
      ],
      defaultInfo: {
        issueLevel: "company",
        unitId: "doan_dcs",
        presetId: "doan_default",
        parentAgency: "ĐOÀN TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
        agencyName: "BCH ĐOÀN CƠ SỞ CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        location: "Đồng Tháp",
        codeSuffix: "CV/ĐTN",
        decisionSuffix: "QĐ/ĐTN",
        authorityTitle: "BAN CHẤP HÀNH ĐOÀN CƠ SỞ\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        signerTitle: "TM. BAN CHẤP HÀNH\nBÍ THƯ",
        signerName: "",
        recipients: "- Như trên;\n- Đảng ủy, Ban Giám đốc Công ty (để b/c);\n- Các Chi đoàn trực thuộc;\n- Lưu: VP ĐCS."
      }
    },
    congdoan: {
      id: "congdoan",
      name: "Công đoàn Công ty (QĐ 933/QĐ-TLĐ)",
      shortName: "Công đoàn (933)",
      regulation: "Quyết định 933/QĐ-TLĐ về thể thức văn bản Công đoàn Việt Nam",
      mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
      mottoSub: "Độc lập - Tự do - Hạnh phúc",
      hasStarSeparator: false,
      levels: [
        { id: "company", label: "Cấp Công đoàn Công ty (/CĐPCĐT)" },
        { id: "branch", label: "Cấp Công đoàn bộ phận (/CĐBP)" }
      ],
      defaultInfo: {
        issueLevel: "company",
        unitId: "cd_cty",
        presetId: "congdoan_default",
        parentAgency: "CÔNG ĐOÀN TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
        agencyName: "CÔNG ĐOÀN CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        location: "Đồng Tháp",
        codeSuffix: "CĐPCĐT",
        decisionSuffix: "QĐ-CĐPCĐT",
        authorityTitle: "BAN CHẤP HÀNH CÔNG ĐOÀN\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        signerTitle: "TM. BAN CHẤP HÀNH\nCHỦ TỊCH",
        signerName: "",
        recipients: "- Như trên;\n- Đảng ủy, Ban Giám đốc Công ty (để b/c);\n- Các CĐBP trực thuộc;\n- Lưu: VT, CĐ."
      }
    }
  };

  // --- Chuyển đổi 1 hàng từ danh-muc-don-vi.csv sang object thông tin đơn vị ---
  function catalogRowToUnitInfo(row) {
    return {
      issueLevel: row.cap || "company",
      unitId: row.ma_don_vi || "",
      parentAgency: row.co_quan_cap_tren || "",
      agencyName: row.don_vi_ban_hanh || "",
      location: row.dia_danh || "Đồng Tháp",
      separatorType: row.dau_phan_cach || "line",
      codeSuffix: row.ky_hieu_cong_van || "",
      decisionSuffix:
        row.khoi === "dang" || row.khoi === "doan"
          ? `QĐ/${row.ky_hieu_co_ten_loai || ""}`
          : `QĐ-${row.ky_hieu_co_ten_loai || ""}`,
      typeOrgCode: row.ky_hieu_co_ten_loai || "",
      authorityTitle: row.tham_quyen_ban_hanh || "",
      signerTitle: row.chuc_vu_ky_mac_dinh || "",
      signerName: "",
      recipients: row.noi_nhan_mac_dinh || "- Như trên;\n- Lưu: VT."
    };
  }

  function syncProfilesFromCatalog() {
    const units = PCDT.CATALOG_UNITS || [];
    if (units.length === 0) return;

    Object.keys(PROFILES).forEach((pid) => {
      const firstCo = units.find((u) => u.khoi === pid && u.cap === "company") || units.find((u) => u.khoi === pid);
      if (firstCo) {
        PROFILES[pid].defaultInfo = {
          ...PROFILES[pid].defaultInfo,
          ...catalogRowToUnitInfo(firstCo)
        };
      }
    });
  }

  // --- Giải mã thông tin cơ quan tự động theo Cấp ban hành + Phòng/Ban/Đơn vị (ưu tiên CSV) ---
  function resolveIssuingInfo(profileId, levelId, unitId) {
    const id = profileId || getActiveProfileId();
    const def = getProfileDefinition(id);

    // Nếu là mẫu tự lưu (custom:...)
    if (String(unitId || "").startsWith("custom:")) {
      const cid = String(unitId).slice(7);
      const found = getCustomUnitPresets().find((p) => p.id === cid);
      if (found) {
        return {
          issueLevel: found.issueLevel || levelId || "company",
          unitId,
          parentAgency: found.parentAgency,
          agencyName: found.agencyName,
          location: found.location || "Đồng Tháp",
          separatorType: found.separatorType || (id === "dang" ? "*" : id === "doan" ? "***" : "line"),
          codeSuffix: found.codeSuffix,
          decisionSuffix: found.decisionSuffix,
          typeOrgCode: found.typeOrgCode || "",
          authorityTitle: found.authorityTitle,
          signerTitle: found.signerTitle,
          signerName: found.signerName || "",
          recipients: found.recipients
        };
      }
    }

    // Ưu tiên tra trực tiếp trong danh-muc-don-vi.csv đã nạp
    const csvUnits = (PCDT.CATALOG_UNITS || []).filter((u) => u.khoi === id);
    if (csvUnits.length > 0) {
      const byLevel = csvUnits.filter((u) => u.cap === levelId);
      const pool = byLevel.length > 0 ? byLevel : csvUnits;
      const exact = pool.find((u) => u.ma_don_vi === unitId) || pool[0];
      if (exact) return catalogRowToUnitInfo(exact);
    }

    if (id === "pcdt") {
      if (levelId === "dept") {
        const d = PCDT_DEPARTMENTS.find((x) => x.id === unitId) || PCDT_DEPARTMENTS[0];
        return {
          issueLevel: "dept",
          unitId: d.id,
          parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
          agencyName: d.upper,
          location: "Đồng Tháp",
          codeSuffix: d.code,
          decisionSuffix: d.code,
          authorityTitle: d.authority,
          signerTitle: d.headTitle,
          signerName: "",
          recipients: `- Như trên;\n- Lưu: ${d.code}.`
        };
      }
      if (levelId === "team") {
        const teams = getCompanyTeams();
        const tm = teams.find((t) => t.id === unitId) || teams[0] || { id: "team_thamdinh", name: "TỔ THẨM ĐỊNH", code: "ĐT", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP" };
        return {
          issueLevel: "team",
          unitId: tm.id,
          parentAgency: tm.parentAgency || "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
          agencyName: tm.name,
          location: "Đồng Tháp",
          codeSuffix: tm.code || "ĐT",
          decisionSuffix: tm.code || "ĐT",
          authorityTitle: tm.name,
          signerTitle: "TỔ TRƯỞNG",
          signerName: "",
          recipients: `- Như trên;\n- Lưu: ${tm.code || "ĐT"}.`
        };
      }
      if (levelId === "unit") {
        const u = PCDT_SUB_UNITS.find((x) => x.id === unitId) || PCDT_SUB_UNITS[0];
        return {
          issueLevel: "unit",
          unitId: u.id,
          parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
          agencyName: u.upper,
          location: "Đồng Tháp",
          codeSuffix: `${u.code}-TH`,
          decisionSuffix: `QĐ-${u.code}`,
          authorityTitle: `GIÁM ĐỐC ${u.upper}`,
          signerTitle: "GIÁM ĐỐC",
          signerName: "",
          recipients: "- Như trên;\n- Lưu: VT, TH."
        };
      }
      // Cấp Công ty + Phòng/Ban soạn thảo -> tự ghép /PCĐT-<Mã Phòng> & Lưu: VT, <Mã Phòng>.
      const d = PCDT_DEPARTMENTS.find((x) => x.id === unitId) || PCDT_DEPARTMENTS[0];
      return {
        issueLevel: "company",
        unitId: d.id,
        parentAgency: "TỔNG CÔNG TY ĐIỆN LỰC MIỀN NAM",
        agencyName: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        location: "Đồng Tháp",
        codeSuffix: `PCĐT-${d.code}`,
        decisionSuffix: "QĐ-PCĐT",
        authorityTitle: "GIÁM ĐỐC\nCÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        signerTitle: "GIÁM ĐỐC",
        signerName: "",
        recipients: `- Như trên;\n- Giám đốc, các PGĐ (để b/c);\n- Lưu: VT, ${d.code}.`
      };
    }

    if (id === "dang" && levelId === "branch") {
      return {
        issueLevel: "branch",
        unitId: "dang_cb",
        parentAgency: "ĐẢNG ỦY CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        agencyName: "CHI BỘ ...",
        location: "Đồng Tháp",
        codeSuffix: "CV/CB",
        decisionSuffix: "QĐ/CB",
        authorityTitle: "CHI ỦY CHI BỘ ...",
        signerTitle: "T/M CHI BỘ\nBÍ THƯ",
        signerName: "",
        recipients: "- Như trên;\n- Đảng ủy Công ty (để b/c);\n- Lưu Chi bộ."
      };
    }

    if (id === "doan" && levelId === "branch") {
      return {
        issueLevel: "branch",
        unitId: "doan_cd",
        parentAgency: "ĐOÀN CƠ SỞ CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        agencyName: "BCH CHI ĐOÀN ...",
        location: "Đồng Tháp",
        codeSuffix: "CV/CĐ",
        decisionSuffix: "QĐ/CĐ",
        authorityTitle: "BAN CHẤP HÀNH CHI ĐOÀN ...",
        signerTitle: "TM. BCH CHI ĐOÀN\nBÍ THƯ",
        signerName: "",
        recipients: "- Như trên;\n- BCH Đoàn cơ sở (để b/c);\n- Lưu Chi đoàn."
      };
    }

    if (id === "congdoan" && levelId === "branch") {
      return {
        issueLevel: "branch",
        unitId: "cd_bp",
        parentAgency: "CÔNG ĐOÀN CÔNG TY ĐIỆN LỰC ĐỒNG THÁP",
        agencyName: "CÔNG ĐOÀN BỘ PHẬN ...",
        location: "Đồng Tháp",
        codeSuffix: "CĐBP",
        decisionSuffix: "QĐ-CĐBP",
        authorityTitle: "BAN CHẤP HÀNH CÔNG ĐOÀN BỘ PHẬN ...",
        signerTitle: "TM. BAN CHẤP HÀNH\nCHỦ TỊCH",
        signerName: "",
        recipients: "- Như trên;\n- BCH Công đoàn Công ty (để b/c);\n- Lưu: CĐBP."
      };
    }

    return { ...def.defaultInfo };
  }

  function getUnitOptionsForLevel(profileId, levelId) {
    const id = profileId || getActiveProfileId();
    const list = [];

    const csvUnits = (PCDT.CATALOG_UNITS || []).filter((u) => u.khoi === id && u.cap === levelId);
    if (csvUnits.length > 0) {
      const grpLabel =
        id === "pcdt" && levelId === "company"
          ? "Phòng/Ban tham mưu (Cấp Công ty — CSV)"
          : id === "pcdt" && levelId === "dept"
          ? "Phòng/Ban nội bộ (CSV)"
          : id === "pcdt" && levelId === "unit"
          ? "Đơn vị trực thuộc (CSV)"
          : id === "pcdt" && levelId === "team"
          ? "Các Tổ trực thuộc Công ty (CSV)"
          : "Danh mục từ file CSV";

      csvUnits.forEach((u) => {
        let display;
        if (id === "pcdt" && levelId === "company") {
          const deptMeta = PCDT_DEPARTMENTS.find((d) => d.id === u.ma_don_vi);
          const deptLabel = deptMeta ? deptMeta.name : (u.ghi_chu || u.don_vi_ban_hanh);
          display = `${deptLabel} (/${u.ky_hieu_cong_van})`;
        } else if (id === "pcdt" && levelId === "team") {
          const notePart = String(u.ghi_chu || "").includes("|") ? String(u.ghi_chu || "").split("|").slice(1).join("|").trim() : "";
          display = `${u.don_vi_ban_hanh}${u.ky_hieu_cong_van ? ` (/${u.ky_hieu_cong_van})` : ""}${notePart ? ` — ${notePart}` : ""}`;
        } else {
          display = `${u.don_vi_ban_hanh}${u.ky_hieu_cong_van ? ` (/${u.ky_hieu_cong_van})` : ""}`;
        }
        list.push({ id: u.ma_don_vi, label: display, group: grpLabel });
      });
    } else if (id === "pcdt") {
      if (levelId === "team") {
        getCompanyTeams().forEach((t) =>
          list.push({ id: t.id, label: `${t.name} (/${t.code})`, group: "Các Tổ trực thuộc Công ty" })
        );
      } else if (levelId === "unit") {
        PCDT_SUB_UNITS.forEach((u) => list.push({ id: u.id, label: u.label, group: "Đơn vị trực thuộc" }));
      } else {
        const suffixHint = levelId === "company" ? "PCĐT-" : "";
        PCDT_DEPARTMENTS.forEach((d) =>
          list.push({
            id: d.id,
            label: `${d.name} (/${suffixHint}${d.code})`,
            group: levelId === "company" ? "Phòng/Ban tham mưu (Cấp Công ty)" : "12 Phòng/Ban nội bộ"
          })
        );
      }
    } else {
      const resolved = resolveIssuingInfo(id, levelId, "");
      list.push({ id: resolved.unitId || `${id}_${levelId}`, label: resolved.agencyName, group: "Mặc định khối" });
    }

    // Thêm các mẫu tự lưu của khối này
    const customs = getCustomUnitPresets().filter((p) => !p.profileId || p.profileId === id);
    customs.forEach((p) => {
      list.push({ id: `custom:${p.id}`, label: `⭐ ${p.label}`, group: "Mẫu tự lưu của tôi" });
    });

    // Ghim "⭐ Phòng của tôi" lên đầu danh sách nếu người dùng đã khai báo phòng ban công tác
    const userProf = getUserDeptProfile();
    const pinnedId = findMatchingUnitIdForLevel(id, levelId, userProf, list);
    if (pinnedId) {
      const idx = list.findIndex((o) => o.id === pinnedId);
      if (idx >= 0) {
        const [item] = list.splice(idx, 1);
        const cleanLbl = String(item.label || "").replace(/^⭐\s*/, "");
        list.unshift({ ...item, label: `⭐ ${cleanLbl}`, group: "⭐ Phòng của tôi" });
      }
    }
    return list;
  }

  // --- Thông số chèn thể thức (mặc định: tự điền ngày hôm nay) ---
  const DEFAULT_TEMPLATE_OPTIONS = {
    dateMode: "today", // "today" | "blank"
    headerFontSize: 12, // 12 | 13
    headerLeftRatio: 41.5, // 40 | 41.5 | 45
    signatureBlankLines: 4 // 3 | 4 | 5
  };

  function getTemplateOptions() {
    try {
      const saved = JSON.parse(localStorage.getItem(TEMPLATE_OPTS_KEY) || "null");
      if (!saved || typeof saved !== "object") return { ...DEFAULT_TEMPLATE_OPTIONS };
      return { ...DEFAULT_TEMPLATE_OPTIONS, ...saved };
    } catch (_e) {
      return { ...DEFAULT_TEMPLATE_OPTIONS };
    }
  }

  function saveTemplateOptions(opts) {
    const next = { ...getTemplateOptions(), ...opts };
    localStorage.setItem(TEMPLATE_OPTS_KEY, JSON.stringify(next));
    return next;
  }

  // --- Danh bạ Người ký 2 nhóm (Lãnh đạo phê duyệt & Lãnh đạo cấp Phòng/Ban — đồng bộ config/danh-ba-nguoi-ky.csv) ---
  const DEFAULT_SIGNERS = [
    { id: "sig_gd", group: "approver", khoi: "pcdt", deptCode: "", label: "GIÁM ĐỐC", title: "GIÁM ĐỐC", approvalTitle: "Giám đốc", name: "", note: "Ban Giám đốc" },
    { id: "sig_pgd1", group: "approver", khoi: "pcdt", deptCode: "", label: "KT. GIÁM ĐỐC / PHÓ GIÁM ĐỐC", title: "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC", approvalTitle: "Phó Giám đốc", name: "", note: "Ban Giám đốc" },
    { id: "sig_cd_ct", group: "approver", khoi: "congdoan", deptCode: "", label: "TM. BAN CHẤP HÀNH / CHỦ TỊCH", title: "TM. BAN CHẤP HÀNH\nCHỦ TỊCH", approvalTitle: "Chủ tịch Công đoàn", name: "", note: "Công đoàn Công ty" },
    { id: "sig_doan_bt", group: "approver", khoi: "doan", deptCode: "", label: "TM. BCH ĐOÀN CÔNG TY / BÍ THƯ", title: "TM. BCH ĐOÀN CÔNG TY\nBÍ THƯ", approvalTitle: "Bí thư Đoàn Thanh niên", name: "", note: "Đoàn Thanh niên Công ty" },
    { id: "sig_dang_bt", group: "approver", khoi: "dang", deptCode: "", label: "T/M ĐẢNG ỦY / BÍ THƯ", title: "T/M ĐẢNG ỦY\nBÍ THƯ", approvalTitle: "Bí thư Đảng ủy", name: "", note: "Đảng ủy Công ty" },
    { id: "sig_vp_tp", group: "dept", khoi: "pcdt", deptCode: "vp", label: "CHÁNH VĂN PHÒNG (Văn phòng)", title: "CHÁNH VĂN PHÒNG", approvalTitle: "Chánh Văn phòng", name: "", note: "Văn phòng" },
    { id: "sig_kt_tp", group: "dept", khoi: "pcdt", deptCode: "kt", label: "TRƯỞNG PHÒNG (Phòng Kỹ thuật)", title: "TRƯỞNG PHÒNG", approvalTitle: "Trưởng phòng Kỹ thuật", name: "", note: "Phòng Kỹ thuật" }
  ];

  function inferApprovalTitle(titleStr, explicitApproval) {
    if (explicitApproval && String(explicitApproval).trim()) return String(explicitApproval).trim();
    const up = String(titleStr || "").toUpperCase();
    if (up.includes("PHÓ GIÁM ĐỐC")) return "Phó Giám đốc";
    if (up.includes("GIÁM ĐỐC")) return "Giám đốc";
    if (up.includes("CHỦ TỊCH")) return "Chủ tịch Công đoàn";
    if (up.includes("ĐOÀN") && up.includes("BÍ THƯ")) return "Bí thư Đoàn Thanh niên";
    if (up.includes("ĐẢNG") && up.includes("BÍ THƯ")) return "Bí thư Đảng ủy";
    if (up.includes("PHÓ CHÁNH VĂN PHÒNG")) return "Phó Chánh Văn phòng";
    if (up.includes("CHÁNH VĂN PHÒNG")) return "Chánh Văn phòng";
    if (up.includes("PHÓ TRƯỞNG BAN")) return "Phó Trưởng ban";
    if (up.includes("TRƯỞNG BAN")) return "Trưởng ban";
    if (up.includes("PHÓ TRƯỞNG PHÒNG")) return "Phó Trưởng phòng";
    if (up.includes("TRƯỞNG PHÒNG")) return "Trưởng phòng";
    return String(titleStr || "").replace(/\r?\n/g, " / ").trim();
  }

  function normalizeSignerEntry(s) {
    const title = String(s.title || "").trim();
    const name = String(s.name || "").trim();
    const rawGrp = String(s.group || "").trim().toLowerCase();
    const group = rawGrp === "approver" ? "approver" : (rawGrp === "team" ? "team" : (rawGrp === "dept" ? "dept" : (/GIÁM ĐỐC|CHỦ TỊCH|BÍ THƯ/i.test(title) ? "approver" : "dept")));
    const note = String(s.note || "").trim();
    const singleLineTitle = title.replace(/\r?\n/g, " / ");
    const baseLabel = name ? `${singleLineTitle} — ${name}` : singleLineTitle;
    const label = !name && note && group === "dept" ? `${singleLineTitle} (${note})` : baseLabel;
    return {
      id: s.id || ("sig_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5)),
      group,
      khoi: String(s.khoi || "pcdt").trim().toLowerCase(),
      deptCode: String(s.deptCode || "").trim().toLowerCase(),
      title,
      approvalTitle: inferApprovalTitle(title, s.approvalTitle),
      name,
      note,
      label
    };
  }

  function getSignersDirectory() {
    // Ưu tiên danh mục từ config/danh-ba-nguoi-ky.csv nếu đã nạp (v2.6), fallback localStorage hoặc DEFAULT_SIGNERS
    if (Array.isArray(PCDT.CATALOG_SIGNERS) && PCDT.CATALOG_SIGNERS.length > 0) {
      return PCDT.CATALOG_SIGNERS.map(normalizeSignerEntry);
    }
    try {
      const saved = JSON.parse(localStorage.getItem(SIGNERS_KEY) || "null");
      if (Array.isArray(saved) && saved.length > 0) return saved.map(normalizeSignerEntry);
    } catch (_e) {}
    return DEFAULT_SIGNERS.map(normalizeSignerEntry);
  }

  function saveSignersDirectory(list) {
    const normalized = (list || []).map(normalizeSignerEntry);
    localStorage.setItem(SIGNERS_KEY, JSON.stringify(normalized));
    PCDT.CATALOG_SIGNERS = normalized;
    return normalized;
  }

  async function persistSignersDirectory(list) {
    const normalized = saveSignersDirectory(list);
    if (typeof PCDT.persistCatalogCsv === "function") {
      return await PCDT.persistCatalogCsv("signers", normalized);
    }
    return { savedToDisk: false };
  }

  function getApproverSigners() {
    return getSignersDirectory().filter((s) => s.group === "approver");
  }

  function getDeptSigners(deptSlug) {
    const slug = String(deptSlug || "").trim().toLowerCase().replace(/^dept_/i, "");
    const allDept = getSignersDirectory().filter((s) => s.group === "dept");
    if (!slug) return allDept;
    return allDept.filter((s) => s.deptCode === slug);
  }

  function addSignerToDirectory(title, name, extra = {}) {
    const t = String(title || "").trim();
    const n = String(name || "").trim();
    if (!t) return null;
    const list = getSignersDirectory();
    const entry = normalizeSignerEntry({
      ...extra,
      id: "sig_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5),
      title: t,
      name: n
    });
    list.push(entry);
    saveSignersDirectory(list);
    return entry;
  }

  function updateSignerInDirectory(id, title, name, extra = {}) {
    const t = String(title || "").trim();
    const n = String(name || "").trim();
    if (!id || !t) return null;
    const list = getSignersDirectory();
    const idx = list.findIndex((s) => s.id === id);
    if (idx === -1) return null;
    list[idx] = normalizeSignerEntry({ ...list[idx], ...extra, id, title: t, name: n });
    saveSignersDirectory(list);
    return list[idx];
  }

  function removeSignerFromDirectory(id) {
    const list = getSignersDirectory().filter((s) => s.id !== id);
    saveSignersDirectory(list.length > 0 ? list : DEFAULT_SIGNERS.map(normalizeSignerEntry));
  }

  // --- Quản lý Mẫu Đơn vị tự lưu (Custom Presets) ---
  function getCustomUnitPresets() {
    try {
      const saved = JSON.parse(localStorage.getItem(CUSTOM_PRESETS_KEY) || "[]");
      return Array.isArray(saved) ? saved : [];
    } catch (_e) {
      return [];
    }
  }

  function saveCustomUnitPreset(label, profileId, info) {
    const cleanLabel = String(label || "").trim();
    if (!cleanLabel) return null;
    const list = getCustomUnitPresets();
    const entry = {
      id: "up_" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5),
      label: cleanLabel,
      profileId: profileId || getActiveProfileId(),
      ...info
    };
    list.push(entry);
    localStorage.setItem(CUSTOM_PRESETS_KEY, JSON.stringify(list));
    return entry;
  }

  function removeCustomUnitPreset(id) {
    const cleanId = String(id || "").replace(/^custom:/, "");
    const next = getCustomUnitPresets().filter((p) => p.id !== cleanId);
    localStorage.setItem(CUSTOM_PRESETS_KEY, JSON.stringify(next));
  }

  // --- Xuất / Nhập toàn bộ cấu hình thể thức JSON ---
  function exportTemplateConfigBundle() {
    return {
      schema: "pcdt-template-config-v2.2",
      exportedAt: new Date().toISOString(),
      activeProfile: getActiveProfileId(),
      customProfilesInfo: getAllSavedCustomInfo(),
      templateOptions: getTemplateOptions(),
      customUnitPresets: getCustomUnitPresets(),
      signersDirectory: getSignersDirectory()
    };
  }

  function importTemplateConfigBundle(rawObj) {
    if (!rawObj || typeof rawObj !== "object" || rawObj.schema !== "pcdt-template-config-v2.2") {
      throw new Error("Tệp JSON không đúng định dạng cấu hình thể thức PC Đồng Tháp v2.2.");
    }
    if (rawObj.customProfilesInfo && typeof rawObj.customProfilesInfo === "object") {
      localStorage.setItem(CUSTOM_PROFILES_KEY, JSON.stringify(rawObj.customProfilesInfo));
    }
    if (rawObj.templateOptions && typeof rawObj.templateOptions === "object") {
      saveTemplateOptions(rawObj.templateOptions);
    }
    if (Array.isArray(rawObj.customUnitPresets)) {
      localStorage.setItem(CUSTOM_PRESETS_KEY, JSON.stringify(rawObj.customUnitPresets));
    }
    if (Array.isArray(rawObj.signersDirectory) && rawObj.signersDirectory.length > 0) {
      saveSignersDirectory(rawObj.signersDirectory);
    }
    if (rawObj.activeProfile && PROFILES[rawObj.activeProfile]) {
      setActiveProfileId(rawObj.activeProfile);
    }
    return true;
  }

  // --- API Profile cơ bản (hỗ trợ cả quy chuẩn tùy chỉnh từ Studio v2.4) ---
  function ensureCustomProfilesHydrated() {
    const allStds = getAllStandards();
    Object.keys(allStds).forEach((id) => {
      if (!PROFILES[id]) {
        const s = allStds[id];
        const baseProf = PROFILES[s.baseType] || PROFILES.pcdt;
        PROFILES[id] = {
          ...baseProf,
          id,
          name: s.name || id,
          shortName: s.shortName || (s.name || id).slice(0, 18),
          headerStyle: s.baseType || "nd30"
        };
      }
    });
  }

  function getActiveProfileId() {
    ensureCustomProfilesHydrated();
    const saved = localStorage.getItem(ACTIVE_PROFILE_KEY);
    return saved && PROFILES[saved] ? saved : "pcdt";
  }

  function setActiveProfileId(profileId) {
    ensureCustomProfilesHydrated();
    if (PROFILES[profileId]) {
      localStorage.setItem(ACTIVE_PROFILE_KEY, profileId);
    }
  }

  function getProfileDefinition(profileId) {
    ensureCustomProfilesHydrated();
    return PROFILES[profileId || getActiveProfileId()] || PROFILES.pcdt;
  }

  function getAllSavedCustomInfo() {
    try {
      const parsed = JSON.parse(localStorage.getItem(CUSTOM_PROFILES_KEY) || "{}");
      return parsed && typeof parsed === "object" ? parsed : {};
    } catch (_e) {
      return {};
    }
  }

  function getProfileUserInfo(profileId) {
    const id = profileId || getActiveProfileId();
    const def = getProfileDefinition(id);
    const all = getAllSavedCustomInfo();
    return { ...def.defaultInfo, ...(all[id] || {}) };
  }

  function saveProfileUserInfo(profileId, info) {
    const id = profileId || getActiveProfileId();
    const all = getAllSavedCustomInfo();
    all[id] = { ...getProfileUserInfo(id), ...info };
    localStorage.setItem(CUSTOM_PROFILES_KEY, JSON.stringify(all));
    return all[id];
  }

  function getPcdtPresetById(presetId) {
    return PCDT_UNIT_PRESETS.find((p) => p.id === presetId) || PCDT_UNIT_PRESETS[0];
  }

  // --- HỒ SƠ PHÒNG BAN MẶC ĐỊNH CỦA NGƯỜI SỬ DỤNG (v2.5) ---
  const USER_DEPT_PROFILE_KEY = "pcdt_user_dept_profile_v25";
  const DEFAULT_USER_DEPT_PROFILE = {
    configured: false,
    defaultProfileId: "pcdt",
    defaultLevel: "company",
    defaultUnitId: "vp",
    deptShortCode: "VP",
    customRecipients: "",
    defaultSignerId: "",
    defaultApprovalEnabled: false,
    defaultApprovalRole: "Phó Giám đốc",
    defaultApprovalName: ""
  };

  function normalizeDeptSlug(unitId) {
    return String(unitId || "").trim().replace(/^dept_/i, "");
  }

  function extractShortDeptCode(profileId, levelId, unitId) {
    const info = resolveIssuingInfo(profileId, levelId, unitId);
    const suf = String(info.codeSuffix || "").trim();
    if (suf.includes("-")) return suf.split("-").pop().trim();
    if (suf.includes("/")) return suf.split("/").pop().trim();
    return suf || "VP";
  }

  function buildSuggestedRecipientsForUnit(profileId, levelId, unitId) {
    const info = resolveIssuingInfo(profileId, levelId, unitId);
    if (profileId === "pcdt" && levelId === "company") {
      const code = extractShortDeptCode(profileId, levelId, unitId);
      return `- Như trên;\n- Giám đốc, các PGĐ (để b/c);\n- Lưu: VT, ${code}.`;
    }
    if (profileId === "pcdt" && levelId === "dept") {
      const code = extractShortDeptCode(profileId, levelId, unitId);
      return `- Như trên;\n- Lưu: ${code}.`;
    }
    return info.recipients || "- Như trên;\n- Lưu: VT.";
  }

  function getUserDeptProfile() {
    try {
      const raw = JSON.parse(localStorage.getItem(USER_DEPT_PROFILE_KEY) || "null");
      if (raw && typeof raw === "object") {
        return { ...DEFAULT_USER_DEPT_PROFILE, ...raw };
      }
    } catch (_e) {}
    return { ...DEFAULT_USER_DEPT_PROFILE };
  }

  function saveUserDeptProfile(partial) {
    const cur = getUserDeptProfile();
    const next = { ...cur, ...partial, configured: true };
    next.deptShortCode = extractShortDeptCode(next.defaultProfileId, next.defaultLevel, next.defaultUnitId);
    localStorage.setItem(USER_DEPT_PROFILE_KEY, JSON.stringify(next));
    // Đồng bộ cấu hình lãnh đạo phê duyệt mặc định cho Taskpane
    localStorage.setItem(
      "pcdt_approval_leader_v24",
      JSON.stringify({
        role: next.defaultApprovalRole || "Phó Giám đốc",
        name: next.defaultApprovalName || ""
      })
    );
    return next;
  }

  function findMatchingUnitIdForLevel(profileId, levelId, userProf, candidateList = null) {
    if (!userProf || !userProf.configured) return "";
    if (profileId !== userProf.defaultProfileId) return "";

    const hasId = (targetId) => {
      if (!targetId) return false;
      if (Array.isArray(candidateList)) return candidateList.some((o) => o.id === targetId);
      const csvUnits = (PCDT.CATALOG_UNITS || []).filter((u) => u.khoi === profileId && u.cap === levelId);
      if (csvUnits.length > 0) return csvUnits.some((u) => u.ma_don_vi === targetId);
      if (profileId === "pcdt" && (levelId === "company" || levelId === "dept")) {
        return PCDT_DEPARTMENTS.some((d) => d.id === targetId || `dept_${d.id}` === targetId);
      }
      return false;
    };

    if (levelId === userProf.defaultLevel && hasId(userProf.defaultUnitId)) {
      return userProf.defaultUnitId;
    }

    // Tự đồng bộ cùng mã phòng khi đổi giữa Văn bản Công ty (/PCĐT-<Phòng>) và Nội bộ Phòng/Ban (/<Mã phòng>)
    if (profileId === "pcdt" && (levelId === "company" || levelId === "dept")) {
      const slug = normalizeDeptSlug(userProf.defaultUnitId);
      if (!slug) return "";
      const mapped = levelId === "dept" ? `dept_${slug}` : slug;
      if (hasId(mapped)) return mapped;
      if (hasId(slug)) return slug;
    }
    return "";
  }

  function applyUserDeptDefaultsForSession() {
    const prof = getUserDeptProfile();
    if (!prof.configured) return false;
    const pid = prof.defaultProfileId || "pcdt";
    setActiveProfileId(pid);
    const resolved = resolveIssuingInfo(pid, prof.defaultLevel || "company", prof.defaultUnitId || "");
    const recipients = (prof.customRecipients || "").trim() || buildSuggestedRecipientsForUnit(pid, prof.defaultLevel || "company", prof.defaultUnitId || "");
    resolved.recipients = recipients;

    if (prof.defaultSignerId) {
      const sig = getSignersDirectory().find((s) => s.id === prof.defaultSignerId);
      if (sig) {
        resolved.signerTitle = sig.title || resolved.signerTitle;
        resolved.signerName = sig.name || resolved.signerName;
      }
    }
    saveProfileUserInfo(pid, resolved);
    return true;
  }

  function getUserDeptSummaryText() {
    const prof = getUserDeptProfile();
    if (!prof.configured) return "Chưa thiết lập phòng ban mặc định (đang dùng PCĐT - Văn phòng)";
    const def = getProfileDefinition(prof.defaultProfileId);
    const resolved = resolveIssuingInfo(prof.defaultProfileId, prof.defaultLevel, prof.defaultUnitId);
    const levelObj = (def.levels || []).find((l) => l.id === prof.defaultLevel);
    const levelShort =
      prof.defaultLevel === "dept"
        ? "Nội bộ Phòng"
        : prof.defaultLevel === "unit"
        ? "Đơn vị trực thuộc"
        : prof.defaultLevel === "branch"
        ? "Chi bộ / Chi đoàn"
        : "Công ty / Đi ra ngoài";
    return `${resolved.agencyName} · /${resolved.codeSuffix} (${levelShort || levelObj?.label || ""})`;
  }

  // --- KHO CẤU HÌNH QUY CHUẨN CHI TIẾT TỪNG THÀNH PHẦN (v2.4 Studio) ---
  const STANDARDS_STORAGE_KEY = "pcdt_standards_config_v24";
  const URGENCY_MARKS_KEY = "pcdt_urgency_marks_v24";

  const DEFAULT_STANDARDS = {
    pcdt: {
      id: "pcdt",
      name: "PC Đồng Tháp (NĐ 30 & QĐ 739/EVN)",
      shortName: "PCĐT / NĐ 30",
      baseType: "pcdt",
      regulation: "Nghị định 30/2020/NĐ-CP, QĐ 739/QĐ-EVN & CV 9975/PCĐT-VP",
      mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
      mottoTopSize: 12,
      mottoTopBold: true,
      mottoTopItalic: false,
      mottoTopUnderline: false,
      showMottoSub: true,
      mottoSub: "Độc lập - Tự do - Hạnh phúc",
      mottoSubSize: 13,
      mottoSubBold: true,
      mottoSubItalic: false,
      mottoRuleStyle: "line",
      parentSize: 12,
      parentBold: false,
      parentItalic: false,
      parentUpper: true,
      agencySize: 12,
      agencyBold: true,
      agencyItalic: false,
      agencyUpper: true,
      separatorType: "line",
      soHasColon: true,
      soSize: 13,
      dateSize: 13,
      dateItalic: true,
      headerLeftRatio: 41.5,
      paperSize: "A4",
      orientation: "portrait",
      marginTop: 20,
      marginBottom: 20,
      marginLeft: 30,
      marginRight: 15,
      gutterMm: 0,
      gutterPos: "left",
      headerDistMm: 10,
      footerDistMm: 10,
      mirrorMargins: false,
      fontName: "Times New Roman",
      bodySize: 13,
      indentCm: 1.27,
      lineSpacing: 1.15,
      spaceBeforeAfter: 6,
      docTypeTitleSize: 14,
      abstractSize: 13,
      recipientsTitleSize: 12,
      recipientsTitleBold: true,
      recipientsTitleItalic: true,
      recipientsItemSize: 11,
      signerTitleSize: 13,
      signerNameSize: 13,
      signatureBlankLines: 4
    },
    dang: {
      id: "dang",
      name: "Văn bản Đảng (HD 05-HD/VPTW & QĐ 4148)",
      shortName: "Đảng (05-HD)",
      baseType: "dang",
      regulation: "Hướng dẫn 05-HD/VPTW & Quy định 4148-QĐ/VPTW của Văn phòng TW Đảng",
      mottoTop: "ĐẢNG CỘNG SẢN VIỆT NAM",
      mottoTopSize: 15,
      mottoTopBold: true,
      mottoTopItalic: false,
      mottoTopUnderline: false,
      showMottoSub: false,
      mottoSub: "",
      mottoSubSize: 14,
      mottoSubBold: true,
      mottoSubItalic: false,
      mottoRuleStyle: "none",
      parentSize: 13,
      parentBold: false,
      parentItalic: false,
      parentUpper: true,
      agencySize: 13,
      agencyBold: true,
      agencyItalic: false,
      agencyUpper: true,
      separatorType: "*",
      soHasColon: false,
      soSize: 14,
      dateSize: 14,
      dateItalic: true,
      headerLeftRatio: 42,
      paperSize: "A4",
      orientation: "portrait",
      marginTop: 20,
      marginBottom: 20,
      marginLeft: 30,
      marginRight: 15,
      gutterMm: 0,
      gutterPos: "left",
      headerDistMm: 10,
      footerDistMm: 10,
      mirrorMargins: false,
      fontName: "Times New Roman",
      bodySize: 14,
      indentCm: 1.27,
      lineSpacing: 1.15,
      spaceBeforeAfter: 6,
      docTypeTitleSize: 16,
      abstractSize: 14,
      recipientsTitleSize: 14,
      recipientsTitleBold: true,
      recipientsTitleItalic: false,
      recipientsItemSize: 11,
      signerTitleSize: 14,
      signerNameSize: 14,
      signatureBlankLines: 4
    },
    doan: {
      id: "doan",
      name: "Đoàn TNCS Hồ Chí Minh (HD 29-HD/TWĐTN)",
      shortName: "Đoàn TN (29-HD)",
      baseType: "doan",
      regulation: "Hướng dẫn số 29-HD/TWĐTN-VP của Ban Bí thư Trung ương Đoàn",
      mottoTop: "ĐOÀN TNCS HỒ CHÍ MINH",
      mottoTopSize: 15,
      mottoTopBold: true,
      mottoTopItalic: false,
      mottoTopUnderline: true,
      showMottoSub: false,
      mottoSub: "",
      mottoSubSize: 14,
      mottoSubBold: true,
      mottoSubItalic: false,
      mottoRuleStyle: "underline",
      parentSize: 13,
      parentBold: false,
      parentItalic: false,
      parentUpper: true,
      agencySize: 14,
      agencyBold: true,
      agencyItalic: false,
      agencyUpper: true,
      separatorType: "***",
      soHasColon: true,
      soSize: 13,
      dateSize: 13,
      dateItalic: true,
      headerLeftRatio: 43,
      paperSize: "A4",
      orientation: "portrait",
      marginTop: 20,
      marginBottom: 20,
      marginLeft: 30,
      marginRight: 20,
      gutterMm: 0,
      gutterPos: "left",
      headerDistMm: 10,
      footerDistMm: 10,
      mirrorMargins: false,
      fontName: "Times New Roman",
      bodySize: 14,
      indentCm: 1.27,
      lineSpacing: 1.15,
      spaceBeforeAfter: 6,
      docTypeTitleSize: 16,
      abstractSize: 14,
      recipientsTitleSize: 13,
      recipientsTitleBold: true,
      recipientsTitleItalic: false,
      recipientsItemSize: 11,
      signerTitleSize: 14,
      signerNameSize: 14,
      signatureBlankLines: 4
    },
    congdoan: {
      id: "congdoan",
      name: "Công đoàn Việt Nam (QĐ 933/QĐ-TLĐ)",
      shortName: "Công đoàn (933)",
      baseType: "congdoan",
      regulation: "Quyết định số 933/QĐ-TLĐ về thể thức văn bản Công đoàn Việt Nam",
      mottoTop: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
      mottoTopSize: 12,
      mottoTopBold: true,
      mottoTopItalic: false,
      mottoTopUnderline: false,
      showMottoSub: true,
      mottoSub: "Độc lập - Tự do - Hạnh phúc",
      mottoSubSize: 13,
      mottoSubBold: true,
      mottoSubItalic: false,
      mottoRuleStyle: "line",
      parentSize: 12,
      parentBold: false,
      parentItalic: false,
      parentUpper: true,
      agencySize: 12,
      agencyBold: true,
      agencyItalic: false,
      agencyUpper: true,
      separatorType: "line",
      soHasColon: true,
      soSize: 13,
      dateSize: 13,
      dateItalic: true,
      headerLeftRatio: 41.5,
      paperSize: "A4",
      orientation: "portrait",
      marginTop: 20,
      marginBottom: 20,
      marginLeft: 30,
      marginRight: 15,
      gutterMm: 0,
      gutterPos: "left",
      headerDistMm: 10,
      footerDistMm: 10,
      mirrorMargins: false,
      fontName: "Times New Roman",
      bodySize: 13,
      indentCm: 1.27,
      lineSpacing: 1.15,
      spaceBeforeAfter: 6,
      docTypeTitleSize: 14,
      abstractSize: 13,
      recipientsTitleSize: 12,
      recipientsTitleBold: true,
      recipientsTitleItalic: true,
      recipientsItemSize: 11,
      signerTitleSize: 13,
      signerNameSize: 13,
      signatureBlankLines: 4
    }
  };

  function getAllStandards() {
    let saved = {};
    try {
      const parsed = JSON.parse(localStorage.getItem(STANDARDS_STORAGE_KEY) || "{}");
      if (parsed && typeof parsed === "object") saved = parsed;
    } catch (_e) {}
    const merged = {};
    Object.keys(DEFAULT_STANDARDS).forEach((k) => {
      merged[k] = { ...DEFAULT_STANDARDS[k], ...(saved[k] || {}), id: k };
    });
    Object.keys(saved).forEach((k) => {
      if (!merged[k] && saved[k] && typeof saved[k] === "object") {
        merged[k] = { ...DEFAULT_STANDARDS.pcdt, ...saved[k], id: k };
      }
    });
    return merged;
  }

  function getStandardConfig(profileId) {
    const id = profileId || getActiveProfileId();
    const all = getAllStandards();
    return all[id] || all.pcdt;
  }

  function saveStandardConfig(profileId, cfg) {
    const all = getAllStandards();
    const id = profileId || (cfg && cfg.id) || "pcdt";
    const base = all[id] || DEFAULT_STANDARDS[cfg?.baseType || "pcdt"] || DEFAULT_STANDARDS.pcdt;
    all[id] = { ...base, ...cfg, id };
    localStorage.setItem(STANDARDS_STORAGE_KEY, JSON.stringify(all));
    // Đăng ký vào PROFILES nếu là quy chuẩn tùy chỉnh mới
    if (!PROFILES[id]) {
      PROFILES[id] = {
        id,
        name: all[id].name,
        shortName: all[id].shortName || all[id].name.slice(0, 18),
        regulation: all[id].regulation,
        mottoTop: all[id].mottoTop,
        mottoSub: all[id].showMottoSub ? all[id].mottoSub : "",
        hasStarSeparator: all[id].separatorType === "*",
        levels: [{ id: "company", label: all[id].name }],
        defaultInfo: { ...PROFILES[all[id].baseType || "pcdt"].defaultInfo }
      };
    }
    return all[id];
  }

  function resetStandardConfig(profileId) {
    const all = getAllStandards();
    if (DEFAULT_STANDARDS[profileId]) {
      all[profileId] = { ...DEFAULT_STANDARDS[profileId] };
      localStorage.setItem(STANDARDS_STORAGE_KEY, JSON.stringify(all));
      return all[profileId];
    }
    return all[profileId] || DEFAULT_STANDARDS.pcdt;
  }

  function deleteCustomStandard(profileId) {
    if (DEFAULT_STANDARDS[profileId]) return false;
    const all = getAllStandards();
    delete all[profileId];
    localStorage.setItem(STANDARDS_STORAGE_KEY, JSON.stringify(all));
    delete PROFILES[profileId];
    return true;
  }

  // --- Quản lý Ký hiệu Mật & Khẩn cấp ---
  const DEFAULT_URGENCY_MARKS = [
    { id: "urg_khan", label: "KHẨN", color: "#DC2626", note: "Độ khẩn mức 1 (NĐ 30)" },
    { id: "urg_tkhan", label: "THƯỢNG KHẨN", color: "#DC2626", note: "Độ khẩn mức 2 (NĐ 30)" },
    { id: "urg_htoc", label: "HỎA TỐC", color: "#DC2626", note: "Độ khẩn cao nhất (NĐ 30)" },
    { id: "urg_mat", label: "MẬT", color: "#B91C1C", note: "Độ mật mức 1" },
    { id: "urg_tmat", label: "TỐI MẬT", color: "#B91C1C", note: "Độ mật mức 2" },
    { id: "urg_ttmat", label: "TUYỆT MẬT", color: "#991B1B", note: "Độ mật cao nhất" }
  ];

  function getUrgencyMarks() {
    try {
      const saved = JSON.parse(localStorage.getItem(URGENCY_MARKS_KEY) || "null");
      if (Array.isArray(saved) && saved.length > 0) return saved;
    } catch (_e) {}
    return DEFAULT_URGENCY_MARKS.map((m) => ({ ...m }));
  }

  function saveUrgencyMarks(list) {
    localStorage.setItem(URGENCY_MARKS_KEY, JSON.stringify(list && list.length ? list : DEFAULT_URGENCY_MARKS));
  }

  // Cập nhật export/import bundle gồm luôn standardsConfig & urgencyMarks
  const _baseExport = exportTemplateConfigBundle;
  function exportFullStudioBundle() {
    return {
      ..._baseExport(),
      schema: "pcdt-template-config-v2.4",
      standardsConfig: getAllStandards(),
      urgencyMarks: getUrgencyMarks()
    };
  }

  function importFullStudioBundle(rawObj) {
    if (!rawObj || typeof rawObj !== "object" || !/^pcdt-template-config-v2\./.test(rawObj.schema || "")) {
      throw new Error("Tệp JSON không đúng định dạng cấu hình PC Đồng Tháp v2.x.");
    }
    const compat = { ...rawObj, schema: "pcdt-template-config-v2.2" };
    importTemplateConfigBundle(compat);
    if (rawObj.standardsConfig && typeof rawObj.standardsConfig === "object") {
      localStorage.setItem(STANDARDS_STORAGE_KEY, JSON.stringify(rawObj.standardsConfig));
    }
    if (Array.isArray(rawObj.urgencyMarks) && rawObj.urgencyMarks.length > 0) {
      saveUrgencyMarks(rawObj.urgencyMarks);
    }
    return true;
  }

  const SAVED_ROLE_TITLES_KEY = "pcdt_saved_role_titles_v1";
  const SAVED_TEAM_LABELS_KEY = "pcdt_saved_team_labels_v1";
  const DEFAULT_TEAM_SIGN_LABELS = [
    "TỔ TRƯỞNG / TP. QLĐT",
    "TP. QLĐT",
    "TP. KỸ THUẬT",
    "PTP. KTTTPC",
    "KẾ TOÁN TRƯỞNG",
    "CV VĂN PHÒNG",
    "THIẾT LẬP",
    "CHÁNH VĂN PHÒNG",
    "TP. TCKT",
    "TP. TCNS",
    "TP. KHVT",
    "TP. KINH DOANH",
    "TP. AN TOÀN",
    "TP. ĐIỀU ĐỘ",
    "TRƯỞNG BAN QLDA"
  ];

  function parseTeamGhiChu(rawNote, teamName = "") {
    const str = String(rawNote || "").trim();
    const parts = str.split("|");
    let deptSlug = "";
    let layout = "";
    let showHeading = null;
    let headingText = "";
    const noteParts = [];
    parts.forEach((p) => {
      const t = p.trim();
      if (!t) return;
      const mDept = t.match(/^dept:([a-z0-9_]+)$/i);
      const mLay = t.match(/^layout:(grid2|split2)$/i);
      const mShow = t.match(/^showHead:(0|1)$/i);
      const mHead = t.match(/^headText:(.+)$/i);
      if (mDept && !deptSlug) deptSlug = mDept[1].toLowerCase();
      else if (mLay) layout = mLay[1].toLowerCase();
      else if (mShow) showHeading = mShow[1] === "1";
      else if (mHead) headingText = mHead[1].trim();
      else noteParts.push(t);
    });
    const isChuyenGia = /chuyên\s+gia/i.test(String(teamName || ""));
    const finalLayout = layout || (isChuyenGia ? "split2" : "grid2");
    const finalShowHead = showHeading !== null ? showHeading : finalLayout === "grid2";
    return {
      deptSlug,
      layout: finalLayout,
      showHeading: finalShowHead,
      headingText: headingText || (teamName ? `${String(teamName).toUpperCase()}./.` : ""),
      note: noteParts.join(" | ")
    };
  }

  function buildTeamGhiChu(opts = {}) {
    const parts = [];
    if (opts.deptSlug) parts.push(`dept:${String(opts.deptSlug).trim().toLowerCase()}`);
    if (opts.layout === "grid2" || opts.layout === "split2") parts.push(`layout:${opts.layout}`);
    if (typeof opts.showHeading === "boolean") parts.push(`showHead:${opts.showHeading ? "1" : "0"}`);
    if (opts.headingText && String(opts.headingText).trim()) {
      parts.push(`headText:${String(opts.headingText).replace(/\|/g, "/").trim()}`);
    }
    if (opts.note && String(opts.note).trim()) {
      parts.push(String(opts.note).replace(/\|/g, "-").trim());
    }
    return parts.join("|");
  }

  function getCompanyTeams() {
    const csvTeams = (PCDT.CATALOG_UNITS || []).filter((u) => u.khoi === "pcdt" && u.cap === "team");
    if (csvTeams.length > 0) {
      return csvTeams.map((u) => {
        const parsed = parseTeamGhiChu(u.ghi_chu, u.don_vi_ban_hanh);
        return {
          id: u.ma_don_vi,
          name: u.don_vi_ban_hanh,
          code: u.ky_hieu_cong_van || "ĐT",
          deptSlug: parsed.deptSlug,
          layout: parsed.layout,
          showHeading: parsed.showHeading,
          headingText: parsed.headingText,
          note: parsed.note,
          parentAgency: u.co_quan_cap_tren || "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP"
        };
      });
    }
    return [
      { id: "team_thamdinh", name: "TỔ THẨM ĐỊNH", code: "ĐT", deptSlug: "dt", layout: "grid2", showHeading: true, headingText: "TỔ THẨM ĐỊNH./.", note: "", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP" },
      { id: "team_chuyengia", name: "TỔ CHUYÊN GIA", code: "ĐT", deptSlug: "dt", layout: "split2", showHeading: false, headingText: "TỔ CHUYÊN GIA./.", note: "", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP" }
    ];
  }

  function getTeamMemberSortRank(teamRoleStr) {
    const t = normSignerCmp(teamRoleStr);
    if (t.includes("tổ trưởng") || t.includes("chủ tịch")) return 0;
    if (t.includes("tổ phó") || t.includes("phó chủ tịch")) return 1;
    if (t.includes("thành viên") || t.includes("ủy viên")) return 2;
    if (t.includes("thư ký")) return 3;
    return 4;
  }

  function parseTeamMemberMeta(noteStr) {
    const str = String(noteStr || "").trim();
    const res = { srcDept: "", srcRole: "", order: null, honorific: "Ông" };
    str.split("|").forEach((part) => {
      const p = part.trim();
      if (/^srcDept:/i.test(p)) res.srcDept = p.slice(8).trim().toLowerCase();
      else if (/^srcRole:/i.test(p)) res.srcRole = p.slice(8).trim();
      else if (/^ord:/i.test(p)) {
        const n = Number(p.slice(4).trim());
        if (Number.isFinite(n)) res.order = n;
      } else if (/^sal:/i.test(p)) {
        const s = p.slice(4).trim();
        if (s) res.honorific = s;
      }
    });
    return res;
  }

  function buildTeamMemberMeta(meta = {}) {
    const parts = [];
    if (meta.srcDept) parts.push(`srcDept:${String(meta.srcDept).trim().toLowerCase()}`);
    if (meta.srcRole) parts.push(`srcRole:${String(meta.srcRole).replace(/\|/g, "/").trim()}`);
    if (Number.isFinite(Number(meta.order))) parts.push(`ord:${Number(meta.order)}`);
    if (meta.honorific) parts.push(`sal:${String(meta.honorific).trim()}`);
    return parts.join("|");
  }

  function getTeamSigners(teamId) {
    const clean = String(teamId || "").trim().toLowerCase();
    if (!clean) return [];
    const list = getSignersDirectory()
      .filter((s) => s.group === "team" && s.deptCode === clean)
      .map((s, idx) => ({ item: s, idx, meta: parseTeamMemberMeta(s.note) }));

    const hasExplicitOrder = list.some((x) => x.meta.order !== null);
    list.sort((a, b) => {
      if (hasExplicitOrder) {
        const oa = a.meta.order !== null ? a.meta.order : 999 + a.idx;
        const ob = b.meta.order !== null ? b.meta.order : 999 + b.idx;
        if (oa !== ob) return oa - ob;
      }
      const ra = getTeamMemberSortRank(a.item.approvalTitle);
      const rb = getTeamMemberSortRank(b.item.approvalTitle);
      return ra !== rb ? ra - rb : a.idx - b.idx;
    });
    return list.map((x) => x.item);
  }

  function isKttSigner(s) {
    if (!s) return false;
    if (String(s.khoi || "").toLowerCase() === "ktt") return true;
    const txt = normSignerCmp(`${s.approvalTitle || ""} ${s.title || ""}`);
    return txt.includes("kế toán trưởng");
  }

  function getSignersByOrgGroup(orgGroup, unitSlug = "") {
    const grp = String(orgGroup || "bgd").toLowerCase();
    const uSlug = String(unitSlug || "").trim().toLowerCase();
    return getSignersDirectory().filter((s) => {
      if (s.group === "team") return false;
      if (grp === "bgd") return s.group === "approver" && s.khoi === "pcdt" && !isKttSigner(s);
      if (grp === "ktt") return isKttSigner(s);
      if (grp === "dang") return s.khoi === "dang";
      if (grp === "congdoan") return s.khoi === "congdoan";
      if (grp === "doan") return s.khoi === "doan";
      if (grp === "unit") {
        if (s.group !== "dept") return false;
        return !uSlug || String(s.deptCode || "").toLowerCase() === uSlug;
      }
      return true;
    });
  }

  function getTeamMemberSourceOptions() {
    return [
      { slug: "ktt", code: "KTT", name: "KẾ TOÁN TRƯỞNG", cap: "ktt" },
      ...getAllSubordinateUnitsForDirectory()
    ];
  }

  function getAllSubordinateUnitsForDirectory() {
    const seen = new Set();
    const result = [];
    // 1. Các Phòng/Ban & Đơn vị trực thuộc trong CATALOG_UNITS (ưu tiên CSV)
    (PCDT.CATALOG_UNITS || []).forEach((u) => {
      if (u.khoi !== "pcdt" || (u.cap !== "dept" && u.cap !== "unit")) return;
      const slug = String(u.ma_don_vi || "").replace(/^dept_/i, "").toLowerCase();
      if (!slug || seen.has(slug)) return;
      seen.add(slug);
      result.push({
        slug,
        code: u.ky_hieu_cong_van || slug.toUpperCase(),
        name: u.don_vi_ban_hanh || slug.toUpperCase(),
        cap: u.cap
      });
    });
    // 2. Fallback từ PCDT_DEPARTMENTS & PCDT_SUB_UNITS nếu chưa có trong CSV
    (PCDT_DEPARTMENTS || []).forEach((d) => {
      if (!seen.has(d.id)) {
        seen.add(d.id);
        result.push({ slug: d.id, code: d.code, name: d.upper || d.name.toUpperCase(), cap: "dept" });
      }
    });
    (PCDT_SUB_UNITS || []).forEach((u) => {
      if (!seen.has(u.id)) {
        seen.add(u.id);
        result.push({ slug: u.id, code: u.code, name: u.upper || u.label.toUpperCase(), cap: "unit" });
      }
    });
    return result;
  }

  /**
   * Tự động suy diễn chức vụ ký ban hành (tự thêm KT. / TM. khi phù hợp) từ chức danh người dùng tự nhập
   * orgGroup: "bgd" | "dang" | "congdoan" | "doan" | "unit"
   */
  function inferIssuingTitleFromRole(orgGroup, rawRoleTitle) {
    const clean = String(rawRoleTitle || "").trim();
    if (!clean) return "";
    // Nếu người dùng đã tự ghi rõ KT. / TM. / T/M hoặc tự xuống dòng bằng | -> giữ nguyên ý đồ
    if (/^(KT\.|TM\.|T\/M|TL\.|TUQ\.)/i.test(clean) || clean.includes("|") || clean.includes("\n")) {
      return clean.replace(/\s*\|\s*/g, "\n").toUpperCase();
    }
    const low = normSignerCmp(clean);
    const grp = String(orgGroup || "bgd").toLowerCase();

    if (grp === "bgd") {
      if (low.includes("phó giám đốc")) return `KT. GIÁM ĐỐC\n${clean.toUpperCase()}`;
      return clean.toUpperCase();
    }
    if (grp === "ktt") {
      if (low.includes("phó")) return `KT. KẾ TOÁN TRƯỞNG\n${clean.toUpperCase()}`;
      return clean.toUpperCase();
    }
    if (grp === "dang") {
      if (low.includes("phó bí thư")) return "T/M ĐẢNG ỦY\nPHÓ BÍ THƯ";
      if (low.includes("bí thư")) return "T/M ĐẢNG ỦY\nBÍ THƯ";
      return clean.toUpperCase();
    }
    if (grp === "congdoan") {
      if (low.includes("phó chủ tịch")) return "TM. BAN CHẤP HÀNH\nKT. CHỦ TỊCH\nPHÓ CHỦ TỊCH";
      if (low.includes("chủ tịch")) return "TM. BAN CHẤP HÀNH\nCHỦ TỊCH";
      return clean.toUpperCase();
    }
    if (grp === "doan") {
      if (low.includes("phó bí thư")) return "TM. BCH ĐOÀN CÔNG TY\nPHÓ BÍ THƯ";
      if (low.includes("bí thư")) return "TM. BCH ĐOÀN CÔNG TY\nBÍ THƯ";
      return clean.toUpperCase();
    }
    // Nhóm Đơn vị trực thuộc (Phòng / Ban / Điện lực / Xí nghiệp)
    if (low.includes("phó chánh văn phòng")) return "KT. CHÁNH VĂN PHÒNG\nPHÓ CHÁNH VĂN PHÒNG";
    if (low.includes("phó trưởng ban")) return "KT. TRƯỞNG BAN\nPHÓ TRƯỞNG BAN";
    if (low.includes("phó trưởng phòng")) return "KT. TRƯỞNG PHÒNG\nPHÓ TRƯỞNG PHÒNG";
    if (low.includes("phó trưởng điện lực")) return "KT. TRƯỞNG ĐIỆN LỰC\nPHÓ TRƯỞNG ĐIỆN LỰC";
    if (low.includes("phó giám đốc")) return "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC";
    return clean.toUpperCase();
  }

  /**
   * Tạo đề mục chức danh gắn tên Phòng/Ban khi thành viên Tổ Thẩm định / Tổ Chuyên gia ký trên Word
   * VD: ("Trưởng phòng", "PHÒNG QUẢN LÝ ĐẦU TƯ") -> "TRƯỞNG PHÒNG QUẢN LÝ ĐẦU TƯ"
   *     ("Trưởng phòng Kỹ thuật", "PHÒNG KỸ THUẬT") -> "TRƯỞNG PHÒNG KỸ THUẬT"
   */
  function buildDeptQualifiedTitle(deptRoleStr, unitName, unitCode = "") {
    const cleanRole = String(deptRoleStr || "").trim();
    const cleanUnit = String(unitName || "").trim();
    if (!cleanRole) return cleanUnit.toUpperCase();
    const roleLow = normSignerCmp(cleanRole);
    const unitUp = cleanUnit.toUpperCase();
    const unitShort = unitUp.replace(/^PHÒNG\s+/i, "").replace(/^BAN\s+/i, "").trim();

    if (
      roleLow.includes("văn phòng") ||
      (unitShort && normSignerCmp(cleanRole).includes(normSignerCmp(unitShort))) ||
      (unitCode && normSignerCmp(cleanRole).includes(normSignerCmp(unitCode)))
    ) {
      return cleanRole.toUpperCase();
    }
    if (/^(phó\s+)?trưởng\s+phòng$/i.test(cleanRole) && unitShort) {
      return `${cleanRole.toUpperCase()} ${unitShort}`;
    }
    if (/^(phó\s+)?trưởng\s+ban$/i.test(cleanRole) && unitShort) {
      return `${cleanRole.toUpperCase()} ${unitShort}`;
    }
    if (unitUp) {
      return `${cleanRole.toUpperCase()} ${unitUp}`;
    }
    return cleanRole.toUpperCase();
  }

  /**
   * Tự động viết tắt ngắn gọn đề mục chữ ký cho thành viên Tổ Thẩm định / Tổ Chuyên gia (chuẩn PCĐT)
   * VD: ("Trưởng phòng", "dt", "PHÒNG QUẢN LÝ ĐẦU TƯ", "ĐT", "Tổ trưởng") -> "TỔ TRƯỞNG\nTP. QLĐT"
   *     ("Trưởng phòng", "kt", "PHÒNG KỸ THUẬT", "KT", "Thành viên") -> "TP. KỸ THUẬT"
   *     ("Phó Trưởng phòng", "ktttpc", "PHÒNG KIỂM TRA THANH TRA PHÁP CHẾ", "KTTTPC", "Thành viên") -> "PTP. KTTTPC"
   *     ("Chuyên viên", "vp", "VĂN PHÒNG", "VP", "Thành viên") -> "CV VĂN PHÒNG"
   *     ("Kế toán trưởng", "ktt", "KẾ TOÁN TRƯỞNG", "KTT", "Thành viên") -> "KẾ TOÁN TRƯỞNG"
   */
  function getShortDeptLabelForTeamSign(unitSlug, unitName, unitCode = "") {
    const slug = String(unitSlug || "").trim().toLowerCase();
    const codeUp = String(unitCode || "").trim().toUpperCase();
    const nameUp = String(unitName || "").trim().toUpperCase();
    const known = {
      ktt: "KẾ TOÁN TRƯỞNG",
      vp: "VĂN PHÒNG",
      dt: "QLĐT",
      qldt: "QLĐT",
      kt: "KỸ THUẬT",
      ktttpc: "KTTTPC",
      ktttp: "KTTTPC",
      ttbv: "KTTTPC",
      tckt: "TCKT",
      tcns: "TCNS",
      khvt: "KHVT",
      kd: "KINH DOANH",
      at: "AN TOÀN",
      dd: "ĐIỀU ĐỘ",
      khcncds: "KHCN & CĐS",
      vtcntt: "KHCN & CĐS",
      qlda: "BAN QLDA"
    };
    if (known[slug]) return known[slug];
    if (known[codeUp.toLowerCase()]) return known[codeUp.toLowerCase()];

    const stripped = nameUp.replace(/^PHÒNG\s+/i, "").replace(/^BAN\s+/i, "").trim();
    if (stripped && stripped.length <= 12) return stripped;
    if (codeUp) return codeUp;
    return stripped || nameUp;
  }

  function buildShortTeamSignTitle(deptRoleStr, unitSlug, unitName, unitCode = "", teamRoleStr = "") {
    const cleanRole = String(deptRoleStr || "").trim();
    const slug = String(unitSlug || "").trim().toLowerCase();
    const roleLow = normSignerCmp(cleanRole);
    const shortDept = getShortDeptLabelForTeamSign(slug, unitName, unitCode);
    const isTeamLead = normSignerCmp(teamRoleStr).includes("tổ trưởng");

    let base = "";
    if (slug === "ktt" || roleLow.includes("kế toán trưởng")) {
      base = roleLow.includes("phó") ? "PHÓ KẾ TOÁN TRƯỞNG" : "KẾ TOÁN TRƯỞNG";
    } else if (!cleanRole) {
      base = shortDept;
    } else if (/^phó\s+trưởng\s+phòng/i.test(cleanRole)) {
      base = `PTP. ${shortDept}`;
    } else if (/^trưởng\s+phòng/i.test(cleanRole)) {
      base = `TP. ${shortDept}`;
    } else if (/^phó\s+chánh\s+văn\s+phòng/i.test(cleanRole)) {
      base = "PHÓ CHÁNH VP";
    } else if (/^chánh\s+văn\s+phòng/i.test(cleanRole)) {
      base = "CHÁNH VĂN PHÒNG";
    } else if (/^phó\s+trưởng\s+ban/i.test(cleanRole)) {
      base = `PTB. ${shortDept.replace(/^BAN\s+/i, "")}`;
    } else if (/^trưởng\s+ban/i.test(cleanRole)) {
      base = `TRƯỞNG BAN ${shortDept.replace(/^BAN\s+/i, "")}`;
    } else if (/^chuyên\s+viên/i.test(cleanRole)) {
      base = `CV ${shortDept}`;
    } else if (/^phó\s+giám\s+đốc/i.test(cleanRole)) {
      base = `PGĐ ${shortDept}`;
    } else if (/^giám\s+đốc/i.test(cleanRole)) {
      base = `GĐ ${shortDept}`;
    } else {
      base = cleanRole.toUpperCase();
    }

    if (isTeamLead && base && !/^TỔ\s+TRƯỞNG/i.test(base)) {
      return `TỔ TRƯỞNG\n${base}`;
    }
    return base;
  }

  function rememberTeamSignLabel(labelStr) {
    const clean = String(labelStr || "").replace(/\r?\n/g, " / ").trim();
    if (!clean) return;
    try {
      const saved = JSON.parse(localStorage.getItem(SAVED_TEAM_LABELS_KEY) || "[]");
      const list = Array.isArray(saved) ? saved : [];
      if (!list.some((x) => normSignerCmp(x) === normSignerCmp(clean))) {
        list.push(clean);
        localStorage.setItem(SAVED_TEAM_LABELS_KEY, JSON.stringify(list));
      }
    } catch (_e) {}
  }

  function getSavedTeamSignLabels() {
    const seen = new Set();
    const out = [];
    const add = (lbl) => {
      const clean = String(lbl || "").replace(/\r?\n/g, " / ").trim();
      if (!clean) return;
      const k = normSignerCmp(clean);
      if (seen.has(k)) return;
      seen.add(k);
      out.push(clean);
    };
    DEFAULT_TEAM_SIGN_LABELS.forEach(add);
    getSignersDirectory().forEach((s) => {
      if (s.group === "team" && s.title) add(s.title);
    });
    try {
      const saved = JSON.parse(localStorage.getItem(SAVED_TEAM_LABELS_KEY) || "[]");
      if (Array.isArray(saved)) saved.forEach(add);
    } catch (_e) {}
    return out;
  }

  async function saveTeamSignatureConfigAndPersist(teamId, cfg = {}) {
    const cleanTeamId = String(teamId || "").trim().toLowerCase();
    if (!cleanTeamId) return { savedToDisk: false };

    // 1. Lưu kiểu bố cục + tiêu đề Tổ vào ghi_chu của CATALOG_UNITS
    const units = (PCDT.CATALOG_UNITS || []).map((u) => ({ ...u }));
    const uIdx = units.findIndex((u) => u.khoi === "pcdt" && u.cap === "team" && String(u.ma_don_vi || "").toLowerCase() === cleanTeamId);
    let savedUnits = false;
    if (uIdx >= 0) {
      const curParsed = parseTeamGhiChu(units[uIdx].ghi_chu, units[uIdx].don_vi_ban_hanh);
      units[uIdx].ghi_chu = buildTeamGhiChu({
        deptSlug: curParsed.deptSlug || "dt",
        note: curParsed.note || "",
        layout: cfg.layout || curParsed.layout,
        showHeading: typeof cfg.showHeading === "boolean" ? cfg.showHeading : curParsed.showHeading,
        headingText: cfg.headingText !== undefined ? cfg.headingText : curParsed.headingText
      });
      if (PCDT.persistCatalogUnits) {
        const uRes = await PCDT.persistCatalogUnits(units);
        savedUnits = Boolean(uRes && uRes.savedToDisk);
      } else {
        PCDT.CATALOG_UNITS = units;
      }
    }

    // 2. Lưu đúng thứ tự thành viên + đề mục in + danh xưng Ông/Bà vào danh-ba-nguoi-ky.csv
    let savedSigners = false;
    if (Array.isArray(cfg.members)) {
      const others = getSignersDirectory().filter((s) => !(s.group === "team" && String(s.deptCode || "").toLowerCase() === cleanTeamId));
      const newTeamRows = cfg.members.map((m, idx) => {
        const wordTitle = String(m.wordTitle || m.title || "").replace(/\s*\/\s*/g, "\n").trim();
        const teamRole = String(m.teamRole || "Thành viên").trim();
        const name = String(m.name || "").trim();
        if (wordTitle) rememberTeamSignLabel(wordTitle);
        return {
          id: m.id || ("tm_" + Date.now().toString(36) + "_" + idx),
          group: "team",
          khoi: "pcdt",
          deptCode: cleanTeamId,
          title: wordTitle || "THÀNH VIÊN",
          approvalTitle: teamRole,
          name,
          note: buildTeamMemberMeta({
            srcDept: m.deptSlug || m.srcDept || "",
            srcRole: m.deptRole || m.srcRole || "",
            order: idx,
            honorific: m.honorific || "Ông"
          }),
          label: `${wordTitle.replace(/\r?\n/g, " / ")}${name ? " — " + name : ""}`
        };
      });
      const sRes = await persistSignersDirectory([...others, ...newTeamRows]);
      savedSigners = Boolean(sRes && sRes.savedToDisk);
    }

    return { savedToDisk: savedUnits || savedSigners };
  }

  function rememberSignerTitle(titleStr) {
    const clean = String(titleStr || "").trim();
    if (!clean) return;
    try {
      const saved = JSON.parse(localStorage.getItem(SAVED_ROLE_TITLES_KEY) || "[]");
      const list = Array.isArray(saved) ? saved : [];
      if (!list.some((x) => normSignerCmp(x) === normSignerCmp(clean))) {
        list.push(clean);
        localStorage.setItem(SAVED_ROLE_TITLES_KEY, JSON.stringify(list));
      }
    } catch (_e) {}
  }

  function getSavedSignerTitles(orgGroup = "") {
    const seen = new Set();
    const out = [];
    const add = (t) => {
      const clean = String(t || "").trim();
      if (!clean) return;
      const k = normSignerCmp(clean);
      if (seen.has(k)) return;
      seen.add(k);
      out.push(clean);
    };
    const grp = String(orgGroup || "").toLowerCase();
    getSignersDirectory().forEach((s) => {
      if (s.group === "team") return;
      if (grp === "bgd" && !(s.group === "approver" && s.khoi === "pcdt" && !isKttSigner(s))) return;
      if (grp === "ktt" && !isKttSigner(s)) return;
      if (grp === "dang" && s.khoi !== "dang") return;
      if (grp === "congdoan" && s.khoi !== "congdoan") return;
      if (grp === "doan" && s.khoi !== "doan") return;
      if (grp === "unit" && s.group !== "dept") return;
      add(s.approvalTitle);
    });
    try {
      const saved = JSON.parse(localStorage.getItem(SAVED_ROLE_TITLES_KEY) || "[]");
      if (Array.isArray(saved)) saved.forEach(add);
    } catch (_e) {}
    return out;
  }

  function normSignerCmp(str) {
    return String(str || "")
      .normalize("NFC")
      .replace(/uỷ/g, "ủy")
      .replace(/Uỷ/g, "Ủy")
      .replace(/\s+/g, " ")
      .trim()
      .toLowerCase();
  }

  function isDeputyTitleText(titleStr, approvalStr) {
    const t = normSignerCmp(`${titleStr || ""} ${approvalStr || ""}`);
    return t.includes("phó") || t.includes("kt.");
  }

  /**
   * Danh mục Chức danh chuẩn thống nhất (chỉ cần chọn Chức danh & nhập Họ tên):
   * Tự động ánh xạ giữa Chức danh phê duyệt (VD: Phó Giám đốc) và Chức vụ ký ban hành (VD: KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC)
   */
  function getSignerRoleCatalog() {
    const roles = [
      { key: "gd", label: "Giám đốc", group: "approver", khoi: "pcdt", deptCode: "", approvalTitle: "Giám đốc", issuingTitle: "GIÁM ĐỐC", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "pgd", label: "Phó Giám đốc", group: "approver", khoi: "pcdt", deptCode: "", approvalTitle: "Phó Giám đốc", issuingTitle: "KT. GIÁM ĐỐC\nPHÓ GIÁM ĐỐC", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "ktt", label: "Kế toán trưởng", group: "approver", khoi: "ktt", deptCode: "", approvalTitle: "Kế toán trưởng", issuingTitle: "KẾ TOÁN TRƯỞNG", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "dang_bt", label: "Bí thư Đảng ủy", group: "approver", khoi: "dang", deptCode: "", approvalTitle: "Bí thư Đảng ủy", issuingTitle: "T/M ĐẢNG ỦY\nBÍ THƯ", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "dang_pbt", label: "Phó Bí thư Đảng ủy", group: "approver", khoi: "dang", deptCode: "", approvalTitle: "Phó Bí thư Đảng ủy", issuingTitle: "T/M ĐẢNG ỦY\nPHÓ BÍ THƯ", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "cd_ct", label: "Chủ tịch Công đoàn", group: "approver", khoi: "congdoan", deptCode: "", approvalTitle: "Chủ tịch Công đoàn", issuingTitle: "TM. BAN CHẤP HÀNH\nCHỦ TỊCH", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "cd_pct", label: "Phó Chủ tịch Công đoàn", group: "approver", khoi: "congdoan", deptCode: "", approvalTitle: "Phó Chủ tịch Công đoàn", issuingTitle: "TM. BAN CHẤP HÀNH\nKT. CHỦ TỊCH\nPHÓ CHỦ TỊCH", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "doan_bt", label: "Bí thư Đoàn Thanh niên", group: "approver", khoi: "doan", deptCode: "", approvalTitle: "Bí thư Đoàn Thanh niên", issuingTitle: "TM. BCH ĐOÀN CÔNG TY\nBÍ THƯ", category: "Ban Lãnh đạo & Đoàn thể" },
      { key: "doan_pbt", label: "Phó Bí thư Đoàn Thanh niên", group: "approver", khoi: "doan", deptCode: "", approvalTitle: "Phó Bí thư Đoàn Thanh niên", issuingTitle: "TM. BCH ĐOÀN CÔNG TY\nPHÓ BÍ THƯ", category: "Ban Lãnh đạo & Đoàn thể" }
    ];

    (PCDT_DEPARTMENTS || []).forEach((d) => {
      const slug = d.id;
      if (slug === "vp") {
        roles.push(
          { key: "dept_vp_tp", label: "Chánh Văn phòng", group: "dept", khoi: "pcdt", deptCode: "vp", approvalTitle: "Chánh Văn phòng", issuingTitle: "CHÁNH VĂN PHÒNG", category: "Lãnh đạo Phòng / Ban" },
          { key: "dept_vp_pp", label: "Phó Chánh Văn phòng", group: "dept", khoi: "pcdt", deptCode: "vp", approvalTitle: "Phó Chánh Văn phòng", issuingTitle: "KT. CHÁNH VĂN PHÒNG\nPHÓ CHÁNH VĂN PHÒNG", category: "Lãnh đạo Phòng / Ban" }
        );
      } else if (slug === "qlda") {
        roles.push(
          { key: "dept_qlda_tp", label: "Trưởng Ban Quản lý dự án", group: "dept", khoi: "pcdt", deptCode: "qlda", approvalTitle: "Trưởng Ban Quản lý dự án", issuingTitle: "TRƯỞNG BAN", category: "Lãnh đạo Phòng / Ban" },
          { key: "dept_qlda_pp", label: "Phó Trưởng Ban Quản lý dự án", group: "dept", khoi: "pcdt", deptCode: "qlda", approvalTitle: "Phó Trưởng Ban Quản lý dự án", issuingTitle: "KT. TRƯỞNG BAN\nPHÓ TRƯỞNG BAN", category: "Lãnh đạo Phòng / Ban" }
        );
      } else {
        const shortName = String(d.name || "").replace(/^Phòng\s+/i, "").trim();
        roles.push(
          { key: `dept_${slug}_tp`, label: `Trưởng phòng ${shortName}`, group: "dept", khoi: "pcdt", deptCode: slug, approvalTitle: `Trưởng phòng ${shortName}`, issuingTitle: "TRƯỞNG PHÒNG", category: "Lãnh đạo Phòng / Ban" },
          { key: `dept_${slug}_pp`, label: `Phó Trưởng phòng ${shortName}`, group: "dept", khoi: "pcdt", deptCode: slug, approvalTitle: `Phó Trưởng phòng ${shortName}`, issuingTitle: "KT. TRƯỞNG PHÒNG\nPHÓ TRƯỞNG PHÒNG", category: "Lãnh đạo Phòng / Ban" }
        );
      }
    });

    // Thành viên các Tổ trực thuộc Công ty (Tổ Thẩm định, Tổ Chuyên gia, ...)
    getCompanyTeams().forEach((tm) => {
      const tid = String(tm.id || "").trim().toLowerCase();
      const tname = String(tm.name || tid).trim();
      roles.push(
        { key: `${tid}_tt`, label: `Tổ trưởng ${tname}`, group: "team", khoi: "pcdt", deptCode: tid, approvalTitle: `Tổ trưởng ${tname}`, issuingTitle: "TỔ TRƯỞNG", category: "Thành viên các Tổ trực thuộc" },
        { key: `${tid}_tp`, label: `Tổ phó ${tname}`, group: "team", khoi: "pcdt", deptCode: tid, approvalTitle: `Tổ phó ${tname}`, issuingTitle: "KT. TỔ TRƯỞNG\nTỔ PHÓ", category: "Thành viên các Tổ trực thuộc" },
        { key: `${tid}_tv`, label: `Thành viên ${tname}`, group: "team", khoi: "pcdt", deptCode: tid, approvalTitle: `Thành viên ${tname}`, issuingTitle: "THÀNH VIÊN", category: "Thành viên các Tổ trực thuộc" },
        { key: `${tid}_tk`, label: `Thư ký ${tname}`, group: "team", khoi: "pcdt", deptCode: tid, approvalTitle: `Thư ký ${tname}`, issuingTitle: "THƯ KÝ", category: "Thành viên các Tổ trực thuộc" }
      );
    });
    return roles;
  }

  function findSignerRoleSpec(roleOrSigner) {
    const catalog = getSignerRoleCatalog();
    if (!roleOrSigner) return catalog[0];
    if (typeof roleOrSigner === "string") {
      const k = normSignerCmp(roleOrSigner);
      return (
        catalog.find((r) => normSignerCmp(r.key) === k || normSignerCmp(r.approvalTitle) === k || normSignerCmp(r.label) === k) ||
        null
      );
    }
    const dc = String(roleOrSigner.deptCode || "").trim().toLowerCase();
    if (dc) {
      const appK = normSignerCmp(roleOrSigner.approvalTitle || roleOrSigner.label || "");
      const exactTeamOrDept = catalog.find((r) => r.deptCode === dc && normSignerCmp(r.approvalTitle) === appK);
      if (exactTeamOrDept) return exactTeamOrDept;
      const dep = isDeputyTitleText(roleOrSigner.title, roleOrSigner.approvalTitle);
      const found = catalog.find((r) => r.deptCode === dc && isDeputyTitleText(r.issuingTitle, r.approvalTitle) === dep);
      if (found) return found;
    }
    const appK = normSignerCmp(roleOrSigner.approvalTitle || roleOrSigner.label || "");
    return catalog.find((r) => normSignerCmp(r.approvalTitle) === appK) || null;
  }

  /**
   * Tự động bổ sung tên người ký vừa nhập tay vào Danh bạ người ký (config/danh-ba-nguoi-ky.csv):
   * - Nếu chức danh/phòng đó đang có dòng trống tên -> điền tên vào dòng đó.
   * - Nếu đã có người khác giữ chức danh đó -> thêm 1 dòng mới (không xóa người cũ).
   * - Nếu đã tồn tại đúng cặp (chức danh, họ tên) -> bỏ qua không tạo trùng.
   */
  async function upsertSignerToDirectoryAndPersist(entry) {
    const cleanName = String((entry && entry.name) || "").trim();
    if (!cleanName) return { changed: false, savedToDisk: false };

    const spec = findSignerRoleSpec(entry);
    const group = (entry && entry.group) || (spec && spec.group) || (entry && entry.deptCode ? "dept" : "approver");
    const khoi = (entry && entry.khoi) || (spec && spec.khoi) || "pcdt";
    const deptCode = String((entry && entry.deptCode) || (spec && spec.deptCode) || "").trim().toLowerCase();
    const title = String((entry && entry.title) || (spec && spec.issuingTitle) || "GIÁM ĐỐC").trim();
    const approvalTitle = String((entry && entry.approvalTitle) || (spec && spec.approvalTitle) || title.replace(/\n/g, " / ")).trim();
    const wantDeputy = isDeputyTitleText(title, approvalTitle);

    const list = getSignersDirectory().map((s) => ({ ...s }));
    const sameRole = (s) => {
      const sdc = String(s.deptCode || "").trim().toLowerCase();
      if (group === "team") {
        return sdc === deptCode && normSignerCmp(s.approvalTitle) === normSignerCmp(approvalTitle);
      }
      if (deptCode) {
        return sdc === deptCode && s.group !== "team" && isDeputyTitleText(s.title, s.approvalTitle) === wantDeputy;
      }
      return !sdc && normSignerCmp(s.approvalTitle) === normSignerCmp(approvalTitle);
    };

    if (list.some((s) => sameRole(s) && normSignerCmp(s.name) === normSignerCmp(cleanName))) {
      return { changed: false, savedToDisk: false };
    }

    const singleTitle = title.replace(/\r?\n/g, " / ");
    const label = `${singleTitle} — ${cleanName}`;
    const emptyIdx = list.findIndex((s) => sameRole(s) && !String(s.name || "").trim());

    if (emptyIdx >= 0) {
      list[emptyIdx] = { ...list[emptyIdx], name: cleanName, label };
    } else {
      list.push({
        id: "sig_" + Date.now().toString(36) + "_" + Math.random().toString(36).slice(2, 5),
        group,
        khoi,
        deptCode,
        title,
        approvalTitle,
        name: cleanName,
        note: (entry && entry.note) ? String(entry.note).trim() : "Tự lưu khi soạn văn bản",
        label
      });
    }

    const res = await persistSignersDirectory(list);
    return { changed: true, savedToDisk: Boolean(res && res.savedToDisk) };
  }

  PCDT.getCompanyTeams = getCompanyTeams;
  PCDT.parseTeamGhiChu = parseTeamGhiChu;
  PCDT.buildTeamGhiChu = buildTeamGhiChu;
  PCDT.getTeamSigners = getTeamSigners;
  PCDT.getTeamMemberSortRank = getTeamMemberSortRank;
  PCDT.parseTeamMemberMeta = parseTeamMemberMeta;
  PCDT.buildTeamMemberMeta = buildTeamMemberMeta;
  PCDT.isKttSigner = isKttSigner;
  PCDT.getSignersByOrgGroup = getSignersByOrgGroup;
  PCDT.getTeamMemberSourceOptions = getTeamMemberSourceOptions;
  PCDT.getAllSubordinateUnitsForDirectory = getAllSubordinateUnitsForDirectory;
  PCDT.inferIssuingTitleFromRole = inferIssuingTitleFromRole;
  PCDT.buildDeptQualifiedTitle = buildDeptQualifiedTitle;
  PCDT.buildShortTeamSignTitle = buildShortTeamSignTitle;
  PCDT.rememberTeamSignLabel = rememberTeamSignLabel;
  PCDT.getSavedTeamSignLabels = getSavedTeamSignLabels;
  PCDT.saveTeamSignatureConfigAndPersist = saveTeamSignatureConfigAndPersist;
  PCDT.rememberSignerTitle = rememberSignerTitle;
  PCDT.getSavedSignerTitles = getSavedSignerTitles;
  PCDT.getSignerRoleCatalog = getSignerRoleCatalog;
  PCDT.findSignerRoleSpec = findSignerRoleSpec;
  PCDT.upsertSignerToDirectoryAndPersist = upsertSignerToDirectoryAndPersist;
  PCDT.getUserDeptProfile = getUserDeptProfile;
  PCDT.saveUserDeptProfile = saveUserDeptProfile;
  PCDT.buildSuggestedRecipientsForUnit = buildSuggestedRecipientsForUnit;
  PCDT.findMatchingUnitIdForLevel = findMatchingUnitIdForLevel;
  PCDT.applyUserDeptDefaultsForSession = applyUserDeptDefaultsForSession;
  PCDT.getUserDeptSummaryText = getUserDeptSummaryText;
  PCDT.DEFAULT_STANDARDS = DEFAULT_STANDARDS;
  PCDT.DEFAULT_URGENCY_MARKS = DEFAULT_URGENCY_MARKS;
  PCDT.getAllStandards = getAllStandards;
  PCDT.getStandardConfig = getStandardConfig;
  PCDT.saveStandardConfig = saveStandardConfig;
  PCDT.resetStandardConfig = resetStandardConfig;
  PCDT.deleteCustomStandard = deleteCustomStandard;
  PCDT.getUrgencyMarks = getUrgencyMarks;
  PCDT.saveUrgencyMarks = saveUrgencyMarks;
  PCDT.exportTemplateConfigBundle = exportFullStudioBundle;
  PCDT.importTemplateConfigBundle = importFullStudioBundle;
  PCDT.PROFILES = PROFILES;
  PCDT.PCDT_DEPARTMENTS = PCDT_DEPARTMENTS;
  PCDT.PCDT_SUB_UNITS = PCDT_SUB_UNITS;
  PCDT.PCDT_UNIT_PRESETS = PCDT_UNIT_PRESETS;
  PCDT.STANDARD_THREE_CAN_CU_PCDT = STANDARD_THREE_CAN_CU_PCDT;
  PCDT.DEFAULT_TEMPLATE_OPTIONS = DEFAULT_TEMPLATE_OPTIONS;
  PCDT.getActiveProfileId = getActiveProfileId;
  PCDT.setActiveProfileId = setActiveProfileId;
  PCDT.getProfileDefinition = getProfileDefinition;
  PCDT.getProfileUserInfo = getProfileUserInfo;
  PCDT.saveProfileUserInfo = saveProfileUserInfo;
  PCDT.getPcdtPresetById = getPcdtPresetById;
  PCDT.syncProfilesFromCatalog = syncProfilesFromCatalog;
  PCDT.resolveIssuingInfo = resolveIssuingInfo;
  PCDT.getUnitOptionsForLevel = getUnitOptionsForLevel;
  PCDT.getTemplateOptions = getTemplateOptions;
  PCDT.saveTemplateOptions = saveTemplateOptions;
  PCDT.getSignersDirectory = getSignersDirectory;
  PCDT.saveSignersDirectory = saveSignersDirectory;
  PCDT.persistSignersDirectory = persistSignersDirectory;
  PCDT.getApproverSigners = getApproverSigners;
  PCDT.getDeptSigners = getDeptSigners;
  PCDT.addSignerToDirectory = addSignerToDirectory;
  PCDT.updateSignerInDirectory = updateSignerInDirectory;
  PCDT.removeSignerFromDirectory = removeSignerFromDirectory;
  PCDT.getCustomUnitPresets = getCustomUnitPresets;
  PCDT.saveCustomUnitPreset = saveCustomUnitPreset;
  PCDT.removeCustomUnitPreset = removeCustomUnitPreset;
  PCDT.exportTemplateConfigBundle = exportFullStudioBundle;
  PCDT.importTemplateConfigBundle = importFullStudioBundle;
})(window.PCDT);
