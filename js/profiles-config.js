window.PCDT = window.PCDT || {};

(function (PCDT) {
  const ACTIVE_PROFILE_KEY = "pcdt_active_profile_v2";
  const CUSTOM_PROFILES_KEY = "pcdt_profile_custom_info_v2";

  const STANDARD_THREE_CAN_CU_PCDT = [
    "Căn cứ Quyết định số 235/QĐ-EVN ngày 14 tháng 4 năm 2010 của Tập đoàn Điện lực Việt Nam về việc đổi tên các Điện lực trực thuộc Tổng công ty Điện lực miền Nam;",
    "Căn cứ Quyết định số 201/QĐ-HĐTV ngày 05 tháng 8 năm 2025 của Hội đồng thành viên Tổng công ty Điện lực miền Nam về việc ban hành Quy chế tổ chức và hoạt động của Công ty Điện lực Đồng Tháp;",
    "Căn cứ Quyết định số 1677/QĐ-EVNSPC ngày 01 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc ban hành Quy chế phân cấp quản lý giữa Tổng Giám đốc và Giám đốc các đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam và Quyết định số 1824/QĐ-EVNSPC ngày 17 tháng 6 năm 2025 của Tổng công ty Điện lực miền Nam về việc sửa đổi, bổ sung một số nội dung trong “Quy chế phân cấp thẩm quyền quản lý giữa Tổng Giám đốc và Giám đốc đơn vị trực thuộc trong Tổng công ty Điện lực miền Nam” được ban hành theo Quyết định số 1677/QĐ-EVNSPC ngày 01/06/2025;"
  ];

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
    { id: "dept_tcns", group: "12 Phòng/Ban", label: "Phòng Tổ chức và Nhân sự (/TCNS)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG TỔ CHỨC VÀ NHÂN SỰ", codeSuffix: "TCNS", decisionSuffix: "TCNS", authorityTitle: "TRƯỞNG PHÒNG TỔ CHỨC VÀ NHÂN SỰ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: TCNS." },
    { id: "dept_khvt", group: "12 Phòng/Ban", label: "Phòng Kế hoạch và Vật tư (/KHVT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG KẾ HOẠCH VÀ VẬT TƯ", codeSuffix: "KHVT", decisionSuffix: "KHVT", authorityTitle: "TRƯỞNG PHÒNG KẾ HOẠCH VÀ VẬT TƯ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: KHVT." },
    { id: "dept_tckt", group: "12 Phòng/Ban", label: "Phòng Tài chính Kế toán (/TCKT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG TÀI CHÍNH KẾ TOÁN", codeSuffix: "TCKT", decisionSuffix: "TCKT", authorityTitle: "TRƯỞNG PHÒNG TÀI CHÍNH KẾ TOÁN", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: TCKT." },
    { id: "dept_dt", group: "12 Phòng/Ban", label: "Phòng Quản lý đầu tư (/ĐT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG QUẢN LÝ ĐẦU TƯ", codeSuffix: "ĐT", decisionSuffix: "ĐT", authorityTitle: "TRƯỞNG PHÒNG QUẢN LÝ ĐẦU TƯ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: ĐT." },
    { id: "dept_kt", group: "12 Phòng/Ban", label: "Phòng Kỹ thuật (/KT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG KỸ THUẬT", codeSuffix: "KT", decisionSuffix: "KT", authorityTitle: "TRƯỞNG PHÒNG KỸ THUẬT", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: KT." },
    { id: "dept_kd", group: "12 Phòng/Ban", label: "Phòng Kinh doanh (/KD)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG KINH DOANH", codeSuffix: "KD", decisionSuffix: "KD", authorityTitle: "TRƯỞNG PHÒNG KINH DOANH", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: KD." },
    { id: "dept_at", group: "12 Phòng/Ban", label: "Phòng An toàn (/AT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG AN TOÀN", codeSuffix: "AT", decisionSuffix: "AT", authorityTitle: "TRƯỞNG PHÒNG AN TOÀN", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: AT." },
    { id: "dept_dd", group: "12 Phòng/Ban", label: "Phòng Điều độ (/ĐĐ)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG ĐIỀU ĐỘ", codeSuffix: "ĐĐ", decisionSuffix: "ĐĐ", authorityTitle: "TRƯỞNG PHÒNG ĐIỀU ĐỘ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: ĐĐ." },
    { id: "dept_kttt", group: "12 Phòng/Ban", label: "Phòng Kiểm tra, thanh tra và Pháp chế (/KTTT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG KIỂM TRA, THANH TRA VÀ PHÁP CHẾ", codeSuffix: "KTTT", decisionSuffix: "KTTT", authorityTitle: "TRƯỞNG PHÒNG KIỂM TRA, THANH TRA VÀ PHÁP CHẾ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: KTTT." },
    { id: "dept_vtcntt", group: "12 Phòng/Ban", label: "Phòng KHCN và Chuyển đổi số (/VTCNTT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "PHÒNG KHOA HỌC CÔNG NGHỆ VÀ CHUYỂN ĐỔI SỐ", codeSuffix: "VTCNTT", decisionSuffix: "VTCNTT", authorityTitle: "TRƯỞNG PHÒNG KHCN VÀ CHUYỂN ĐỔI SỐ", signerTitle: "TRƯỞNG PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: VTCNTT." },
    { id: "dept_vp", group: "12 Phòng/Ban", label: "Văn phòng (/VP)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "VĂN PHÒNG", codeSuffix: "VP", decisionSuffix: "VP", authorityTitle: "CHÁNH VĂN PHÒNG", signerTitle: "CHÁNH VĂN PHÒNG", signerName: "", recipients: "- Như trên;\n- Lưu: VP." },
    { id: "dept_qlda", group: "12 Phòng/Ban", label: "Ban Quản lý dự án (/QLDA)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "BAN QUẢN LÝ DỰ ÁN", codeSuffix: "QLDA", decisionSuffix: "QLDA", authorityTitle: "GIÁM ĐỐC BAN QUẢN LÝ DỰ ÁN", signerTitle: "GIÁM ĐỐC BAN", signerName: "", recipients: "- Như trên;\n- Lưu: QLDA." },
    { id: "unit_dcl", group: "Đơn vị trực thuộc", label: "Điện lực Cao Lãnh (/ĐCL)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "ĐIỆN LỰC CAO LÃNH", codeSuffix: "ĐCL-TH", decisionSuffix: "QĐ-ĐCL", authorityTitle: "GIÁM ĐỐC ĐIỆN LỰC CAO LÃNH", signerTitle: "GIÁM ĐỐC", signerName: "", recipients: "- Như trên;\n- Lưu: VT, TH." },
    { id: "unit_dsd", group: "Đơn vị trực thuộc", label: "Điện lực Sa Đéc (/ĐSĐ)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "ĐIỆN LỰC SA ĐÉC", codeSuffix: "ĐSĐ-TH", decisionSuffix: "QĐ-ĐSĐ", authorityTitle: "GIÁM ĐỐC ĐIỆN LỰC SA ĐÉC", signerTitle: "GIÁM ĐỐC", signerName: "", recipients: "- Như trên;\n- Lưu: VT, TH." },
    { id: "unit_dlbp", group: "Đơn vị trực thuộc", label: "Điện lực Bình Phú (/ĐLBP)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "ĐIỆN LỰC BÌNH PHÚ", codeSuffix: "ĐLBP-TH", decisionSuffix: "QĐ-ĐLBP", authorityTitle: "GIÁM ĐỐC ĐIỆN LỰC BÌNH PHÚ", signerTitle: "GIÁM ĐỐC", signerName: "", recipients: "- Như trên;\n- Lưu: VT, TH." },
    { id: "unit_xnct", group: "Đơn vị trực thuộc", label: "Xí nghiệp Lưới điện cao thế Đồng Tháp (/XNCT)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "XÍ NGHIỆP LƯỚI ĐIỆN CAO THẾ ĐỒNG THÁP", codeSuffix: "XNCT-TH", decisionSuffix: "QĐ-XNCT", authorityTitle: "GIÁM ĐỐC XÍ NGHIỆP LƯỚI ĐIỆN CAO THẾ ĐỒNG THÁP", signerTitle: "GIÁM ĐỐC", signerName: "", recipients: "- Như trên;\n- Lưu: VT, TH." },
    { id: "unit_xndv", group: "Đơn vị trực thuộc", label: "Xí nghiệp Dịch vụ Điện lực Đồng Tháp (/XNDV)", parentAgency: "CÔNG TY ĐIỆN LỰC ĐỒNG THÁP", agencyName: "XÍ NGHIỆP DỊCH VỤ ĐIỆN LỰC ĐỒNG THÁP", codeSuffix: "XNDV-TH", decisionSuffix: "QĐ-XNDV", authorityTitle: "GIÁM ĐỐC XÍ NGHIỆP DỊCH VỤ ĐIỆN LỰC ĐỒNG THÁP", signerTitle: "GIÁM ĐỐC", signerName: "", recipients: "- Như trên;\n- Lưu: VT, TH." }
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
      defaultInfo: {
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
      defaultInfo: {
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
      defaultInfo: {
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
      defaultInfo: {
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

  function getActiveProfileId() {
    const saved = localStorage.getItem(ACTIVE_PROFILE_KEY);
    return saved && PROFILES[saved] ? saved : "pcdt";
  }

  function setActiveProfileId(profileId) {
    if (PROFILES[profileId]) {
      localStorage.setItem(ACTIVE_PROFILE_KEY, profileId);
    }
  }

  function getProfileDefinition(profileId) {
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

  PCDT.PROFILES = PROFILES;
  PCDT.PCDT_UNIT_PRESETS = PCDT_UNIT_PRESETS;
  PCDT.STANDARD_THREE_CAN_CU_PCDT = STANDARD_THREE_CAN_CU_PCDT;
  PCDT.getActiveProfileId = getActiveProfileId;
  PCDT.setActiveProfileId = setActiveProfileId;
  PCDT.getProfileDefinition = getProfileDefinition;
  PCDT.getProfileUserInfo = getProfileUserInfo;
  PCDT.saveProfileUserInfo = saveProfileUserInfo;
  PCDT.getPcdtPresetById = getPcdtPresetById;
})(window.PCDT);
