<!--
Sync Impact Report:
- Version change: 0.0.0 (template) → 1.0.0
- Modified principles: Initial ratification of 5 core principles (I–V)
- Added sections: Technical Stack & Add-in Constraints; Development Workflow & Quality Gates; Governance
- Removed sections: None
- Follow-up TODOs: None
-->
# PC Đồng Tháp Word Add-in (vn-doc-checker-addin) Constitution

## Core Principles

### I. Regulatory & Organizational Compliance
All document generation, formatting, numbering, and template features MUST conform to Nghị định 30/2020/NĐ-CP, QĐ 739/EVN, and PC Đồng Tháp internal regulations (and respective Party/Union/Youth Union guidelines).
- Outbound named documents (`Kế hoạch`, `Thông báo`, `Tờ trình`, `Báo cáo`, `Quyết định`, etc.) MUST use `Số: .../<Loại>-<Mã đơn vị>` (e.g., `Số: .../KH-PCĐT`); outbound unnamed documents (`Công văn`) MUST use `Số: .../<Mã đơn vị>-<Mã phòng/tổ>`; internal documents MUST use `Số: .../<Mã phòng/tổ>` and circulate within peer scope.
- Organizational hierarchy MUST standardize on 4 blocs (`Chuyên môn` / EVN, `Đảng`, `Công đoàn`, `Đoàn Thanh niên`) and 5 unit types (`tct`, `company`, `dept`, `unit`, `sub_unit`), keeping single source of truth synchronization from the Org Tree (`getOrgTree`) to User Roles and Signer Directory.

### II. Offline-First & 7-Layer Privacy Shield (NON-NEGOTIABLE)
Core Word Add-in capabilities MUST run reliably offline via the local HTTPS server (`https://localhost:8443`) and local `office-js-local/office.js` loader, with zero mandatory dependency on external CDNs for core operations.
- Every online/cloud AI call (including Ribbon quick spellcheck and 3-step document review) MUST pass through `PCDT.PrivacyShield` (7-layer masking, outbound leak audit, and smart case unmasking) before transmitting document text outside the local host.

### III. Manifest, DOM & Export Parity
All three Word manifests (`manifest-offline.xml`, `manifest.xml`, `WordAddins/manifest-offline.xml`) MUST stay synchronized on Ribbon controls, `resid` references, PNG icons, and `<Version>` increments whenever Ribbon XML changes.
- Every HTML/JS pair MUST maintain 100% DOM element ID parity and `PCDT.*` namespace export parity; Ribbon dialogs MUST use local-first `office.js` loading and cache-busted script URLs (`?v=`).

### IV. User Data & Configuration Integrity
User-maintained data in `config/*.csv` and `config/*.txt` MUST be preserved across code updates and never overwritten unless explicitly authorized by the user.
- User preferences (NĐ 30 formatting defaults, multi-role profiles, UI theme, and Org Tree edits) MUST persist cleanly via `localStorage` and explicit save actions.

### V. Automated Verification Gate
No implementation is complete until verified after the final edit:
- Modified JavaScript files MUST pass `node --check`.
- Static & unit verification (`verify-v30.js`) and live HTTPS endpoint verification (`smoke-v30.js`) MUST pass before reporting completion, with any environment-specific data discrepancy explicitly disclosed.

## Technical Stack & Add-in Constraints

- **Frontend**: Vanilla HTML5, CSS3 (`css/themes.css`), ES6+ JavaScript under `js/` running inside Office Word Desktop WebView2 (narrow ~320px Taskpane and `Office.context.ui.displayDialogAsync` modals).
- **Narrow Taskpane UX**: Long `<select>` controls inside the Taskpane MUST use custom downward-opening popovers so options never overflow or auto-select under the cursor; secondary workflows (such as full 3-step review) MUST open in focused views when triggered from the Ribbon.
- **Local Backend**: Node.js HTTPS server (`offline-server/server.js`) on port `8443` providing static assets, document extraction/OCR, config persistence, and local Ollama AI integration.

## Development Workflow & Quality Gates

- Use Spec Kit (`/speckit-specify` → `/speckit-plan` → `/speckit-tasks` → `/speckit-implement`) for new features and architectural changes.
- Bump `?v=` query parameters on `commands.html`, `taskpane.html`, and dialog HTML files whenever shared JS modules change so WebView2 does not serve stale scripts.
- Bump `<Version>` in all 3 manifest XML files whenever Ribbon buttons, menus, or `SourceLocation` URLs change.

## Governance

This Constitution supersedes ad-hoc practices for `vn-doc-checker-addin`. Amendments require updating this file with an incremented semantic version (`MAJOR.MINOR.PATCH`) and a corresponding Sync Impact Report:
- **MAJOR**: Backward-incompatible removal or redefinition of a core principle.
- **MINOR**: Addition of a new principle, section, or materially expanded requirement.
- **PATCH**: Clarifications, wording improvements, or typo fixes.

Compliance with all 5 Core Principles MUST be checked during planning (`/speckit-plan`), task breakdown (`/speckit-tasks`), and final verification.

**Version**: 1.0.0 | **Ratified**: 2026-12-05 | **Last Amended**: 2026-12-05
