/* ==========================================================================
   Khánh Hoàng — Ứng dụng Xếp Thời Khóa Biểu
   Toàn bộ logic: đọc/xuất Excel (.xlsx), tìm kiếm học phần, kéo thả & xem trước,
   phát hiện trùng tuần học, đổi màu, dịch thẻ lớp, tự động xếp lịch, xuất PNG,
   và lưu nhiều phương án trên trình duyệt.
   ========================================================================== */
(function () {
  'use strict';

  const STORAGE_KEY_DEFAULT = 'khanhHoang_timeTable';
  const STORAGE_KEY_LEGACY = 'timeTable';
  const STORAGE_KEY_PLANS = 'khanhHoang_savedPlans';
  const STORAGE_KEY_THEME = 'khanhHoang_theme';
  const STORAGE_KEY_CARD_STYLE = 'khanhHoang_cardStyle_v2';

  // Ánh xạ tiết học chuẩn -> phút trong ngày (dùng khi file Excel chỉ có BĐ / KT)
  const PERIOD_START_MIN = {
    1: 6 * 60 + 45,
    2: 7 * 60 + 30,
    3: 8 * 60 + 25,
    4: 9 * 60 + 20,
    5: 10 * 60 + 15,
    6: 11 * 60 + 0,
    7: 12 * 60 + 30,
    8: 13 * 60 + 15,
    9: 14 * 60 + 10,
    10: 15 * 60 + 5,
    11: 16 * 60 + 0,
    12: 16 * 60 + 45,
    13: 17 * 60 + 45,
    14: 18 * 60 + 30
  };
  const PERIOD_END_MIN = {
    1: 7 * 60 + 30,
    2: 8 * 60 + 15,
    3: 9 * 60 + 10,
    4: 10 * 60 + 5,
    5: 11 * 60 + 0,
    6: 11 * 60 + 45,
    7: 13 * 60 + 15,
    8: 14 * 60 + 0,
    9: 14 * 60 + 55,
    10: 15 * 60 + 50,
    11: 16 * 60 + 45,
    12: 17 * 60 + 30,
    13: 18 * 60 + 30,
    14: 19 * 60 + 15
  };

  const STANDARD_TICKS = [
    6 * 60 + 45,
    8 * 60 + 15,
    8 * 60 + 25,
    10 * 60 + 5,
    10 * 60 + 15,
    11 * 60 + 45,
    12 * 60 + 30,
    14 * 60 + 0,
    14 * 60 + 10,
    15 * 60 + 50,
    16 * 60 + 0,
    17 * 60 + 30
  ];

  const COURSE_EVENT_PALETTES = [
    { lightBg: '#e8f1ff', lightBorder: 'rgba(15,98,254,0.24)', lightAccent: '#0f62fe', lightInk: '#0a2558', darkBg: 'rgba(69,137,255,0.16)', darkBorder: 'rgba(120,169,255,0.35)', darkAccent: '#60a5fa', darkInk: '#dbeafe' },
    { lightBg: '#e6f7ef', lightBorder: 'rgba(21,128,61,0.24)', lightAccent: '#15803d', lightInk: '#0c3b1e', darkBg: 'rgba(34,197,94,0.16)', darkBorder: 'rgba(74,222,128,0.35)', darkAccent: '#4ade80', darkInk: '#dcfce7' },
    { lightBg: '#fff3e0', lightBorder: 'rgba(217,119,6,0.25)', lightAccent: '#d97706', lightInk: '#5c2d06', darkBg: 'rgba(245,158,11,0.17)', darkBorder: 'rgba(251,191,36,0.35)', darkAccent: '#fbbf24', darkInk: '#fef3c7' },
    { lightBg: '#ffe9ef', lightBorder: 'rgba(225,29,72,0.24)', lightAccent: '#e11d48', lightInk: '#5f0b1e', darkBg: 'rgba(244,63,94,0.17)', darkBorder: 'rgba(251,113,133,0.35)', darkAccent: '#fb7185', darkInk: '#ffe4e6' },
    { lightBg: '#e3f6f8', lightBorder: 'rgba(13,148,136,0.24)', lightAccent: '#0d9488', lightInk: '#0b3e3a', darkBg: 'rgba(20,184,166,0.16)', darkBorder: 'rgba(45,212,191,0.35)', darkAccent: '#2dd4bf', darkInk: '#ccfbf1' },
    { lightBg: '#eef2ff', lightBorder: 'rgba(59,130,246,0.25)', lightAccent: '#2563eb', lightInk: '#172554', darkBg: 'rgba(59,130,246,0.17)', darkBorder: 'rgba(96,165,250,0.35)', darkAccent: '#60a5fa', darkInk: '#dbeafe' },
    { lightBg: '#fef2e8', lightBorder: 'rgba(234,88,12,0.25)', lightAccent: '#ea580c', lightInk: '#632106', darkBg: 'rgba(249,115,22,0.17)', darkBorder: 'rgba(251,146,60,0.35)', darkAccent: '#fb923c', darkInk: '#ffedd5' },
    { lightBg: '#eef5ea', lightBorder: 'rgba(77,124,15,0.25)', lightAccent: '#4d7c0f', lightInk: '#253c07', darkBg: 'rgba(132,204,22,0.16)', darkBorder: 'rgba(163,230,53,0.35)', darkAccent: '#a3e635', darkInk: '#ecfccb' }
  ];

  function getCourseEventPalette(maHP) {
    let hash = 0;
    const s = String(maHP || '');
    for (let i = 0; i < s.length; i++) {
      hash = (hash * 31 + s.charCodeAt(i)) >>> 0;
    }
    return COURSE_EVENT_PALETTES[hash % COURSE_EVENT_PALETTES.length];
  }

  const COLOR_PRESETS = [
    { name: 'Cyan Ngọc (Mặc định)', gradient: 'linear-gradient(135deg, #38bdf8, #10b981)', hex: '#0ea5e9' },
    { name: 'Xanh Dương', gradient: 'linear-gradient(135deg, #3b82f6, #1d4ed8)', hex: '#2563eb' },
    { name: 'Xanh Lá', gradient: 'linear-gradient(135deg, #22c55e, #059669)', hex: '#16a34a' },
    { name: 'Cam Ấm', gradient: 'linear-gradient(135deg, #fb923c, #ea580c)', hex: '#f97316' },
    { name: 'Đỏ San Hô', gradient: 'linear-gradient(135deg, #f43f5e, #be123c)', hex: '#e11d48' },
    { name: 'Hổ Phách', gradient: 'linear-gradient(135deg, #f59e0b, #b45309)', hex: '#d97706' },
    { name: 'Ngọc Lam', gradient: 'linear-gradient(135deg, #14b8a6, #0f766e)', hex: '#0d9488' },
    { name: 'Chàm Đậm', gradient: 'linear-gradient(135deg, #6366f1, #4338ca)', hex: '#4f46e5' },
    { name: 'Hồng Đào', gradient: 'linear-gradient(135deg, #ec4899, #be185d)', hex: '#db2777' },
    { name: 'Xám Đá', gradient: 'linear-gradient(135deg, #64748b, #334155)', hex: '#475569' }
  ];

  // =========================================================================
  // Trạng thái ứng dụng (State)
  // =========================================================================
  const state = {
    rawHeaders: [],
    allRecords: [],          // Toàn bộ các dòng lớp học sau chuẩn hóa
    coursesMap: new Map(),   // maHP -> { maHP, tenHP, credits, khoiLuong, records: [] }
    pastedCourseMeta: new Map(), // maHP -> { tenHP, credits } bóc từ văn bản dán
    selectedCourseCodes: [], // Danh sách Mã HP muốn đăng ký
    programFilter: 'All',
    activeWorkspace: true,
    previewCourseCode: null, // Mã HP đang hiển thị khung giờ gợi ý màu xanh
    expandedCourses: new Set(),
    scheduledItems: [],      // Danh sách lớp đã đặt lên bảng
    heightScale: 5.5,        // Slider 2..10
    showSunday: false,
    autoCompanion: true,
    isFinalized: false,
    lastUploadedFileName: '',
    activeColorUid: null,
    suggestionIndex: -1,
    filteredSuggestions: []
  };

  // =========================================================================
  // Tham chiếu DOM
  // =========================================================================
  const dom = {
    themeToggleBtn: document.getElementById('themeToggleBtn'),
    loadSampleBtn: document.getElementById('loadSampleBtn'),
    loadSampleInlineBtn: document.getElementById('loadSampleInlineBtn'),
    downloadTemplateBtn: document.getElementById('downloadTemplateBtn'),
    openManualModalBtn: document.getElementById('openManualModalBtn'),
    openPasteModalBtn: document.getElementById('openPasteModalBtn'),

    uploadDropzone: document.getElementById('uploadDropzone'),
    excelFileInput: document.getElementById('excelFileInput'),
    uploadFileStatus: document.getElementById('uploadFileStatus'),

    courseSearchInput: document.getElementById('courseSearchInput'),
    courseSuggestions: document.getElementById('courseSuggestions'),
    selectedCoursesWrap: document.getElementById('selectedCoursesWrap'),
    programSelect: document.getElementById('programSelect'),
    findClassesBtn: document.getElementById('findClassesBtn'),
    openAutoScheduleBtn: document.getElementById('openAutoScheduleBtn'),

    workspaceSection: document.getElementById('workspaceSection'),
    heightSlider: document.getElementById('heightSlider'),
    heightSliderVal: document.getElementById('heightSliderVal'),
    autoCompanionToggle: document.getElementById('autoCompanionToggle'),
    showSundayToggle: document.getElementById('showSundayToggle'),
    pastelStyleToggle: document.getElementById('pastelStyleToggle'),

    statCredits: document.getElementById('statCredits'),
    statClasses: document.getElementById('statClasses'),
    statConflictPill: document.getElementById('statConflictPill'),
    statConflicts: document.getElementById('statConflicts'),

    courseStrip: document.getElementById('courseStrip'),
    timetableFrame: document.getElementById('timetableFrame'),
    timetableGridWrap: document.getElementById('timetableGridWrap'),
    timetableHeader: document.getElementById('timetableHeader'),
    timetableBody: document.getElementById('timetableBody'),
    timeAxis: document.getElementById('timeAxis'),
    dayColumns: document.getElementById('dayColumns'),

    finalizedBox: document.getElementById('finalizedBox'),
    finalizedSummaryNote: document.getElementById('finalizedSummaryNote'),
    finalizedCodesText: document.getElementById('finalizedCodesText'),
    copyAllCodesBtn: document.getElementById('copyAllCodesBtn'),
    unlockEditBtn: document.getElementById('unlockEditBtn'),

    finishBtn: document.getElementById('finishBtn'),
    exportExcelBtn: document.getElementById('exportExcelBtn'),
    exportPngBtn: document.getElementById('exportPngBtn'),
    exportIcsBtn: document.getElementById('exportIcsBtn'),
    saveBrowserBtn: document.getElementById('saveBrowserBtn'),
    clearScheduleBtn: document.getElementById('clearScheduleBtn'),

    importExportedExcelBtn: document.getElementById('importExportedExcelBtn'),
    restoreBrowserBtn: document.getElementById('restoreBrowserBtn'),
    openSavedManagerBtn: document.getElementById('openSavedManagerBtn'),
    savedPlansQuickList: document.getElementById('savedPlansQuickList'),

    drawerTriggerBtn: document.getElementById('drawerTriggerBtn'),
    drawerBackdrop: document.getElementById('drawerBackdrop'),
    courseDrawer: document.getElementById('courseDrawer'),
    closeDrawerBtn: document.getElementById('closeDrawerBtn'),
    drawerCourseList: document.getElementById('drawerCourseList'),

    colorPopover: document.getElementById('colorPopover'),
    colorSwatches: document.getElementById('colorSwatches'),
    customColorInput: document.getElementById('customColorInput'),
    resetColorBtn: document.getElementById('resetColorBtn'),
    applyColorBtn: document.getElementById('applyColorBtn'),

    conflictModal: document.getElementById('conflictModal'),
    conflictModalTbody: document.getElementById('conflictModalTbody'),

    detailModal: document.getElementById('detailModal'),
    detailModalTitle: document.getElementById('detailModalTitle'),
    detailModalGrid: document.getElementById('detailModalGrid'),

    manualModal: document.getElementById('manualModal'),
    manualClassForm: document.getElementById('manualClassForm'),

    autoModal: document.getElementById('autoModal'),
    sessionOffGrid: document.getElementById('sessionOffGrid'),
    prefNoEarlyMorning: document.getElementById('prefNoEarlyMorning'),
    prefAllowAltWeeks: document.getElementById('prefAllowAltWeeks'),
    prefNoBackToBack: document.getElementById('prefNoBackToBack'),
    prefMinDays: document.getElementById('prefMinDays'),
    prefKeepPinned: document.getElementById('prefKeepPinned'),
    autoLimitSelect: document.getElementById('autoLimitSelect'),
    runAutoScheduleBtn: document.getElementById('runAutoScheduleBtn'),
    autoStatusText: document.getElementById('autoStatusText'),
    autoResultsList: document.getElementById('autoResultsList'),

    savedModal: document.getElementById('savedModal'),
    planNameInput: document.getElementById('planNameInput'),
    saveNamedPlanBtn: document.getElementById('saveNamedPlanBtn'),
    savedSlotsList: document.getElementById('savedSlotsList'),
    jsonBackupTextarea: document.getElementById('jsonBackupTextarea'),
    copyJsonBackupBtn: document.getElementById('copyJsonBackupBtn'),
    importJsonBackupBtn: document.getElementById('importJsonBackupBtn'),

    pasteModal: document.getElementById('pasteModal'),
    pasteInputTextarea: document.getElementById('pasteInputTextarea'),
    pastePreviewWrap: document.getElementById('pastePreviewWrap'),
    pastePreviewSummary: document.getElementById('pastePreviewSummary'),
    pastePreviewList: document.getElementById('pastePreviewList'),
    pastePlaceClassWrap: document.getElementById('pastePlaceClassWrap'),
    pastePlaceClassesCheck: document.getElementById('pastePlaceClassesCheck'),
    applyPasteBtn: document.getElementById('applyPasteBtn'),

    toastContainer: document.getElementById('toastContainer')
  };

  // =========================================================================
  // Tiện ích chuỗi, thời gian, tuần học & tín chỉ
  // =========================================================================
  function stripAccents(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase();
  }

  function normKey(str) {
    return stripAccents(str).replace(/[^a-z0-9]/g, '');
  }

  function escapeHtml(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function parseDay(raw) {
    const s = stripAccents(raw).trim();
    if (!s) return null;
    if (s === 'cn' || s.includes('chu nhat') || s === '8' || s === 'sun') return 8;
    const match = s.match(/[2-8]/);
    if (match) return Number(match[0]);
    return null;
  }

  function parseClockToMin(token) {
    const clean = String(token || '').trim().replace(/[^\d:]/g, '');
    if (!clean) return null;
    let h = 0;
    let m = 0;
    if (clean.includes(':')) {
      const parts = clean.split(':');
      h = parseInt(parts[0], 10);
      m = parseInt(parts[1] || '0', 10);
    } else if (clean.length === 4) {
      h = parseInt(clean.slice(0, 2), 10);
      m = parseInt(clean.slice(2, 4), 10);
    } else if (clean.length === 3) {
      h = parseInt(clean.slice(0, 1), 10);
      m = parseInt(clean.slice(1, 3), 10);
    } else {
      return null;
    }
    if (Number.isNaN(h) || Number.isNaN(m) || h > 23 || m > 59) return null;
    return h * 60 + m;
  }

  function parseTimeRange(thoiGian, bd, kt) {
    const raw = String(thoiGian || '').trim();
    if (raw) {
      const parts = raw.split(/[-–—~to]+/i).map((p) => p.trim()).filter(Boolean);
      if (parts.length >= 2) {
        const s = parseClockToMin(parts[0]);
        const e = parseClockToMin(parts[1]);
        if (s != null && e != null && e > s) {
          return { startMin: s, endMin: e };
        }
      }
    }
    const pStart = parseInt(bd, 10);
    const pEnd = parseInt(kt, 10);
    if (!Number.isNaN(pStart) && !Number.isNaN(pEnd) && PERIOD_START_MIN[pStart] && PERIOD_END_MIN[pEnd]) {
      return { startMin: PERIOD_START_MIN[pStart], endMin: PERIOD_END_MIN[pEnd] };
    }
    return null;
  }

  function formatMinHHMM(min, withColon) {
    const h = Math.floor(min / 60);
    const m = min % 60;
    const hh = String(h).padStart(2, '0');
    const mm = String(m).padStart(2, '0');
    return withColon ? `${hh}:${mm}` : `${hh}${mm}`;
  }

  function parseWeeksSet(tuanStr) {
    const set = new Set();
    const s = String(tuanStr || '').trim();
    if (!s) return set;
    const tokens = s.split(/[,;\s]+/).filter(Boolean);
    for (const token of tokens) {
      const range = token.split(/[-–]/);
      if (range.length === 2) {
        const a = parseInt(range[0], 10);
        const b = parseInt(range[1], 10);
        if (!Number.isNaN(a) && !Number.isNaN(b) && b >= a && b - a <= 60) {
          for (let w = a; w <= b; w++) set.add(w);
        }
      } else {
        const n = parseInt(token, 10);
        if (!Number.isNaN(n)) set.add(n);
      }
    }
    return set;
  }

  function weeksOverlap(setA, setB) {
    if (!setA || !setB || setA.size === 0 || setB.size === 0) return true;
    for (const w of setA) {
      if (setB.has(w)) return true;
    }
    return false;
  }

  function itemsConflict(a, b) {
    if (a.day !== b.day) return false;
    if (a.endMin <= b.startMin || b.endMin <= a.startMin) return false;
    return weeksOverlap(a.weeksSet, b.weeksSet);
  }

  function parseCredits(khoiLuong) {
    const s = String(khoiLuong || '').trim();
    if (!s) return 0;
    const match = s.match(/^(\d+(?:\.\d+)?)/);
    return match ? parseFloat(match[1]) : 0;
  }

  function dayLabel(day) {
    return day === 8 ? 'CN' : `Thứ ${day}`;
  }

  // =========================================================================
  // Thông báo Toast & Clipboard
  // =========================================================================
  function showToast(message, type = 'info', action = null) {
    const toast = document.createElement('div');
    toast.className = `toast is-${type}`;
    const msgSpan = document.createElement('span');
    msgSpan.textContent = message;
    toast.appendChild(msgSpan);

    if (action && action.label && typeof action.onClick === 'function') {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'toast-action';
      btn.textContent = action.label;
      btn.addEventListener('click', () => {
        action.onClick();
        toast.remove();
      });
      toast.appendChild(btn);
    }

    dom.toastContainer.appendChild(toast);
    const timeout = action ? 5200 : 3200;
    setTimeout(() => {
      if (toast.isConnected) toast.remove();
    }, timeout);
  }

  async function copyText(text, successMsg) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
      } else {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.style.position = 'fixed';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        document.execCommand('copy');
        ta.remove();
      }
      showToast(successMsg || `Đã copy: ${text}`, 'success');
    } catch {
      showToast('Không thể copy tự động, hãy chọn và nhấn Ctrl+C.', 'warning');
    }
  }

  // =========================================================================
  // Chuẩn hóa bảng dữ liệu từ Excel / Sample / Exported
  // =========================================================================
  function findHeaderRowIndex(aoa) {
    const maxCheck = Math.min(10, aoa.length);
    let bestIdx = 0;
    let bestScore = -1;
    const keywords = ['malop', 'mahp', 'tenhp', 'thu', 'thoigian', 'phong', 'tuan', 'loailop'];

    for (let i = 0; i < maxCheck; i++) {
      const row = aoa[i];
      if (!Array.isArray(row)) continue;
      let score = 0;
      for (const cell of row) {
        const k = normKey(cell);
        if (keywords.includes(k)) score += 2;
        else if (keywords.some((kw) => k.includes(kw))) score += 1;
      }
      if (score > bestScore) {
        bestScore = score;
        bestIdx = i;
      }
    }
    return bestIdx;
  }

  function getField(rawObj, aliases) {
    for (const alias of aliases) {
      if (rawObj[alias] !== undefined && rawObj[alias] !== null && String(rawObj[alias]).trim() !== '') {
        return String(rawObj[alias]).trim();
      }
    }
    return '';
  }

  function normalizeTableAOA(aoa) {
    if (!Array.isArray(aoa) || aoa.length < 2) {
      return { headers: [], records: [] };
    }
    const headerIdx = findHeaderRowIndex(aoa);
    const headers = aoa[headerIdx].map((h, i) => String(h || `Col_${i + 1}`).trim());
    const normHeaders = headers.map((h) => normKey(h));
    const records = [];

    for (let r = headerIdx + 1; r < aoa.length; r++) {
      const row = aoa[r];
      if (!Array.isArray(row) || row.every((c) => c === null || c === undefined || String(c).trim() === '')) {
        continue;
      }

      const rawOriginal = {};
      const rawNorm = {};
      headers.forEach((h, idx) => {
        const val = row[idx] == null ? '' : String(row[idx]).trim();
        rawOriginal[h] = val;
        if (!rawNorm[normHeaders[idx]]) {
          rawNorm[normHeaders[idx]] = val;
        }
      });

      const maHP = getField(rawNorm, ['mahp', 'mahocphan', 'coursecode', 'mamon']);
      const tenHP = getField(rawNorm, ['tenhp', 'tenhocphan', 'tenmon', 'coursename']);
      const maLop = getField(rawNorm, ['malop', 'classid', 'idlop']) || `L${r}`;
      const maLopKem = getField(rawNorm, ['malopkem', 'companionid']);
      const loaiLop = getField(rawNorm, ['loailop', 'hinhthuc', 'classtype']) || 'LT+BT';
      const thuRaw = getField(rawNorm, ['thu', 'day', 'ngay']);
      const thoiGianRaw = getField(rawNorm, ['thoigian', 'giohoc', 'time']);
      const bd = getField(rawNorm, ['bd', 'tietbd', 'tietbatdau']);
      const kt = getField(rawNorm, ['kt', 'tietkt', 'tietketthuc']);
      const phong = getField(rawNorm, ['phong', 'phonghoc', 'room']);
      const tuan = getField(rawNorm, ['tuan', 'tuanhoc', 'weeks']);
      const khoiLuong = getField(rawNorm, ['khoiluong', 'tinchi', 'sotinchi', 'credits']);
      const maQL = getField(rawNorm, ['maql', 'chuongtrinh', 'he', 'program']);
      const sldk = getField(rawNorm, ['sldk', 'dadangky']);
      const slMax = getField(rawNorm, ['slmax', 'toida']);
      const ghiChu = getField(rawNorm, ['ghichu', 'note', 'giangvien']);
      const buoiSo = getField(rawNorm, ['buoiso', 'session']) || '1';
      const color = getField(rawNorm, ['color', 'mau']);
      const nudgeRaw = getField(rawNorm, ['nudge']);

      const day = parseDay(thuRaw);
      const timeRange = parseTimeRange(thoiGianRaw, bd, kt);
      if (!day || !timeRange || (!maHP && !tenHP)) continue;

      const finalMaHP = maHP || tenHP.slice(0, 10).toUpperCase();
      const finalTenHP = tenHP || finalMaHP;
      const timeText = `${formatMinHHMM(timeRange.startMin, false)}-${formatMinHHMM(timeRange.endMin, false)}`;
      const uid = `${maLop}__${buoiSo}__${day}__${timeRange.startMin}__${r}`;

      records.push({
        uid,
        maLop,
        maLopKem,
        maHP: finalMaHP,
        tenHP: finalTenHP,
        loaiLop,
        day,
        startMin: timeRange.startMin,
        endMin: timeRange.endMin,
        timeText,
        phong,
        tuan,
        weeksSet: parseWeeksSet(tuan),
        khoiLuong,
        credits: parseCredits(khoiLuong),
        maQL: maQL || 'CT CHUẨN',
        sldk,
        slMax,
        ghiChu,
        buoiSo,
        color: color || '',
        nudge: nudgeRaw ? parseInt(nudgeRaw, 10) || 0 : 0,
        raw: rawOriginal
      });
    }

    return { headers, records };
  }

  function rebuildCoursesIndex() {
    state.coursesMap.clear();
    const programs = new Set();

    for (const rec of state.allRecords) {
      if (rec.maQL) programs.add(rec.maQL);
      if (!state.coursesMap.has(rec.maHP)) {
        state.coursesMap.set(rec.maHP, {
          maHP: rec.maHP,
          tenHP: rec.tenHP,
          khoiLuong: rec.khoiLuong,
          credits: rec.credits,
          records: []
        });
      }
      state.coursesMap.get(rec.maHP).records.push(rec);
    }

    // Cập nhật dropdown Chương trình học
    const currentVal = dom.programSelect.value || 'All';
    const defaultPrograms = ['CT CHUẨN', 'Elitech', 'SIE'];
    const merged = Array.from(new Set([...defaultPrograms, ...Array.from(programs)]));
    dom.programSelect.innerHTML = `<option value="All">Tất cả chương trình</option>`;
    merged.forEach((p) => {
      const opt = document.createElement('option');
      opt.value = p;
      opt.textContent = p;
      dom.programSelect.appendChild(opt);
    });
    if (currentVal === 'All' || merged.includes(currentVal)) {
      dom.programSelect.value = currentVal;
    } else {
      dom.programSelect.value = 'All';
    }
    state.programFilter = dom.programSelect.value;
  }

  function getFilteredRecordsForCourse(maHP) {
    const course = state.coursesMap.get(maHP);
    if (!course) return [];
    if (state.programFilter === 'All') return course.records;
    const filtered = course.records.filter(
      (r) => stripAccents(r.maQL) === stripAccents(state.programFilter)
    );
    return filtered;
  }

  // =========================================================================
  // Tải file Excel / Dữ liệu mẫu / Xuất file mẫu
  // =========================================================================
  function loadDatasetFromAOA(aoa, sourceLabel, options = {}) {
    const { headers, records } = normalizeTableAOA(aoa);
    if (records.length === 0) {
      showToast('Không tìm thấy dữ liệu lớp học hợp lệ trong file. Kiểm tra lại các cột Thứ, Thời_gian, Mã_HP.', 'danger');
      return false;
    }

    state.rawHeaders = headers;
    state.allRecords = records;
    state.lastUploadedFileName = sourceLabel;
    rebuildCoursesIndex();

    dom.uploadFileStatus.innerHTML = `<span class="dataset-dot" aria-hidden="true"></span><span>${escapeHtml(sourceLabel)} · ${records.length.toLocaleString('vi-VN')} buổi · ${state.coursesMap.size.toLocaleString('vi-VN')} HP</span>`;
    dom.uploadFileStatus.classList.add('is-loaded');

    if (!options.silent) {
      showToast(`Đã nạp thành công ${records.length} lớp học từ ${sourceLabel}.`, 'success');
    }
    return true;
  }

  function handleExcelFile(file, importDirectlyToSchedule = false) {
    if (!file) return;
    if (typeof XLSX === 'undefined') {
      showToast('Thiếu thư viện đọc Excel (SheetJS).', 'danger');
      return;
    }
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: 'array' });
        const sheetName = wb.SheetNames[0];
        const sheet = wb.Sheets[sheetName];
        const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });

        const ok = loadDatasetFromAOA(aoa, file.name, { silent: importDirectlyToSchedule });
        if (!ok) return;

        if (importDirectlyToSchedule) {
          importAllRecordsDirectly();
        }
      } catch (err) {
        console.error(err);
        showToast('Lỗi khi đọc file Excel. Vui lòng kiểm tra định dạng .xlsx / .xls / .csv.', 'danger');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function importAllRecordsDirectly() {
    if (state.allRecords.length === 0) {
      showToast('Chưa có file TKB nào được tải lên ở ô phía trên.', 'warning');
      return;
    }
    state.selectedCourseCodes = Array.from(state.coursesMap.keys());
    state.scheduledItems = state.allRecords.map((r) => ({ ...r, weeksSet: new Set(r.weeksSet) }));
    state.activeWorkspace = true;
    state.previewCourseCode = null;
    state.isFinalized = false;
    if (state.scheduledItems.some((i) => i.day === 8)) {
      state.showSunday = true;
      dom.showSundayToggle.checked = true;
    }
    renderAll();
    showToast(`Đã nhập ${state.scheduledItems.length} lớp học lên thời khóa biểu!`, 'success');
    dom.workspaceSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function loadSampleDataset() {
    const aoa = [window.KH_SAMPLE_HEADERS, ...window.KH_SAMPLE_ROWS];
    const ok = loadDatasetFromAOA(aoa, 'TKB_Mau_HUST_20261.xlsx', { silent: true });
    if (!ok) return;

    // Tự chọn sẵn 5 học phần tiêu biểu để người dùng thấy ngay giao diện đầy đủ
    state.selectedCourseCodes = ['SSH1111', 'IT3011', 'MI1111', 'IT3080', 'PH1110'];
    state.programFilter = 'CT CHUẨN';
    dom.programSelect.value = 'CT CHUẨN';
    state.activeWorkspace = true;
    state.isFinalized = false;
    state.previewCourseCode = null;

    // Đặt sẵn 4 lớp tiêu biểu lên bảng để thấy ngay lịch sống động
    const defaultIds = ['164365', '164366', '150101', '150202', '150303'];
    state.scheduledItems = state.allRecords
      .filter((r) => defaultIds.includes(r.maLop))
      .map((r) => ({ ...r, weeksSet: new Set(r.weeksSet) }));

    renderAll();
    showToast('Đã nạp dữ liệu mẫu HUST kèm 5 học phần tiêu biểu! Hãy click vào PH1110 để thử kéo thả & chọn lớp.', 'success');
    dom.workspaceSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  function downloadTemplateExcel() {
    if (typeof XLSX === 'undefined') {
      showToast('Không tìm thấy thư viện SheetJS.', 'danger');
      return;
    }
    const aoa = [window.KH_SAMPLE_HEADERS, ...window.KH_SAMPLE_ROWS];
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'TKB_Mau');
    XLSX.writeFile(wb, 'KhanhHoang_TKB_Mau.xlsx');
    showToast('Đã tải xuống file Excel mẫu KhanhHoang_TKB_Mau.xlsx!', 'success');
  }

  // =========================================================================
  // Tìm kiếm & Chọn học phần
  // =========================================================================
  function renderSelectedCourseChips() {
    if (state.selectedCourseCodes.length === 0) {
      dom.selectedCoursesWrap.innerHTML = '<span class="empty-hint">Chưa chọn học phần nào (có thể dán trực tiếp danh sách vào ô tìm kiếm phía trên)</span>';
      return;
    }

    dom.selectedCoursesWrap.innerHTML = '';
    state.selectedCourseCodes.forEach((code) => {
      const course = state.coursesMap.get(code) || state.pastedCourseMeta.get(code);
      const chip = document.createElement('span');
      chip.className = 'course-chip';
      chip.title = course ? `${code}: ${course.tenHP}` : code;
      chip.innerHTML = `
        <span class="course-chip-code">${escapeHtml(code)}</span>
        <span>${escapeHtml(course && course.tenHP ? course.tenHP : '')}</span>
        <button type="button" class="course-chip-remove" aria-label="Bỏ học phần ${escapeHtml(code)}">&times;</button>
      `;
      chip.querySelector('.course-chip-remove').addEventListener('click', () => {
        state.selectedCourseCodes = state.selectedCourseCodes.filter((c) => c !== code);
        if (state.previewCourseCode === code) state.previewCourseCode = null;
        renderSelectedCourseChips();
        if (state.activeWorkspace) renderWorkspace();
      });
      dom.selectedCoursesWrap.appendChild(chip);
    });
  }

  function updateCourseSuggestions() {
    const query = stripAccents(dom.courseSearchInput.value.trim());
    if (state.coursesMap.size === 0) {
      dom.courseSuggestions.hidden = true;
      return;
    }

    const candidates = Array.from(state.coursesMap.values()).filter((c) => {
      if (state.selectedCourseCodes.includes(c.maHP)) return false;
      if (!query) return true;
      return stripAccents(c.maHP).includes(query) || stripAccents(c.tenHP).includes(query);
    }).slice(0, 14);

    state.filteredSuggestions = candidates;
    state.suggestionIndex = candidates.length > 0 ? 0 : -1;

    if (candidates.length === 0) {
      dom.courseSuggestions.hidden = true;
      return;
    }

    dom.courseSuggestions.innerHTML = '';
    candidates.forEach((c, idx) => {
      const li = document.createElement('li');
      li.className = `suggestion-item${idx === state.suggestionIndex ? ' is-active' : ''}`;
      li.setAttribute('role', 'option');
      li.innerHTML = `
        <div>
          <span class="suggestion-code">${escapeHtml(c.maHP)}</span>
          <span>${escapeHtml(c.tenHP)}</span>
        </div>
        <span class="suggestion-meta">${c.credits ? c.credits + ' TC · ' : ''}${c.records.length} lớp</span>
      `;
      li.addEventListener('mousedown', (e) => {
        e.preventDefault();
        addSelectedCourse(c.maHP);
      });
      dom.courseSuggestions.appendChild(li);
    });
    dom.courseSuggestions.hidden = false;
  }

  function addSelectedCourse(maHP) {
    if (!state.selectedCourseCodes.includes(maHP)) {
      state.selectedCourseCodes.push(maHP);
      renderSelectedCourseChips();
      if (state.activeWorkspace) renderCourseCardsAndDrawer();
    }
    dom.courseSearchInput.value = '';
    dom.courseSuggestions.hidden = true;
  }

  // =========================================================================
  // Smart Paste: Tự động đọc & nhận diện Mã học phần / Mã lớp từ văn bản dán
  // =========================================================================
  function parsePastedCourseText(rawText) {
    const courses = new Map(); // maHP -> { maHP, tenHP, credits, matched }
    const classIds = new Set();
    const lines = String(rawText || '').split(/\r?\n/);

    const statusWords = ['thanh cong', 'that bai', 'dang ky', 'da dang ky', 'huy', 'cho duyet'];

    for (const rawLine of lines) {
      const line = rawLine.trim();
      if (!line) continue;

      // Loại bỏ chuỗi ngày dd/mm/yyyy hoặc yyyy-mm-dd trước khi dò mã lớp số
      const lineNoDates = line
        .replace(/\b\d{1,2}[/-]\d{1,2}[/-]\d{2,4}\b/g, ' ')
        .replace(/\b\d{4}[/-]\d{1,2}[/-]\d{1,2}\b/g, ' ');

      const cols = line.split(/\t+/).map((c) => c.trim()).filter(Boolean);

      // 1. Dò Mã học phần (VD: ME3060, MS3405, MSE2024, SSH1131, IT3011...)
      const courseMatches = lineNoDates.toUpperCase().match(/\b[A-Z]{2,5}\d{3,4}[A-Z0-9]?\b/g) || [];
      // 2. Dò Mã lớp (5-7 chữ số, VD: 164365, 150101)
      const classMatches = lineNoDates.match(/\b\d{5,7}\b/g) || [];

      classMatches.forEach((cid) => classIds.add(cid));

      // Tìm tên học phần & số tín chỉ trên dòng dạng bảng tab
      let guessedName = '';
      let guessedCredits = 0;
      if (cols.length >= 2) {
        for (const col of cols) {
          if (/^[A-Z]{2,5}\d{3,4}[A-Z0-9]?$/i.test(col)) continue;
          if (/^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(col)) continue;
          if (/^\d+(?:\.\d+)?$/.test(col)) {
            const num = parseFloat(col);
            if (num > 0 && num <= 12 && !guessedCredits) guessedCredits = num;
            continue;
          }
          if (statusWords.includes(stripAccents(col))) continue;
          if (!guessedName && col.length >= 3) {
            guessedName = col;
          }
        }
      }

      courseMatches.forEach((code) => {
        const existing = state.coursesMap.get(code);
        if (!courses.has(code)) {
          courses.set(code, {
            maHP: code,
            tenHP: existing ? existing.tenHP : guessedName,
            credits: existing ? existing.credits : guessedCredits,
            matched: Boolean(existing)
          });
        }
      });
    }

    // Nếu người dùng dán Mã lớp đã có trong file TKB -> tự nhận diện luôn Mã HP tương ứng
    const matchedClassRecords = [];
    classIds.forEach((cid) => {
      const found = state.allRecords.filter((r) => r.maLop === cid);
      if (found.length > 0) {
        found.forEach((r) => matchedClassRecords.push(r));
        const first = found[0];
        if (!courses.has(first.maHP)) {
          courses.set(first.maHP, {
            maHP: first.maHP,
            tenHP: first.tenHP,
            credits: first.credits,
            matched: true
          });
        }
      }
    });

    return {
      courses: Array.from(courses.values()),
      classIds: Array.from(classIds),
      matchedClassRecords
    };
  }

  function updatePastePreview() {
    const parsed = parsePastedCourseText(dom.pasteInputTextarea.value);
    const total = parsed.courses.length + parsed.classIds.length;
    if (total === 0) {
      dom.pastePreviewWrap.hidden = true;
      dom.pastePlaceClassWrap.hidden = true;
      return;
    }

    dom.pastePreviewWrap.hidden = false;
    const matchedCount = parsed.courses.filter((c) => c.matched).length;
    dom.pastePreviewSummary.textContent = `Nhận diện được ${parsed.courses.length} mã học phần${state.coursesMap.size ? ` (${matchedCount} mã có trong file TKB)` : ''} và ${parsed.classIds.length} mã lớp:`;

    dom.pastePreviewList.innerHTML = '';
    parsed.courses.forEach((c) => {
      const badge = document.createElement('span');
      badge.className = `paste-badge${c.matched ? ' is-matched' : ''}`;
      badge.innerHTML = `<span class="paste-badge-code">${escapeHtml(c.maHP)}</span>${c.tenHP ? `<span>${escapeHtml(c.tenHP)}</span>` : ''}${c.matched ? '<span>✓</span>' : ''}`;
      dom.pastePreviewList.appendChild(badge);
    });

    parsed.classIds.forEach((cid) => {
      const hasInTkb = state.allRecords.some((r) => r.maLop === cid);
      const badge = document.createElement('span');
      badge.className = 'paste-badge is-class';
      badge.innerHTML = `<span class="paste-badge-code">Lớp ${escapeHtml(cid)}</span>${hasInTkb ? '<span>✓</span>' : ''}`;
      dom.pastePreviewList.appendChild(badge);
    });

    dom.pastePlaceClassWrap.hidden = parsed.matchedClassRecords.length === 0;
  }

  function applyParsedPaste(rawText, placeClasses = true) {
    const parsed = parsePastedCourseText(rawText);
    if (parsed.courses.length === 0 && parsed.classIds.length === 0) {
      showToast('Không nhận diện được Mã học phần hay Mã lớp nào trong văn bản vừa dán.', 'warning');
      return false;
    }

    let addedCourses = 0;
    parsed.courses.forEach((c) => {
      if (c.tenHP || c.credits) {
        state.pastedCourseMeta.set(c.maHP, { tenHP: c.tenHP, credits: c.credits });
      }
      if (!state.selectedCourseCodes.includes(c.maHP)) {
        state.selectedCourseCodes.push(c.maHP);
        addedCourses++;
      }
    });

    let placedCount = 0;
    if (placeClasses && parsed.matchedClassRecords.length > 0) {
      state.activeWorkspace = true;
      state.isFinalized = false;
      parsed.matchedClassRecords.forEach((rec) => {
        if (!isRecordScheduled(rec)) {
          state.scheduledItems.push({ ...rec, weeksSet: new Set(rec.weeksSet) });
          placedCount++;
        }
      });
    }

    renderAll();

    const parts = [];
    if (addedCourses > 0) parts.push(`${addedCourses} học phần mới`);
    else if (parsed.courses.length > 0) parts.push(`${parsed.courses.length} học phần đã có sẵn`);
    if (placedCount > 0) parts.push(`đã đặt ${placedCount} buổi học lên bảng`);

    showToast(`Đã nhận diện: ${parts.join(', ')}.`, 'success');
    return true;
  }

  // =========================================================================
  // Thêm / Xóa lớp học trên Thời Khóa Biểu
  // =========================================================================
  function isRecordScheduled(rec) {
    return state.scheduledItems.some((item) => item.uid === rec.uid);
  }

  function addClassRecordToSchedule(rec) {
    if (state.isFinalized) {
      showToast('Lịch đang được cố định. Nhấn "Mở khóa chỉnh sửa" để thay đổi.', 'warning');
      return;
    }

    const toAdd = [rec];

    if (state.autoCompanion) {
      // 1. Thêm các buổi khác cùng Mã lớp (ví dụ môn học 2 buổi/tuần)
      const sameClassSessions = state.allRecords.filter(
        (r) => r.maLop === rec.maLop && r.uid !== rec.uid
      );
      sameClassSessions.forEach((s) => toAdd.push(s));

      // 2. Thêm lớp kèm (Mã lớp kèm khác Mã lớp)
      if (rec.maLopKem && rec.maLopKem !== rec.maLop) {
        const companionSessions = state.allRecords.filter((r) => r.maLop === rec.maLopKem);
        companionSessions.forEach((c) => toAdd.push(c));
      }
    }

    let addedCount = 0;
    let conflictCount = 0;

    toAdd.forEach((candidate) => {
      if (isRecordScheduled(candidate)) return;
      const hasConflict = state.scheduledItems.some((existing) => itemsConflict(existing, candidate));
      if (hasConflict) conflictCount++;
      state.scheduledItems.push({
        ...candidate,
        weeksSet: new Set(candidate.weeksSet)
      });
      if (candidate.day === 8 && !state.showSunday) {
        state.showSunday = true;
        dom.showSundayToggle.checked = true;
      }
      addedCount++;
    });

    if (addedCount === 0) {
      showToast(`Lớp ${rec.maLop} (${rec.tenHP}) đã có trên bảng rồi.`, 'info');
      return;
    }

    // Tắt preview sau khi đã chọn lớp để bảng sạch sẽ
    state.previewCourseCode = null;
    renderWorkspace();

    if (conflictCount > 0) {
      showToast(`Đã thêm ${addedCount} buổi học (${rec.maLop}). Lưu ý: có trùng khung giờ & tuần học!`, 'warning');
    } else if (addedCount > 1) {
      showToast(`Đã thêm lớp ${rec.maLop} cùng ${addedCount - 1} buổi / lớp kèm liên quan!`, 'success');
    } else {
      showToast(`Đã thêm lớp ${rec.maLop} — ${rec.tenHP} (${rec.loaiLop}).`, 'success');
    }
  }

  function removeScheduledItem(uid) {
    const idx = state.scheduledItems.findIndex((i) => i.uid === uid);
    if (idx === -1) return;
    const removed = state.scheduledItems[idx];
    state.scheduledItems.splice(idx, 1);
    renderWorkspace();

    showToast(`Đã xóa lớp ${removed.maLop} (${removed.tenHP}).`, 'info', {
      label: 'Hoàn tác',
      onClick: () => {
        if (!isRecordScheduled(removed)) {
          state.scheduledItems.push(removed);
          renderWorkspace();
        }
      }
    });
  }

  // =========================================================================
  // Hiển thị Dải thẻ học phần & Ngăn kéo bên trái
  // =========================================================================
  function getPickedTypesForCourse(maHP) {
    const types = new Set();
    state.scheduledItems.forEach((item) => {
      if (item.maHP === maHP) types.add(item.loaiLop || 'Lớp');
    });
    return Array.from(types);
  }

  function createCourseCardElement(maHP, isDrawer = false) {
    const course = state.coursesMap.get(maHP);
    const records = getFilteredRecordsForCourse(maHP);
    const pickedTypes = getPickedTypesForCourse(maHP);
    const isPreviewing = state.previewCourseCode === maHP;
    const isExpanded = !isDrawer && state.expandedCourses.has(maHP);

    const card = document.createElement('div');
    card.className = `course-card${isPreviewing ? ' is-previewing' : ''}`;

    const head = document.createElement('div');
    head.className = 'course-card-head';
    head.draggable = true;
    head.title = course
      ? `${course.tenHP}${course.khoiLuong ? ` (Khối lượng: ${course.khoiLuong})` : ''} — Click hoặc kéo thả vào bảng`
      : maHP;

    head.innerHTML = `
      <div class="course-card-main">
        <div class="course-card-title">
          <span class="course-card-code">${escapeHtml(maHP)}:</span>
          <span>${escapeHtml(course ? course.tenHP : maHP)}</span>
        </div>
        <div class="course-card-sub">
          <span>${records.length} buổi${course && course.credits ? ` · ${course.credits} TC` : ''}</span>
          <span class="status-badge ${pickedTypes.length ? 'is-picked' : 'is-unpicked'}">
            ${pickedTypes.length ? `Đã chọn: ${escapeHtml(pickedTypes.join(' '))}` : 'Chưa chọn'}
          </span>
        </div>
      </div>
    `;

    // Click để bật/tắt khung giờ gợi ý trên bảng
    head.addEventListener('click', (e) => {
      if (e.target.closest('.course-expand-btn')) return;
      if (records.length === 0) {
        showToast(`Không có lớp nào của ${maHP} thuộc chương trình "${state.programFilter}". Thử đổi sang "Tất cả chương trình".`, 'warning');
        return;
      }
      state.previewCourseCode = state.previewCourseCode === maHP ? null : maHP;
      if (isDrawer) closeDrawer();
      renderWorkspace();
    });

    // Kéo thả HTML5
    head.addEventListener('dragstart', (e) => {
      e.dataTransfer.setData('text/plain', maHP);
      e.dataTransfer.effectAllowed = 'copy';
      if (records.length > 0 && state.previewCourseCode !== maHP) {
        state.previewCourseCode = maHP;
        renderTimetableGrid();
      }
    });

    if (!isDrawer) {
      const expandBtn = document.createElement('button');
      expandBtn.type = 'button';
      expandBtn.className = 'course-expand-btn';
      expandBtn.setAttribute('aria-expanded', String(isExpanded));
      expandBtn.title = 'Xem danh sách các lớp mở của học phần này';
      expandBtn.innerHTML = `<svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>`;
      expandBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (state.expandedCourses.has(maHP)) state.expandedCourses.delete(maHP);
        else state.expandedCourses.add(maHP);
        renderCourseCardsAndDrawer();
      });
      head.appendChild(expandBtn);
    }

    card.appendChild(head);

    if (isExpanded) {
      const list = document.createElement('div');
      list.className = 'course-class-list';
      if (records.length === 0) {
        list.innerHTML = '<div class="empty-hint">Không có lớp nào trong chương trình đang lọc.</div>';
      } else {
        records.forEach((rec) => {
          const selected = isRecordScheduled(rec);
          const item = document.createElement('div');
          item.className = `course-class-item${selected ? ' is-selected' : ''}`;
          item.innerHTML = `
            <div class="class-item-info">
              <div><span class="class-item-id">${escapeHtml(rec.maLop)}</span> (${escapeHtml(rec.loaiLop)})</div>
              <div class="class-item-meta">${dayLabel(rec.day)}, ${escapeHtml(rec.timeText)}${rec.phong ? ` · ${escapeHtml(rec.phong)}` : ''}${rec.tuan ? ` · Tuần ${escapeHtml(rec.tuan)}` : ''}</div>
            </div>
            <div class="class-item-actions">
              <button type="button" class="mini-icon-btn btn-info" title="Xem toàn bộ thông tin lớp">i</button>
              <button type="button" class="mini-icon-btn btn-pick" title="${selected ? 'Xóa khỏi lịch' : 'Thêm vào lịch'}">${selected ? '✓' : '+'}</button>
            </div>
          `;
          item.querySelector('.btn-info').addEventListener('click', () => openDetailModal(rec));
          item.querySelector('.btn-pick').addEventListener('click', () => {
            if (selected) removeScheduledItem(rec.uid);
            else addClassRecordToSchedule(rec);
          });
          list.appendChild(item);
        });
      }
      card.appendChild(list);
    }

    return card;
  }

  function renderCourseCardsAndDrawer() {
    dom.courseStrip.innerHTML = '';
    dom.drawerCourseList.innerHTML = '';

    // Gộp cả học phần đã chọn trong ô tìm kiếm lẫn học phần có lớp thủ công trên bảng
    const codes = new Set(state.selectedCourseCodes);
    state.scheduledItems.forEach((item) => {
      if (!state.coursesMap.has(item.maHP)) {
        state.coursesMap.set(item.maHP, {
          maHP: item.maHP,
          tenHP: item.tenHP,
          khoiLuong: item.khoiLuong,
          credits: item.credits,
          records: [item]
        });
      }
      codes.add(item.maHP);
    });

    if (codes.size === 0) {
      dom.courseStrip.innerHTML = '<div class="empty-hint">Chưa có học phần nào. Hãy chọn học phần phía trên hoặc nhấn "Thêm lớp thủ công".</div>';
      dom.drawerCourseList.innerHTML = '<div class="empty-hint">Chưa có học phần nào.</div>';
      return;
    }

    codes.forEach((code) => {
      dom.courseStrip.appendChild(createCourseCardElement(code, false));
      dom.drawerCourseList.appendChild(createCourseCardElement(code, true));
    });
  }

  // =========================================================================
  // Thống kê trực tiếp (Tín chỉ, Số lớp, Cảnh báo trùng lịch)
  // =========================================================================
  function computeConflictSet() {
    const conflictedUids = new Set();
    for (let i = 0; i < state.scheduledItems.length; i++) {
      for (let j = i + 1; j < state.scheduledItems.length; j++) {
        if (itemsConflict(state.scheduledItems[i], state.scheduledItems[j])) {
          conflictedUids.add(state.scheduledItems[i].uid);
          conflictedUids.add(state.scheduledItems[j].uid);
        }
      }
    }
    return conflictedUids;
  }

  function updateStats(conflictedUids) {
    // Tính tổng tín chỉ theo từng Mã HP duy nhất (không cộng trùng LT và BT)
    const creditsByCourse = new Map();
    const uniqueClassIds = new Set();

    state.scheduledItems.forEach((item) => {
      uniqueClassIds.add(item.maLop);
      const prev = creditsByCourse.get(item.maHP) || 0;
      if (item.credits > prev) creditsByCourse.set(item.maHP, item.credits);
    });

    let totalCredits = 0;
    creditsByCourse.forEach((c) => {
      totalCredits += c;
    });

    dom.statCredits.textContent = Number.isInteger(totalCredits) ? String(totalCredits) : totalCredits.toFixed(1);
    dom.statClasses.textContent = String(uniqueClassIds.size);

    if (conflictedUids.size > 0) {
      dom.statConflictPill.hidden = false;
      dom.statConflicts.textContent = String(conflictedUids.size);
    } else {
      dom.statConflictPill.hidden = true;
    }
  }

  // =========================================================================
  // Vẽ Bảng Thời Khóa Biểu (Trục thời gian liên tục tỷ lệ thực)
  // =========================================================================
  function getTimeBounds() {
    let minM = 6 * 60 + 45;
    let maxM = 17 * 60 + 45;

    const allOnGrid = [...state.scheduledItems];
    if (state.previewCourseCode) {
      allOnGrid.push(...getFilteredRecordsForCourse(state.previewCourseCode));
    }

    allOnGrid.forEach((item) => {
      if (item.startMin < minM) minM = Math.max(0, item.startMin - 15);
      if (item.endMin > maxM) maxM = Math.min(23 * 60 + 55, item.endMin + 15);
    });

    return { minM, maxM };
  }

  function renderTimetableGrid() {
    const days = state.showSunday ? [2, 3, 4, 5, 6, 7, 8] : [2, 3, 4, 5, 6, 7];
    dom.timetableGridWrap.style.setProperty('--day-count', String(days.length));

    // 1. Header Thứ 2..7 (CN)
    dom.timetableHeader.innerHTML = `<div class="timetable-corner">Giờ</div>`;
    days.forEach((d) => {
      const cell = document.createElement('div');
      cell.className = 'day-header-cell';
      cell.textContent = d === 8 ? 'CN' : `Thứ ${d}`;
      dom.timetableHeader.appendChild(cell);
    });

    // 2. Tính chiều cao theo slider (2..10 -> 0.52..2.2 px/phút)
    const pxPerMin = 0.25 + state.heightScale * 0.21;
    const { minM, maxM } = getTimeBounds();
    const padTop = 18;
    const padBottom = 22;
    const totalHeight = Math.round((maxM - minM) * pxPerMin + padTop + padBottom);

    const minToY = (m) => padTop + (m - minM) * pxPerMin;

    dom.timeAxis.style.height = `${totalHeight}px`;
    dom.dayColumns.style.height = `${totalHeight}px`;

    // 3. Trục thời gian & Đường kẻ ngang
    const activeTimes = new Set();
    state.scheduledItems.forEach((item) => {
      activeTimes.add(item.startMin);
      activeTimes.add(item.endMin);
    });

    const tickSet = new Set(STANDARD_TICKS.filter((t) => t >= minM && t <= maxM));
    activeTimes.forEach((t) => tickSet.add(t));
    const sortedTicks = Array.from(tickSet).sort((a, b) => a - b);

    dom.timeAxis.innerHTML = '';
    dom.dayColumns.innerHTML = '';

    let lastRenderedY = -999;
    sortedTicks.forEach((t) => {
      const y = minToY(t);
      const isActive = activeTimes.has(t);

      // Đường kẻ ngang trên lưới
      const line = document.createElement('div');
      line.className = `grid-hour-line${isActive ? ' is-major' : ''}`;
      line.style.top = `${y}px`;
      dom.dayColumns.appendChild(line);

      // Tránh đè chữ trên trục thời gian nếu 2 mốc sát nhau
      if (y - lastRenderedY >= 15 || (isActive && y - lastRenderedY >= 11)) {
        const tick = document.createElement('div');
        tick.className = `time-tick${isActive ? ' is-active-tick' : ''}`;
        tick.style.top = `${y}px`;
        tick.textContent = `${formatMinHHMM(t, false)}-`;
        dom.timeAxis.appendChild(tick);
        lastRenderedY = y;
      }
    });

    // 4. Tạo các cột ngày
    const colMap = new Map();
    days.forEach((d) => {
      const col = document.createElement('div');
      col.className = 'day-col';
      col.dataset.day = String(d);
      dom.dayColumns.appendChild(col);
      colMap.set(d, col);
    });

    // 5. Render các thẻ lớp đã chọn
    const conflictedUids = computeConflictSet();
    updateStats(conflictedUids);

    state.scheduledItems.forEach((item) => {
      const col = colMap.get(item.day);
      if (!col) return;

      const top = minToY(item.startMin);
      const height = Math.max(46, (item.endMin - item.startMin) * pxPerMin);
      const isConflict = conflictedUids.has(item.uid);

      const card = document.createElement('article');
      card.className = `class-card${isConflict ? ' is-conflict' : ''}${state.isFinalized ? ' is-locked' : ''}${item.color ? ' is-custom-color' : ''}`;
      card.style.top = `${top}px`;
      card.style.height = `${height}px`;
      if (item.color) {
        card.style.background = item.color;
      } else {
        const pal = getCourseEventPalette(item.maHP);
        const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
        card.style.setProperty('--ev-bg', isDark ? pal.darkBg : pal.lightBg);
        card.style.setProperty('--ev-border', isDark ? pal.darkBorder : pal.lightBorder);
        card.style.setProperty('--ev-accent', isDark ? pal.darkAccent : pal.lightAccent);
        card.style.setProperty('--ev-ink', isDark ? pal.darkInk : pal.lightInk);
      }
      if (item.nudge) {
        card.style.transform = `translateX(${item.nudge}%)`;
      }

      const companionHtml =
        item.maLopKem && item.maLopKem !== item.maLop
          ? `<span>, Kèm:</span><button type="button" class="code-pill btn-copy-companion" title="Copy mã lớp kèm">${escapeHtml(item.maLopKem)}</button>`
          : '';

      const roomParts = [];
      if (item.phong) roomParts.push(`Phòng: ${item.phong}`);
      if (item.tuan) roomParts.push(`Tuần ${item.tuan}`);
      const roomLine = roomParts.join(' · ');

      card.innerHTML = `
        <button type="button" class="card-remove-btn" title="Xóa lớp khỏi lịch" aria-label="Xóa lớp ${escapeHtml(item.maLop)}">&times;</button>
        <button type="button" class="card-title-btn" title="Nhấn để xem toàn bộ thông tin lớp">${escapeHtml(item.tenHP)} (${escapeHtml(item.loaiLop)})</button>
        <div class="card-codes-row">
          <span>Mã lớp:</span>
          <button type="button" class="code-pill btn-copy-id" title="Nhấn để copy mã lớp ${escapeHtml(item.maLop)}">${escapeHtml(item.maLop)} ✓</button>
          ${companionHtml}
        </div>
        ${roomLine ? `<div class="card-room-line">${escapeHtml(roomLine)}</div>` : ''}
        ${isConflict ? '<div class="card-conflict-tag">Trùng lịch</div>' : ''}
        <div class="card-toolbar">
          <div class="card-tool-group">
            <button type="button" class="card-tool-btn btn-color" title="Đổi màu thẻ lớp" aria-label="Đổi màu">
              <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><path d="m2 22 1-1h3l9-9"/><path d="M3 21v-3l9-9"/><path d="m15 6 3.4-3.4a2.1 2.1 0 1 1 3 3L18 9l.4.4a2.1 2.1 0 1 1-3 3l-3.8-3.8a2.1 2.1 0 1 1 3-3l.4.4Z"/></svg>
            </button>
          </div>
          <div class="card-tool-group">
            <button type="button" class="card-tool-btn btn-nudge-left" title="Dịch sang trái">←</button>
            <button type="button" class="card-tool-btn btn-nudge-reset" title="Nháy đúp để về vị trí cũ">⊙</button>
            <button type="button" class="card-tool-btn btn-nudge-right" title="Dịch sang phải">→</button>
          </div>
        </div>
      `;

      card.querySelector('.card-remove-btn').addEventListener('click', (e) => {
        e.stopPropagation();
        removeScheduledItem(item.uid);
      });

      card.querySelector('.card-title-btn').addEventListener('click', (e) => {
        e.stopPropagation();
        openDetailModal(item);
      });

      card.querySelector('.btn-copy-id').addEventListener('click', (e) => {
        e.stopPropagation();
        copyText(item.maLop, `Đã copy mã lớp ${item.maLop} (${item.tenHP})!`);
      });

      const compBtn = card.querySelector('.btn-copy-companion');
      if (compBtn) {
        compBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          copyText(item.maLopKem, `Đã copy mã lớp kèm ${item.maLopKem}!`);
        });
      }

      card.querySelector('.btn-color').addEventListener('click', (e) => {
        e.stopPropagation();
        openColorPopover(item.uid, e.currentTarget);
      });

      card.querySelector('.btn-nudge-left').addEventListener('click', (e) => {
        e.stopPropagation();
        item.nudge = Math.max(-45, (item.nudge || 0) - 15);
        card.style.transform = `translateX(${item.nudge}%)`;
      });

      card.querySelector('.btn-nudge-right').addEventListener('click', (e) => {
        e.stopPropagation();
        item.nudge = Math.min(45, (item.nudge || 0) + 15);
        card.style.transform = `translateX(${item.nudge}%)`;
      });

      card.querySelector('.btn-nudge-reset').addEventListener('dblclick', (e) => {
        e.stopPropagation();
        item.nudge = 0;
        card.style.transform = '';
      });

      col.appendChild(card);
    });

    // 6. Render các khung giờ gợi ý màu xanh nếu đang xem trước 1 học phần
    if (state.previewCourseCode && !state.isFinalized) {
      const candidates = getFilteredRecordsForCourse(state.previewCourseCode);
      // Nhóm các lớp trùng khung giờ (day, startMin, endMin)
      const slotGroups = new Map();
      candidates.forEach((rec) => {
        const key = `${rec.day}_${rec.startMin}_${rec.endMin}`;
        if (!slotGroups.has(key)) slotGroups.set(key, []);
        slotGroups.get(key).push(rec);
      });

      slotGroups.forEach((group) => {
        const first = group[0];
        const col = colMap.get(first.day);
        if (!col) return;

        const top = minToY(first.startMin);
        const height = Math.max(40, (first.endMin - first.startMin) * pxPerMin);
        const typesLabel = Array.from(new Set(group.map((g) => g.loaiLop))).join(', ');

        const block = document.createElement('button');
        block.type = 'button';
        block.className = 'preview-block';
        block.style.top = `${top}px`;
        block.style.height = `${height}px`;
        block.innerHTML = `
          <div class="preview-title">(${escapeHtml(typesLabel)}) ${escapeHtml(first.tenHP)}</div>
          <div class="preview-meta">${group.length > 1 ? `${group.length} lớp trùng giờ · Click để chọn` : `Mã lớp ${escapeHtml(first.maLop)} · ${escapeHtml(first.phong || first.timeText)}`}</div>
        `;

        block.addEventListener('click', () => {
          if (group.length === 1) {
            addClassRecordToSchedule(group[0]);
          } else {
            openConflictPickerModal(group);
          }
        });

        col.appendChild(block);
      });
    }
  }

  function renderFinalizedBox() {
    if (!state.isFinalized) {
      dom.finalizedBox.hidden = true;
      return;
    }
    const uniqueCodes = Array.from(new Set(state.scheduledItems.map((i) => i.maLop)));
    dom.finalizedBox.hidden = false;
    dom.finalizedCodesText.textContent = uniqueCodes.length > 0 ? uniqueCodes.join(',') : '(Chưa có lớp nào)';
    dom.finalizedSummaryNote.textContent = `Đã cố định ${uniqueCodes.length} mã lớp (${dom.statCredits.textContent} tín chỉ). Sao chép chuỗi bên dưới để dán vào cổng đăng ký.`;
  }

  function renderWorkspace() {
    dom.workspaceSection.hidden = !state.activeWorkspace;
    dom.drawerTriggerBtn.hidden = !state.activeWorkspace;
    if (!state.activeWorkspace) return;
    renderCourseCardsAndDrawer();
    renderTimetableGrid();
    renderFinalizedBox();
  }

  function renderAll() {
    renderSelectedCourseChips();
    renderWorkspace();
    renderSavedPlansQuickList();
  }

  // =========================================================================
  // Modals: Chọn lớp trùng giờ, Chi tiết lớp, Thêm thủ công, Màu sắc
  // =========================================================================
  function openModal(el) {
    el.hidden = false;
  }

  function closeModal(el) {
    el.hidden = true;
  }

  function openConflictPickerModal(candidates) {
    dom.conflictModalTbody.innerHTML = '';
    candidates.forEach((rec) => {
      const tr = document.createElement('tr');
      const seatText = rec.sldk || rec.slMax ? `${rec.sldk || '0'}/${rec.slMax || '?'}` : '—';
      tr.innerHTML = `
        <td><code>${escapeHtml(rec.maLop)}</code></td>
        <td><code>${escapeHtml(rec.maLopKem || '—')}</code></td>
        <td><strong>${escapeHtml(rec.loaiLop)}</strong></td>
        <td>${escapeHtml(rec.tenHP)}</td>
        <td>${dayLabel(rec.day)}, ${escapeHtml(rec.timeText)}</td>
        <td>${escapeHtml(rec.phong || '—')}</td>
        <td>${escapeHtml(rec.tuan || '—')}</td>
        <td>${escapeHtml(seatText)}</td>
        <td>${escapeHtml(rec.ghiChu || '—')}</td>
        <td><button type="button" class="btn btn-primary btn-xs btn-choose-row">Chọn</button></td>
      `;
      tr.querySelector('.btn-choose-row').addEventListener('click', () => {
        closeModal(dom.conflictModal);
        addClassRecordToSchedule(rec);
      });
      dom.conflictModalTbody.appendChild(tr);
    });
    openModal(dom.conflictModal);
  }

  function openDetailModal(rec) {
    dom.detailModalTitle.textContent = `${rec.tenHP} — Mã lớp ${rec.maLop} (${rec.loaiLop})`;
    dom.detailModalGrid.innerHTML = '';

    const entries = rec.raw && Object.keys(rec.raw).length > 0
      ? Object.entries(rec.raw)
      : [
          ['Mã HP', rec.maHP],
          ['Tên HP', rec.tenHP],
          ['Mã lớp', rec.maLop],
          ['Mã lớp kèm', rec.maLopKem || '—'],
          ['Loại lớp', rec.loaiLop],
          ['Thứ', dayLabel(rec.day)],
          ['Thời gian', rec.timeText],
          ['Phòng', rec.phong || '—'],
          ['Tuần', rec.tuan || '—'],
          ['Khối lượng', rec.khoiLuong || `${rec.credits} TC`],
          ['Ghi chú', rec.ghiChu || '—']
        ];

    entries.forEach(([k, v]) => {
      if (k === 'color' || k === 'nudge') return;
      const box = document.createElement('div');
      box.className = 'detail-item';
      box.innerHTML = `<dt>${escapeHtml(k)}</dt><dd>${escapeHtml(v || '—')}</dd>`;
      dom.detailModalGrid.appendChild(box);
    });
    openModal(dom.detailModal);
  }

  function initColorSwatches() {
    dom.colorSwatches.innerHTML = '';
    COLOR_PRESETS.forEach((preset) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'swatch-btn';
      btn.style.background = preset.gradient;
      btn.title = preset.name;
      btn.addEventListener('click', () => {
        applyColorToActiveCard(preset.gradient);
      });
      dom.colorSwatches.appendChild(btn);
    });
  }

  function openColorPopover(uid, anchorBtn) {
    state.activeColorUid = uid;
    const rect = anchorBtn.getBoundingClientRect();
    const pop = dom.colorPopover;
    pop.hidden = false;
    const left = Math.min(window.innerWidth - 246, Math.max(12, rect.left));
    const top = Math.min(window.innerHeight - 190, rect.bottom + 8);
    pop.style.left = `${left}px`;
    pop.style.top = `${top}px`;
  }

  function closeColorPopover() {
    dom.colorPopover.hidden = true;
    state.activeColorUid = null;
  }

  function applyColorToActiveCard(colorCss) {
    if (!state.activeColorUid) return;
    const item = state.scheduledItems.find((i) => i.uid === state.activeColorUid);
    if (item) {
      item.color = colorCss;
      renderTimetableGrid();
    }
    closeColorPopover();
  }

  // =========================================================================
  // Thêm lớp thủ công
  // =========================================================================
  function handleManualFormSubmit(e) {
    e.preventDefault();
    const fd = new FormData(dom.manualClassForm);
    const maHP = String(fd.get('maHP') || '').trim().toUpperCase();
    const tenHP = String(fd.get('tenHP') || '').trim();
    const maLop = String(fd.get('maLop') || '').trim() || String(Math.floor(100000 + Math.random() * 899999));
    const loaiLop = String(fd.get('loaiLop') || 'LT+BT');
    const day = Number(fd.get('thu'));
    const tinChi = parseFloat(String(fd.get('tinChi') || '0')) || 0;
    const startMin = parseClockToMin(fd.get('startTime'));
    const endMin = parseClockToMin(fd.get('endTime'));
    const phong = String(fd.get('phong') || '').trim();
    const tuan = String(fd.get('tuan') || '2-18').trim();
    const ghiChu = String(fd.get('ghiChu') || '').trim();

    if (startMin == null || endMin == null || endMin <= startMin) {
      showToast('Giờ kết thúc phải lớn hơn giờ bắt đầu.', 'warning');
      return;
    }

    const timeText = `${formatMinHHMM(startMin, false)}-${formatMinHHMM(endMin, false)}`;
    const rec = {
      uid: `manual_${maLop}_${Date.now()}`,
      maLop,
      maLopKem: maLop,
      maHP,
      tenHP,
      loaiLop,
      day,
      startMin,
      endMin,
      timeText,
      phong,
      tuan,
      weeksSet: parseWeeksSet(tuan),
      khoiLuong: `${tinChi} TC`,
      credits: tinChi,
      maQL: 'Thủ công',
      sldk: '',
      slMax: '',
      ghiChu,
      buoiSo: '1',
      color: '',
      nudge: 0,
      raw: {
        Mã_HP: maHP,
        Tên_HP: tenHP,
        Mã_lớp: maLop,
        Loại_lớp: loaiLop,
        Thứ: day === 8 ? 'CN' : String(day),
        Thời_gian: timeText,
        Phòng: phong,
        Tuần: tuan,
        Khối_lượng: `${tinChi} TC`,
        Ghi_chú: ghiChu
      }
    };

    state.allRecords.push(rec);
    rebuildCoursesIndex();
    if (!state.selectedCourseCodes.includes(maHP)) {
      state.selectedCourseCodes.push(maHP);
    }
    state.activeWorkspace = true;
    state.isFinalized = false;
    if (day === 8) {
      state.showSunday = true;
      dom.showSundayToggle.checked = true;
    }
    state.scheduledItems.push({ ...rec, weeksSet: new Set(rec.weeksSet) });

    closeModal(dom.manualModal);
    dom.manualClassForm.reset();
    renderAll();
    showToast(`Đã thêm lớp thủ công ${tenHP} (${dayLabel(day)}, ${timeText}).`, 'success');
    dom.workspaceSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }

  // =========================================================================
  // Xếp lịch tự động không trùng giờ (Backtracking + Xếp hạng tối ưu)
  // =========================================================================
  function buildCourseBundles(maHP, prefs) {
    const records = getFilteredRecordsForCourse(maHP);
    if (records.length === 0) return [];

    // Gom theo maLop (một lớp có thể học nhiều buổi)
    const byClassId = new Map();
    records.forEach((r) => {
      if (!byClassId.has(r.maLop)) byClassId.set(r.maLop, []);
      byClassId.get(r.maLop).push(r);
    });

    const passesPrefs = (sessions) => {
      for (const s of sessions) {
        if (prefs.noEarlyMorning && s.startMin < 8 * 60) return false;
        const isMorning = s.startMin < 12 * 60;
        const isAfternoon = s.endMin > 12 * 60;
        if (isMorning && prefs.offSlots.has(`${s.day}_morning`)) return false;
        if (isAfternoon && prefs.offSlots.has(`${s.day}_afternoon`)) return false;
      }
      return true;
    };

    const classEntries = Array.from(byClassId.values());
    const hasBT = classEntries.some((list) => list[0].loaiLop.toUpperCase() === 'BT');
    const hasLT = classEntries.some((list) => list[0].loaiLop.toUpperCase() === 'LT');
    const bundles = [];

    if (hasLT && hasBT) {
      // Ghép BT với lớp LT kèm tương ứng (hoặc mọi lớp LT nếu không ghi mã kèm)
      const ltLists = classEntries.filter((l) => l[0].loaiLop.toUpperCase() === 'LT');
      const btLists = classEntries.filter((l) => l[0].loaiLop.toUpperCase() === 'BT');
      btLists.forEach((bt) => {
        const compId = bt[0].maLopKem;
        const matchingLTs = compId && byClassId.has(compId) && compId !== bt[0].maLop
          ? [byClassId.get(compId)]
          : ltLists;
        matchingLTs.forEach((lt) => {
          const combined = [...lt, ...bt];
          if (passesPrefs(combined)) bundles.push(combined);
        });
      });
    } else {
      classEntries.forEach((sessions) => {
        if (passesPrefs(sessions)) bundles.push(sessions);
      });
    }

    // Lọc bỏ tổ hợp tự xung đột nội bộ
    return bundles.filter((bundle) => {
      for (let i = 0; i < bundle.length; i++) {
        for (let j = i + 1; j < bundle.length; j++) {
          if (itemsConflict(bundle[i], bundle[j])) return false;
        }
      }
      return true;
    });
  }

  function hasScheduleConflict(a, b, prefs) {
    if (a.day !== b.day) return false;
    // Kiểm tra 2 lớp sát giờ nhau (0 phút nghỉ giữa giờ)
    if (prefs.noBackToBack && (a.endMin === b.startMin || b.endMin === a.startMin)) {
      if (!prefs.allowAltWeeks || weeksOverlap(a.weeksSet, b.weeksSet)) {
        return true;
      }
    }
    if (a.endMin <= b.startMin || b.endMin <= a.startMin) return false;
    if (prefs.allowAltWeeks) {
      return weeksOverlap(a.weeksSet, b.weeksSet);
    }
    return true;
  }

  function runAutoSchedule() {
    if (state.selectedCourseCodes.length === 0) {
      dom.autoStatusText.textContent = 'Bạn chưa chọn học phần nào. Hãy chọn ít nhất 1 học phần ở bước trên trước.';
      dom.autoResultsList.innerHTML = '';
      return;
    }

    const offSlots = new Set();
    dom.sessionOffGrid.querySelectorAll('input[type="checkbox"]:checked').forEach((cb) => {
      offSlots.add(`${cb.dataset.offDay}_${cb.dataset.offPeriod}`);
    });

    const prefs = {
      noEarlyMorning: dom.prefNoEarlyMorning.checked,
      allowAltWeeks: dom.prefAllowAltWeeks.checked,
      noBackToBack: dom.prefNoBackToBack.checked,
      minDays: dom.prefMinDays.checked,
      keepPinned: dom.prefKeepPinned.checked,
      maxSolutions: parseInt(dom.autoLimitSelect.value, 10) || 50,
      offSlots
    };

    const pinnedItems = prefs.keepPinned
      ? state.scheduledItems.map((i) => ({ ...i, weeksSet: new Set(i.weeksSet) }))
      : [];
    const pinnedCourses = new Set(pinnedItems.map((i) => i.maHP));
    const targetCodes = state.selectedCourseCodes.filter((c) => !pinnedCourses.has(c));

    if (targetCodes.length === 0 && pinnedItems.length > 0) {
      dom.autoStatusText.textContent = 'Tất cả học phần đã chọn đều đang được giữ trên bảng.';
      dom.autoResultsList.innerHTML = '';
      return;
    }

    const courseOptionLists = [];
    for (const code of targetCodes) {
      const bundles = buildCourseBundles(code, prefs);
      if (bundles.length === 0) {
        dom.autoStatusText.textContent = `Không có lớp phù hợp cho học phần ${code} với bộ lọc hiện tại. Hãy thử bỏ bớt buổi nghỉ hoặc đổi chương trình học sang "Tất cả".`;
        dom.autoResultsList.innerHTML = '';
        return;
      }
      courseOptionLists.push({ code, bundles });
    }

    // Sắp xếp môn ít lựa chọn lên trước để cắt nhánh nhanh
    courseOptionLists.sort((a, b) => a.bundles.length - b.bundles.length);

    const solutions = [];
    const MAX_SOLUTIONS = prefs.maxSolutions;
    const picked = [...pinnedItems];

    function backtrack(idx) {
      if (solutions.length >= MAX_SOLUTIONS) return;
      if (idx === courseOptionLists.length) {
        solutions.push([...picked]);
        return;
      }
      const { bundles } = courseOptionLists[idx];
      for (const bundle of bundles) {
        let ok = true;
        for (const s of bundle) {
          for (const existing of picked) {
            if (hasScheduleConflict(s, existing, prefs)) {
              ok = false;
              break;
            }
          }
          if (!ok) break;
        }
        if (!ok) continue;

        picked.push(...bundle);
        backtrack(idx + 1);
        picked.length -= bundle.length;
      }
    }

    backtrack(0);

    if (solutions.length === 0) {
      dom.autoStatusText.textContent = 'Không tìm thấy phương án nào không bị trùng lịch cho tất cả học phần đã chọn.';
      dom.autoResultsList.innerHTML = '';
      return;
    }

    // Chấm điểm phương án (ít ngày đi học, giờ bắt đầu thoải mái)
    const scored = solutions.map((plan) => {
      const daysSet = new Set(plan.map((p) => p.day));
      const earliest = Math.min(...plan.map((p) => p.startMin));
      return {
        plan,
        dayCount: daysSet.size,
        daysText: Array.from(daysSet).sort((a, b) => a - b).map(dayLabel).join(', '),
        earliest
      };
    });

    scored.sort((a, b) => {
      if (prefs.minDays && a.dayCount !== b.dayCount) return a.dayCount - b.dayCount;
      return b.earliest - a.earliest;
    });

    dom.autoStatusText.textContent = `Tìm thấy ${scored.length} phương án hợp lệ không trùng giờ${scored.length > 15 ? ' (hiển thị 15 phương án tốt nhất)' : ''}:`;
    dom.autoResultsList.innerHTML = '';

    scored.slice(0, 15).forEach((entry, idx) => {
      const uniqueIds = Array.from(new Set(entry.plan.map((p) => p.maLop)));
      const card = document.createElement('div');
      card.className = 'auto-plan-card';
      card.innerHTML = `
        <div>
          <div class="auto-plan-title">Phương án #${idx + 1} · Học ${entry.dayCount} ngày/tuần (${escapeHtml(entry.daysText)})</div>
          <div class="auto-plan-meta">Sớm nhất: ${formatMinHHMM(entry.earliest, true)} · ${uniqueIds.length} mã lớp</div>
          <div class="auto-plan-codes">${escapeHtml(uniqueIds.join(', '))}</div>
        </div>
        <button type="button" class="btn btn-primary btn-sm">Áp dụng lịch này</button>
      `;
      card.querySelector('button').addEventListener('click', () => {
        state.scheduledItems = entry.plan.map((p) => ({ ...p, weeksSet: new Set(p.weeksSet) }));
        state.activeWorkspace = true;
        state.isFinalized = false;
        state.previewCourseCode = null;
        if (state.scheduledItems.some((i) => i.day === 8)) {
          state.showSunday = true;
          dom.showSundayToggle.checked = true;
        }
        closeModal(dom.autoModal);
        renderAll();
        showToast(`Đã áp dụng Phương án #${idx + 1} lên thời khóa biểu!`, 'success');
        dom.workspaceSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
      });
      dom.autoResultsList.appendChild(card);
    });
  }

  // =========================================================================
  // Xuất Excel (.xlsx), Xuất ảnh PNG (Canvas 2x Retina) & Lưu trữ Browser
  // =========================================================================
  function buildExportAOA() {
    const baseHeaders = state.rawHeaders.length > 0 ? [...state.rawHeaders] : [...window.KH_SAMPLE_HEADERS];
    if (!baseHeaders.includes('color')) baseHeaders.push('color');
    if (!baseHeaders.includes('nudge')) baseHeaders.push('nudge');

    const rows = state.scheduledItems.map((item) => {
      return baseHeaders.map((h) => {
        if (h === 'color') return item.color || '';
        if (h === 'nudge') return item.nudge ? String(item.nudge) : '';
        if (item.raw && item.raw[h] !== undefined) return item.raw[h];
        const k = normKey(h);
        if (k === 'malop') return item.maLop;
        if (k === 'malopkem') return item.maLopKem;
        if (k === 'mahp') return item.maHP;
        if (k === 'tenhp') return item.tenHP;
        if (k === 'loailop') return item.loaiLop;
        if (k === 'thu') return item.day === 8 ? 'CN' : String(item.day);
        if (k === 'thoigian') return item.timeText;
        if (k === 'phong') return item.phong;
        if (k === 'tuan') return item.tuan;
        if (k === 'khoiluong') return item.khoiLuong;
        if (k === 'maql') return item.maQL;
        if (k === 'ghichu') return item.ghiChu;
        return '';
      });
    });

    return [baseHeaders, ...rows];
  }

  function exportToExcel() {
    if (state.scheduledItems.length === 0) {
      showToast('Chưa có lớp nào trên bảng để xuất Excel.', 'warning');
      return;
    }
    if (typeof XLSX === 'undefined') {
      showToast('Thiếu thư viện SheetJS.', 'danger');
      return;
    }
    const aoa = buildExportAOA();
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'KhanhHoang_TKB');
    XLSX.writeFile(wb, 'KhanhHoang_ThoiKhoaBieu.xlsx');
    showToast('Đã xuất file KhanhHoang_ThoiKhoaBieu.xlsx!', 'success');
  }

  function drawRoundedRect(ctx, x, y, w, h, r) {
    const radius = Math.min(r, w / 2, h / 2);
    ctx.beginPath();
    ctx.moveTo(x + radius, y);
    ctx.arcTo(x + w, y, x + w, y + h, radius);
    ctx.arcTo(x + w, y + h, x, y + h, radius);
    ctx.arcTo(x, y + h, x, y, radius);
    ctx.arcTo(x, y, x + w, y, radius);
    ctx.closePath();
  }

  function wrapCanvasLines(ctx, text, maxWidth) {
    const words = String(text || '').split(/\s+/);
    const lines = [];
    let current = '';
    for (const word of words) {
      const test = current ? `${current} ${word}` : word;
      if (ctx.measureText(test).width > maxWidth && current) {
        lines.push(current);
        current = word;
      } else {
        current = test;
      }
    }
    if (current) lines.push(current);
    return lines;
  }

  function exportToPng() {
    if (state.scheduledItems.length === 0) {
      showToast('Chưa có lớp nào trên bảng để xuất ảnh PNG.', 'warning');
      return;
    }

    const isDark = document.documentElement.getAttribute('data-theme') === 'dark';
    const days = state.showSunday ? [2, 3, 4, 5, 6, 7, 8] : [2, 3, 4, 5, 6, 7];
    const { minM, maxM } = getTimeBounds();
    const scale = 2;
    const width = 1280;
    const headerBannerH = 68;
    const dayHeaderH = 42;
    const axisW = 76;
    const colW = (width - axisW - 24) / days.length;
    const pxPerMin = 1.25;
    const gridPadTop = 20;
    const gridPadBottom = 26;
    const gridH = Math.round((maxM - minM) * pxPerMin + gridPadTop + gridPadBottom);
    const height = headerBannerH + dayHeaderH + gridH + 34;

    const canvas = document.createElement('canvas');
    canvas.width = width * scale;
    canvas.height = height * scale;
    const ctx = canvas.getContext('2d');
    ctx.scale(scale, scale);

    // Nền tổng
    ctx.fillStyle = isDark ? '#000000' : '#f7f7f5';
    ctx.fillRect(0, 0, width, height);

    // Thanh tiêu đề Khánh Hoàng
    ctx.fillStyle = isDark ? '#121211' : '#000000';
    ctx.fillRect(0, 0, width, headerBannerH);

    ctx.fillStyle = '#e83b8c';
    ctx.font = '700 22px "IBM Plex Sans", "Segoe UI", sans-serif';
    ctx.fillText('Khánh Hoàng', 24, 42);
    ctx.fillStyle = '#f7f7f5';
    ctx.font = '500 20px "IBM Plex Sans", "Segoe UI", sans-serif';
    ctx.fillText('| Thời Khóa Biểu', 180, 42);

    ctx.fillStyle = '#cbd5e1';
    ctx.font = '500 13px "Be Vietnam Pro", "Segoe UI", sans-serif';
    ctx.textAlign = 'right';
    ctx.fillText(`Tổng: ${dom.statCredits.textContent} tín chỉ · ${dom.statClasses.textContent} lớp học`, width - 24, 40);
    ctx.textAlign = 'left';

    // Header các thứ
    const gridTop = headerBannerH;
    ctx.fillStyle = isDark ? '#162032' : '#eef2f6';
    ctx.fillRect(12, gridTop, width - 24, dayHeaderH);

    ctx.strokeStyle = isDark ? '#334155' : '#cbd5e1';
    ctx.lineWidth = 1;
    ctx.strokeRect(12, gridTop, width - 24, dayHeaderH + gridH);

    ctx.fillStyle = isDark ? '#f1f5f9' : '#0f172a';
    ctx.font = '700 14px "Be Vietnam Pro", "Segoe UI", sans-serif';
    ctx.textAlign = 'center';
    days.forEach((d, idx) => {
      const x = 12 + axisW + idx * colW;
      ctx.fillText(d === 8 ? 'Chủ nhật' : `Thứ ${d}`, x + colW / 2, gridTop + 26);
      ctx.beginPath();
      ctx.moveTo(x, gridTop);
      ctx.lineTo(x, gridTop + dayHeaderH + gridH);
      ctx.stroke();
    });

    // Trục giờ & kẻ ngang
    const bodyTop = gridTop + dayHeaderH;
    const minToY = (m) => bodyTop + gridPadTop + (m - minM) * pxPerMin;

    const tickSet = new Set(STANDARD_TICKS.filter((t) => t >= minM && t <= maxM));
    state.scheduledItems.forEach((i) => {
      tickSet.add(i.startMin);
      tickSet.add(i.endMin);
    });
    const sortedTicks = Array.from(tickSet).sort((a, b) => a - b);

    let lastY = -999;
    sortedTicks.forEach((t) => {
      const y = minToY(t);
      ctx.strokeStyle = isDark ? 'rgba(148,163,184,0.18)' : 'rgba(148,163,184,0.34)';
      ctx.beginPath();
      ctx.moveTo(12 + axisW, y);
      ctx.lineTo(width - 12, y);
      ctx.stroke();

      if (y - lastY >= 16) {
        ctx.fillStyle = isDark ? '#94a3b8' : '#475569';
        ctx.font = '600 11px "JetBrains Mono", Consolas, monospace';
        ctx.textAlign = 'right';
        ctx.fillText(formatMinHHMM(t, true), 12 + axisW - 8, y + 4);
        lastY = y;
      }
    });

    // Vẽ từng thẻ lớp
    state.scheduledItems.forEach((item) => {
      const colIdx = days.indexOf(item.day);
      if (colIdx === -1) return;
      const xBase = 12 + axisW + colIdx * colW + 5;
      const nudgePx = ((item.nudge || 0) / 100) * (colW - 10);
      const x = xBase + nudgePx;
      const w = colW - 10;
      const y = minToY(item.startMin) + 1;
      const h = Math.max(46, (item.endMin - item.startMin) * pxPerMin - 2);

      drawRoundedRect(ctx, x, y, w, h, 8);
      if (item.color && item.color.startsWith('#')) {
        ctx.fillStyle = item.color;
      } else {
        const g = ctx.createLinearGradient(x, y, x + w, y + h);
        const matchHex = item.color ? item.color.match(/#[0-9a-fA-F]{6}/g) : null;
        if (matchHex && matchHex.length >= 2) {
          g.addColorStop(0, matchHex[0]);
          g.addColorStop(1, matchHex[1]);
        } else {
          g.addColorStop(0, isDark ? '#0284c7' : '#38bdf8');
          g.addColorStop(1, isDark ? '#059669' : '#10b981');
        }
        ctx.fillStyle = g;
      }
      ctx.fill();

      // Nội dung chữ trong thẻ
      ctx.save();
      ctx.clip();
      ctx.fillStyle = '#ffffff';
      ctx.textAlign = 'center';
      ctx.font = '700 12px "Be Vietnam Pro", "Segoe UI", sans-serif';
      const titleLines = wrapCanvasLines(ctx, `${item.tenHP} (${item.loaiLop})`, w - 12).slice(0, 2);
      const sub1 = `Mã lớp: ${item.maLop}${item.maLopKem && item.maLopKem !== item.maLop ? ` · Kèm: ${item.maLopKem}` : ''}`;
      const sub2 = [item.phong ? `Phòng ${item.phong}` : '', item.tuan ? `Tuần ${item.tuan}` : ''].filter(Boolean).join(' · ');

      const totalLines = titleLines.length + 1 + (sub2 ? 1 : 0);
      let cursorY = y + h / 2 - (totalLines * 15) / 2 + 12;

      titleLines.forEach((line) => {
        ctx.fillText(line, x + w / 2, cursorY);
        cursorY += 15;
      });

      ctx.font = '600 11px "JetBrains Mono", Consolas, monospace';
      ctx.fillText(sub1, x + w / 2, cursorY);
      cursorY += 15;

      if (sub2) {
        ctx.font = '500 11px "Be Vietnam Pro", "Segoe UI", sans-serif';
        ctx.fillText(sub2, x + w / 2, cursorY);
      }
      ctx.restore();
    });

    // Footer ảnh
    ctx.fillStyle = isDark ? '#94a3b8' : '#64748b';
    ctx.font = '500 11px "Be Vietnam Pro", "Segoe UI", sans-serif';
    ctx.textAlign = 'left';
    ctx.fillText('Tạo bởi Khánh Hoàng — Ứng dụng Xếp Thời Khóa Biểu', 16, height - 12);

    const link = document.createElement('a');
    link.download = 'KhanhHoang_ThoiKhoaBieu.png';
    link.href = canvas.toDataURL('image/png');
    link.click();
    showToast('Đã tải xuống ảnh KhanhHoang_ThoiKhoaBieu.png!', 'success');
  }

  function exportToIcs() {
    if (state.scheduledItems.length === 0) {
      showToast('Chưa có lớp nào trên bảng để xuất lịch .ics.', 'warning');
      return;
    }

    const icsByDay = { 2: 'MO', 3: 'TU', 4: 'WE', 5: 'TH', 6: 'FR', 7: 'SA', 8: 'SU' };
    const now = new Date();
    // Tìm Thứ 2 tuần hiện tại làm mốc bắt đầu
    const currentDay = now.getDay(); // 0=CN..6=T7
    const diffToMon = currentDay === 0 ? -6 : 1 - currentDay;
    const monday = new Date(now.getFullYear(), now.getMonth(), now.getDate() + diffToMon);

    const pad2 = (n) => String(n).padStart(2, '0');
    const formatDateIcs = (d) => `${d.getFullYear()}${pad2(d.getMonth() + 1)}${pad2(d.getDate())}`;
    const formatTimeIcs = (min) => `${pad2(Math.floor(min / 60))}${pad2(min % 60)}00`;

    const lines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'PRODID:-//Khanh Hoang//Thoi Khoa Bieu//VI',
      'CALSCALE:GREGORIAN',
      'METHOD:PUBLISH'
    ];

    state.scheduledItems.forEach((item, idx) => {
      const offsetDays = item.day - 2;
      const eventDate = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + offsetDays);
      const dateStr = formatDateIcs(eventDate);
      const summary = `${item.tenHP} (${item.loaiLop}) - ${item.maLop}`;
      const desc = [
        `Mã HP: ${item.maHP}`,
        `Mã lớp: ${item.maLop}`,
        item.tuan ? `Tuần học: ${item.tuan}` : '',
        item.ghiChu ? `Ghi chú: ${item.ghiChu}` : ''
      ].filter(Boolean).join('\\n');

      lines.push(
        'BEGIN:VEVENT',
        `UID:khanhhoang-${item.maLop}-${item.day}-${item.startMin}-${idx}@timetable`,
        `DTSTART;TZID=Asia/Ho_Chi_Minh:${dateStr}T${formatTimeIcs(item.startMin)}`,
        `DTEND;TZID=Asia/Ho_Chi_Minh:${dateStr}T${formatTimeIcs(item.endMin)}`,
        `RRULE:FREQ=WEEKLY;COUNT=16;BYDAY=${icsByDay[item.day] || 'MO'}`,
        `SUMMARY:${summary}`,
        `LOCATION:${item.phong || ''}`,
        `DESCRIPTION:${desc}`,
        'END:VEVENT'
      );
    });

    lines.push('END:VCALENDAR');
    const blob = new Blob([lines.join('\r\n')], { type: 'text/calendar;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'KhanhHoang_ThoiKhoaBieu.ics';
    a.click();
    URL.revokeObjectURL(url);
    showToast('Đã xuất file KhanhHoang_ThoiKhoaBieu.ics (nhập vào Google / Apple Calendar)!', 'success');
  }

  // Lưu & Khôi phục Browser (LocalStorage)
  function saveToBrowserDefault() {
    if (state.scheduledItems.length === 0) {
      showToast('Chưa có lớp học nào để lưu.', 'warning');
      return;
    }
    const aoa = buildExportAOA();
    const json = JSON.stringify(aoa);
    localStorage.setItem(STORAGE_KEY_DEFAULT, json);
    localStorage.setItem(STORAGE_KEY_LEGACY, json);
    renderSavedPlansQuickList();
    showToast('Đã lưu Thời khóa biểu vào bộ nhớ trình duyệt!', 'success');
  }

  function restoreFromBrowserDefault() {
    const raw = localStorage.getItem(STORAGE_KEY_DEFAULT) || localStorage.getItem(STORAGE_KEY_LEGACY);
    if (!raw) {
      showToast('Chưa có thời khóa biểu nào được lưu trong trình duyệt.', 'warning');
      return;
    }
    try {
      const aoa = JSON.parse(raw);
      if (!Array.isArray(aoa) || aoa.length < 2) throw new Error('Invalid format');
      const ok = loadDatasetFromAOA(aoa, 'Lưu trữ Browser', { silent: true });
      if (ok) importAllRecordsDirectly();
    } catch {
      showToast('Dữ liệu trong bộ nhớ trình duyệt không hợp lệ.', 'danger');
    }
  }

  function getSavedPlans() {
    try {
      const list = JSON.parse(localStorage.getItem(STORAGE_KEY_PLANS) || '[]');
      return Array.isArray(list) ? list : [];
    } catch {
      return [];
    }
  }

  function setSavedPlans(plans) {
    localStorage.setItem(STORAGE_KEY_PLANS, JSON.stringify(plans));
  }

  function renderSavedPlansQuickList() {
    const plans = getSavedPlans();
    const hasDefault = Boolean(localStorage.getItem(STORAGE_KEY_DEFAULT) || localStorage.getItem(STORAGE_KEY_LEGACY));
    dom.restoreBrowserBtn.disabled = !hasDefault;

    dom.savedPlansQuickList.innerHTML = '';
    plans.forEach((plan) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn btn-secondary btn-xs';
      btn.textContent = `Mở: ${plan.name} (${plan.classCount} lớp)`;
      btn.addEventListener('click', () => {
        const ok = loadDatasetFromAOA(plan.aoa, `Phương án "${plan.name}"`, { silent: true });
        if (ok) importAllRecordsDirectly();
      });
      dom.savedPlansQuickList.appendChild(btn);
    });
  }

  function renderSavedSlotsModal() {
    const plans = getSavedPlans();
    dom.savedSlotsList.innerHTML = '';
    if (plans.length === 0) {
      dom.savedSlotsList.innerHTML = '<div class="empty-hint">Chưa có phương án đặt tên nào được lưu.</div>';
      return;
    }
    plans.forEach((plan) => {
      const row = document.createElement('div');
      row.className = 'saved-slot-item';
      row.innerHTML = `
        <div>
          <div class="saved-slot-name">${escapeHtml(plan.name)}</div>
          <div class="saved-slot-meta">${plan.classCount} lớp · ${plan.credits} tín chỉ · Lưu lúc ${escapeHtml(plan.savedAt)}</div>
        </div>
        <div class="saved-slot-actions">
          <button type="button" class="btn btn-primary btn-xs btn-load-plan">Mở</button>
          <button type="button" class="btn btn-outline-danger btn-xs btn-del-plan">Xóa</button>
        </div>
      `;
      row.querySelector('.btn-load-plan').addEventListener('click', () => {
        const ok = loadDatasetFromAOA(plan.aoa, `Phương án "${plan.name}"`, { silent: true });
        if (ok) {
          closeModal(dom.savedModal);
          importAllRecordsDirectly();
        }
      });
      row.querySelector('.btn-del-plan').addEventListener('click', () => {
        const next = getSavedPlans().filter((p) => p.id !== plan.id);
        setSavedPlans(next);
        renderSavedSlotsModal();
        renderSavedPlansQuickList();
      });
      dom.savedSlotsList.appendChild(row);
    });
  }

  // =========================================================================
  // Ngăn kéo bên trái & Giao diện Sáng/Tối
  // =========================================================================
  function openDrawer() {
    dom.drawerBackdrop.hidden = false;
    dom.courseDrawer.classList.add('is-open');
    dom.courseDrawer.setAttribute('aria-hidden', 'false');
  }

  function closeDrawer() {
    if (document.activeElement && dom.courseDrawer.contains(document.activeElement)) {
      if (!dom.drawerTriggerBtn.hidden) dom.drawerTriggerBtn.focus();
      else document.activeElement.blur();
    }
    dom.drawerBackdrop.hidden = true;
    dom.courseDrawer.classList.remove('is-open');
    dom.courseDrawer.setAttribute('aria-hidden', 'true');
  }

  function initTheme() {
    const saved = localStorage.getItem(STORAGE_KEY_THEME);
    const theme = saved === 'dark' ? 'dark' : 'light';
    document.documentElement.setAttribute('data-theme', theme);

    const cardStyle = localStorage.getItem(STORAGE_KEY_CARD_STYLE) === 'pastel' ? 'pastel' : 'gradient';
    document.documentElement.setAttribute('data-card-style', cardStyle);
    dom.pastelStyleToggle.checked = cardStyle === 'pastel';
  }

  function toggleTheme() {
    const current = document.documentElement.getAttribute('data-theme') || 'light';
    const next = current === 'dark' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', next);
    localStorage.setItem(STORAGE_KEY_THEME, next);
    renderTimetableGrid();
  }

  // =========================================================================
  // Gắn sự kiện (Event Listeners)
  // =========================================================================
  function bindEvents() {
    dom.themeToggleBtn.addEventListener('click', toggleTheme);
    dom.loadSampleBtn.addEventListener('click', loadSampleDataset);
    dom.loadSampleInlineBtn.addEventListener('click', loadSampleDataset);
    dom.downloadTemplateBtn.addEventListener('click', downloadTemplateExcel);
    dom.openManualModalBtn.addEventListener('click', () => openModal(dom.manualModal));
    dom.openPasteModalBtn.addEventListener('click', () => {
      openModal(dom.pasteModal);
      updatePastePreview();
      setTimeout(() => dom.pasteInputTextarea.focus(), 40);
    });
    dom.pasteInputTextarea.addEventListener('input', updatePastePreview);
    dom.applyPasteBtn.addEventListener('click', () => {
      if (applyParsedPaste(dom.pasteInputTextarea.value, dom.pastePlaceClassesCheck.checked)) {
        closeModal(dom.pasteModal);
        dom.pasteInputTextarea.value = '';
        updatePastePreview();
      }
    });
    dom.manualClassForm.addEventListener('submit', handleManualFormSubmit);

    // Upload Dropzone
    dom.uploadDropzone.addEventListener('click', () => dom.excelFileInput.click());
    dom.uploadDropzone.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        dom.excelFileInput.click();
      }
    });
    dom.excelFileInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleExcelFile(file, false);
      e.target.value = '';
    });

    ['dragenter', 'dragover'].forEach((evt) => {
      dom.uploadDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dom.uploadDropzone.classList.add('is-dragover');
      });
    });
    ['dragleave', 'drop'].forEach((evt) => {
      dom.uploadDropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dom.uploadDropzone.classList.remove('is-dragover');
      });
    });
    dom.uploadDropzone.addEventListener('drop', (e) => {
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) handleExcelFile(file, false);
    });

    // Autocomplete học phần + Smart Paste trực tiếp vào ô tìm kiếm
    dom.courseSearchInput.addEventListener('input', updateCourseSuggestions);
    dom.courseSearchInput.addEventListener('focus', updateCourseSuggestions);
    dom.courseSearchInput.addEventListener('paste', (e) => {
      const text = (e.clipboardData || window.clipboardData)?.getData('text') || '';
      if (!text) return;
      const isBulk = text.includes('\n') || text.includes('\t') || text.includes(',');
      const parsed = parsePastedCourseText(text);
      if (isBulk || parsed.courses.length >= 2 || parsed.classIds.length >= 1) {
        e.preventDefault();
        applyParsedPaste(text, true);
        dom.courseSearchInput.value = '';
        dom.courseSuggestions.hidden = true;
      }
    });
    dom.courseSearchInput.addEventListener('keydown', (e) => {
      if (dom.courseSuggestions.hidden) return;
      if (e.key === 'ArrowDown') {
        e.preventDefault();
        state.suggestionIndex = Math.min(state.filteredSuggestions.length - 1, state.suggestionIndex + 1);
        updateActiveSuggestionVisual();
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        state.suggestionIndex = Math.max(0, state.suggestionIndex - 1);
        updateActiveSuggestionVisual();
      } else if (e.key === 'Enter') {
        e.preventDefault();
        if (state.filteredSuggestions[state.suggestionIndex]) {
          addSelectedCourse(state.filteredSuggestions[state.suggestionIndex].maHP);
        }
      } else if (e.key === 'Escape') {
        dom.courseSuggestions.hidden = true;
      }
    });

    document.addEventListener('click', (e) => {
      if (!e.target.closest('.search-autocomplete')) {
        dom.courseSuggestions.hidden = true;
      }
      if (!dom.colorPopover.hidden && !e.target.closest('#colorPopover') && !e.target.closest('.btn-color')) {
        closeColorPopover();
      }
    });

    // Program filter
    dom.programSelect.addEventListener('change', () => {
      state.programFilter = dom.programSelect.value;
      if (state.activeWorkspace) renderWorkspace();
    });

    // Tìm lớp
    dom.findClassesBtn.addEventListener('click', () => {
      if (state.allRecords.length === 0) {
        showToast('Chưa có dữ liệu TKB! Hãy tải file Excel hoặc nhấn "Dữ liệu mẫu".', 'warning');
        return;
      }
      if (state.selectedCourseCodes.length === 0) {
        showToast('Hãy chọn ít nhất 1 học phần muốn đăng ký ở ô tìm kiếm phía trên.', 'warning');
        dom.courseSearchInput.focus();
        return;
      }
      state.activeWorkspace = true;
      state.isFinalized = false;
      renderWorkspace();
      dom.workspaceSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
    });

    // Xếp lịch tự động
    dom.openAutoScheduleBtn.addEventListener('click', () => {
      if (state.allRecords.length === 0) {
        showToast('Chưa có dữ liệu TKB! Hãy tải file Excel hoặc nhấn "Dữ liệu mẫu" trước.', 'warning');
        return;
      }
      if (state.selectedCourseCodes.length === 0) {
        showToast('Hãy chọn các học phần muốn xếp lịch trước khi dùng Xếp lịch tự động.', 'warning');
        return;
      }
      openModal(dom.autoModal);
      runAutoSchedule();
    });
    dom.runAutoScheduleBtn.addEventListener('click', runAutoSchedule);

    // Kéo thả học phần vào khung bảng TKB
    dom.timetableFrame.addEventListener('dragover', (e) => {
      e.preventDefault();
      dom.timetableFrame.classList.add('is-drop-active');
    });
    dom.timetableFrame.addEventListener('dragleave', () => {
      dom.timetableFrame.classList.remove('is-drop-active');
    });
    dom.timetableFrame.addEventListener('drop', (e) => {
      e.preventDefault();
      dom.timetableFrame.classList.remove('is-drop-active');
      const maHP = e.dataTransfer.getData('text/plain');
      if (maHP && state.coursesMap.has(maHP)) {
        state.previewCourseCode = maHP;
        renderWorkspace();
        showToast(`Đã hiển thị các khung giờ của ${maHP}. Click vào khung giờ màu xanh để chọn lớp!`, 'info');
      }
    });

    // Slider chiều cao & Toggles
    dom.heightSlider.addEventListener('input', () => {
      state.heightScale = parseFloat(dom.heightSlider.value);
      dom.heightSliderVal.textContent = String(state.heightScale);
      renderTimetableGrid();
    });
    dom.autoCompanionToggle.addEventListener('change', () => {
      state.autoCompanion = dom.autoCompanionToggle.checked;
    });
    dom.showSundayToggle.addEventListener('change', () => {
      state.showSunday = dom.showSundayToggle.checked;
      renderTimetableGrid();
    });
    dom.pastelStyleToggle.addEventListener('change', () => {
      const style = dom.pastelStyleToggle.checked ? 'pastel' : 'gradient';
      document.documentElement.setAttribute('data-card-style', style);
      localStorage.setItem(STORAGE_KEY_CARD_STYLE, style);
    });

    // Nhóm nút dưới bảng
    dom.finishBtn.addEventListener('click', () => {
      if (state.scheduledItems.length === 0) {
        showToast('Chưa có lớp học nào trên thời khóa biểu.', 'warning');
        return;
      }
      state.previewCourseCode = null;
      state.isFinalized = true;
      renderWorkspace();
      showToast('Đã xong! Đã cố định thời khóa biểu và xuất danh sách mã lớp.', 'success');
      dom.finalizedBox.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
    });

    dom.copyAllCodesBtn.addEventListener('click', () => {
      const codes = dom.finalizedCodesText.textContent.trim();
      if (codes && codes !== '(Chưa có lớp nào)') {
        copyText(codes, `Đã copy tất cả mã lớp: ${codes}`);
      }
    });

    dom.unlockEditBtn.addEventListener('click', () => {
      state.isFinalized = false;
      renderWorkspace();
      showToast('Đã mở khóa chỉnh sửa thời khóa biểu.', 'info');
    });

    dom.exportExcelBtn.addEventListener('click', exportToExcel);
    dom.exportPngBtn.addEventListener('click', exportToPng);
    dom.exportIcsBtn.addEventListener('click', exportToIcs);
    dom.saveBrowserBtn.addEventListener('click', saveToBrowserDefault);

    dom.clearScheduleBtn.addEventListener('click', () => {
      if (state.scheduledItems.length === 0) return;
      const backup = [...state.scheduledItems];
      state.scheduledItems = [];
      state.isFinalized = false;
      renderWorkspace();
      showToast('Đã xóa toàn bộ các lớp trên bảng.', 'info', {
        label: 'Hoàn tác',
        onClick: () => {
          state.scheduledItems = backup;
          renderWorkspace();
        }
      });
    });

    // Import & Saved Manager
    dom.importExportedExcelBtn.addEventListener('click', () => {
      if (state.allRecords.length > 0) {
        importAllRecordsDirectly();
      } else {
        showToast('Hãy tải file Excel đã xuất ở khung tải lên phía trên trước, rồi nhấn lại nút này.', 'warning');
      }
    });
    dom.restoreBrowserBtn.addEventListener('click', restoreFromBrowserDefault);
    dom.openSavedManagerBtn.addEventListener('click', () => {
      renderSavedSlotsModal();
      openModal(dom.savedModal);
    });

    dom.saveNamedPlanBtn.addEventListener('click', () => {
      if (state.scheduledItems.length === 0) {
        showToast('Chưa có lớp học nào trên bảng để lưu phương án.', 'warning');
        return;
      }
      const name = dom.planNameInput.value.trim() || `Phương án ${getSavedPlans().length + 1}`;
      const plans = getSavedPlans();
      plans.unshift({
        id: String(Date.now()),
        name,
        classCount: new Set(state.scheduledItems.map((i) => i.maLop)).size,
        credits: dom.statCredits.textContent,
        savedAt: new Date().toLocaleString('vi-VN'),
        aoa: buildExportAOA()
      });
      setSavedPlans(plans.slice(0, 15));
      dom.planNameInput.value = '';
      renderSavedSlotsModal();
      renderSavedPlansQuickList();
      showToast(`Đã lưu phương án "${name}"!`, 'success');
    });

    dom.copyJsonBackupBtn.addEventListener('click', () => {
      if (state.scheduledItems.length === 0) {
        showToast('Chưa có lớp học nào để sao lưu JSON.', 'warning');
        return;
      }
      const json = JSON.stringify(buildExportAOA());
      dom.jsonBackupTextarea.value = json;
      copyText(json, 'Đã xuất và copy chuỗi JSON sao lưu!');
    });

    dom.importJsonBackupBtn.addEventListener('click', () => {
      const raw = dom.jsonBackupTextarea.value.trim();
      if (!raw) {
        showToast('Hãy dán chuỗi JSON vào ô trước khi khôi phục.', 'warning');
        return;
      }
      try {
        const aoa = JSON.parse(raw);
        const ok = loadDatasetFromAOA(aoa, 'Sao lưu JSON', { silent: true });
        if (ok) {
          closeModal(dom.savedModal);
          importAllRecordsDirectly();
        }
      } catch {
        showToast('Chuỗi JSON không hợp lệ.', 'danger');
      }
    });

    // Color popover buttons
    dom.applyColorBtn.addEventListener('click', () => {
      applyColorToActiveCard(dom.customColorInput.value);
    });
    dom.resetColorBtn.addEventListener('click', () => {
      applyColorToActiveCard('');
    });

    // Drawer events
    dom.drawerTriggerBtn.addEventListener('click', openDrawer);
    dom.closeDrawerBtn.addEventListener('click', closeDrawer);
    dom.drawerBackdrop.addEventListener('click', closeDrawer);

    // Đóng modal chung
    document.querySelectorAll('[data-close-modal]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const target = document.getElementById(btn.dataset.closeModal);
        if (target) closeModal(target);
      });
    });

    document.querySelectorAll('.modal-overlay').forEach((overlay) => {
      overlay.addEventListener('click', (e) => {
        if (e.target === overlay) closeModal(overlay);
      });
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        closeDrawer();
        closeColorPopover();
        document.querySelectorAll('.modal-overlay:not([hidden])').forEach((m) => closeModal(m));
      }
    });
  }

  function updateActiveSuggestionVisual() {
    const items = dom.courseSuggestions.querySelectorAll('.suggestion-item');
    items.forEach((el, idx) => {
      el.classList.toggle('is-active', idx === state.suggestionIndex);
    });
  }

  // =========================================================================
  // Tự động nạp sẵn dữ liệu TKB Kỳ 20262 khi mở trang
  // =========================================================================
  async function preloadDefaultDataset() {
    try {
      const res = await fetch('data/tkb-20262.json');
      if (!res.ok) return;
      const aoa = await res.json();
      if (Array.isArray(aoa) && aoa.length >= 2) {
        loadDatasetFromAOA(aoa, 'TKB Kỳ 20262 (04/12/2026)', { silent: true });
        if (state.activeWorkspace) renderCourseCardsAndDrawer();
      }
    } catch {
      // Bỏ qua nếu mở trực tiếp qua file:// hoặc không có mạng
    }
  }

  // =========================================================================
  // Khởi chạy
  // =========================================================================
  initTheme();
  initColorSwatches();
  bindEvents();
  renderAll();
  preloadDefaultDataset();
})();
