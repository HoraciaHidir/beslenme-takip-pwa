(() => {
  'use strict';

  const STORAGE_KEYS = {
    LOGS: 'beslenme_logs_v1',
    SETTINGS: 'beslenme_settings_v1',
    QUEUE: 'beslenme_sync_queue_v1'
  };

  const DEFAULT_SETTINGS = {
    appsScriptUrl: 'https://script.google.com/macros/s/AKfycbzd5yASZOIusrdw9_9ekaVZRr8MCGJwB1jA9rpTg6FYC4aRJwJIf5ZmSjWEMp-PVjkk/exec',
    baseMetabolism: 2284,
    dailyActivityBase: 225,
    proteinTarget: 150
  };

  const UNDO_DELAY_MS = 3500;
  const TESSERACT_CDN = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';

  const CODE_GS_SNIPPET = `function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return jsonOut_({ status: 'ok', service: 'beslenme-takip' });
}

function ensureHeaders_(sheet) {
  var headers = [
    'Tarih', 'Saat', 'Kategori', 'Öğe',
    'Kalori', 'Protein', 'Karb', 'Yağ', 'Aktif Spor', 'Not', 'ID'
  ];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    return;
  }
  var idHeader = String(sheet.getRange(1, 11).getValue() || '').trim();
  if (!idHeader) sheet.getRange(1, 11).setValue('ID');
}

function numClose_(a, b) {
  var pa = typeof a === 'number' ? a : (Number(String(a || 0).replace(',', '.')) || 0);
  var pb = typeof b === 'number' ? b : (Number(String(b || 0).replace(',', '.')) || 0);
  return Math.abs(pa - pb) < 0.05;
}

function deleteMatchingRow_(sheet, d) {
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return false;
  var numCols = Math.max(sheet.getLastColumn(), 11);
  var range = sheet.getRange(2, 1, lastRow - 1, numCols);
  var values = range.getValues();
  var display = range.getDisplayValues();
  var targetId = String(d.id || '').trim();

  if (targetId) {
    for (var i = values.length - 1; i >= 0; i--) {
      if (String(values[i][10] || '').trim() === targetId) {
        sheet.deleteRow(i + 2);
        return true;
      }
    }
  }

  var tDate = String(d.tarih || '').trim();
  var tTime = String(d.saat || '').trim();
  var tCat = String(d.kategori || '').trim();
  var tItem = String(d.oge || '').trim();
  var tNote = String(d.not || '').trim();

  for (var j = values.length - 1; j >= 0; j--) {
    var r = values[j];
    var disp = display[j];
    var rTime = String(disp[1] || '').trim();
    var timeOk = tTime ? rTime.indexOf(tTime) === 0 : rTime === '';
    if (
      String(disp[0] || '').trim() === tDate &&
      timeOk &&
      String(disp[2] || '').trim() === tCat &&
      String(disp[3] || '').trim() === tItem &&
      numClose_(r[4], d.kalori) &&
      numClose_(r[5], d.protein) &&
      numClose_(r[6], d.karb) &&
      numClose_(r[7], d.yag) &&
      numClose_(r[8], d.aktifSpor) &&
      String(disp[9] || '').trim() === tNote
    ) {
      sheet.deleteRow(j + 2);
      return true;
    }
  }
  return false;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var d = JSON.parse(raw);

    if (d.action === 'delete') {
      return jsonOut_({ status: 'ok', deleted: deleteMatchingRow_(sheet, d) });
    }

    ensureHeaders_(sheet);
    sheet.appendRow([
      d.tarih || '',
      d.saat || '',
      d.kategori || '',
      d.oge || '',
      Number(d.kalori) || 0,
      Number(d.protein) || 0,
      Number(d.karb) || 0,
      Number(d.yag) || 0,
      Number(d.aktifSpor) || 0,
      d.not || '',
      d.id || ''
    ]);
    return jsonOut_({ status: 'ok' });
  } catch (err) {
    return jsonOut_({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}`;

  const PRESET_MENUS = {
    'Rutin Yenenler': [
      { oge: 'Yulaf + 2 Ölçek Whey (60g + 60g, Suyla)', kalori: 462, protein: 55.5, karb: 39.4, yag: 7.9 },
      { oge: 'Yulaf + 2.5 Ölçek Whey (75g + 75g, Suyla)', kalori: 578, protein: 69.4, karb: 49.2, yag: 9.9 },
      { oge: '1 Ölçek Whey (30g, Suyla)', kalori: 119, protein: 24.0, karb: 1.4, yag: 1.9 },
      { oge: '2 Ölçek Whey (60g, Suyla)', kalori: 238, protein: 48.0, karb: 2.8, yag: 3.8 },
      { oge: 'Rüstik 175g Tavuk Döner (Patates + 2-3 Lavaş + Zero)', kalori: 730, protein: 48.5, karb: 59.5, yag: 32.5 },
      { oge: 'Rüstik 175g Tavuk Döner (Patates + Salata, Lavaşsız)', kalori: 615, protein: 45.0, karb: 36.5, yag: 31.5 },
      { oge: 'Rüstik 175g Tavuk Döner (Sadece Tavuk + Salata)', kalori: 370, protein: 42.5, karb: 5.5, yag: 19.5 },
      { oge: 'KYK Yağsız Kaşarlı Tost (Yarım Ekmek)', kalori: 495, protein: 22.5, karb: 66.0, yag: 14.0 },
      { oge: 'KYK Yağsız Karışık Tost (Kaşar + Granül Sucuk)', kalori: 600, protein: 27.0, karb: 66.5, yag: 23.5 },
      { oge: 'Tavuk Pilav (150g Tavuk + 150g Pilav)', kalori: 540, protein: 42.0, karb: 52.0, yag: 16.0 }
    ],
    'Kahve & İçecek': [
      { oge: 'Sade Americano / Filtre Kahve (Şekersiz)', kalori: 5, protein: 0, karb: 0, yag: 0 },
      { oge: 'Şekersiz Cappuccino / Latte (Sütlü)', kalori: 130, protein: 6.0, karb: 9.0, yag: 7.0 },
      { oge: 'White Mocha (Büyük Boy)', kalori: 380, protein: 10.0, karb: 54.0, yag: 14.0 },
      { oge: 'Coca-Cola Zero / Şekersiz (330 ml)', kalori: 0, protein: 0, karb: 0, yag: 0 }
    ],
    'Alkoller': [
      { oge: 'Bira Standart (50 cl)', kalori: 215, protein: 2.0, karb: 18.0, yag: 0 },
      { oge: 'Bira Yüksek Alkol / Extra (50 cl)', kalori: 295, protein: 2.5, karb: 22.0, yag: 0 },
      { oge: 'Viski / Votka / Cin / Tekila (Single - 4 cl)', kalori: 95, protein: 0, karb: 0, yag: 0 },
      { oge: 'Viski / Votka / Cin / Tekila (Double - 8 cl)', kalori: 190, protein: 0, karb: 0, yag: 0 },
      { oge: 'Rakı (Tek - 4 cl)', kalori: 105, protein: 0, karb: 1.0, yag: 0 },
      { oge: 'Rakı (Duble - 8 cl)', kalori: 210, protein: 0, karb: 2.0, yag: 0 },
      { oge: 'Şarap (1 Kadeh - 150 ml)', kalori: 125, protein: 0.2, karb: 4.0, yag: 0 }
    ]
  };

  /* ---- Local Time Helpers ---- */
  function pad2(num) {
    return String(num).padStart(2, '0');
  }

  function getLocalDateStr(date = new Date()) {
    return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}-${pad2(date.getDate())}`;
  }

  function getLocalTimeStr(date = new Date()) {
    return `${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
  }

  function shiftDateStr(dateStr, deltaDays) {
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    dt.setDate(dt.getDate() + deltaDays);
    return getLocalDateStr(dt);
  }

  function formatDisplayDate(dateStr) {
    const today = getLocalDateStr();
    const yesterday = shiftDateStr(today, -1);
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    const shortStr = dt.toLocaleDateString('tr-TR', { day: 'numeric', month: 'short' });
    if (dateStr === today) return `Bugün · ${shortStr}`;
    if (dateStr === yesterday) return `Dün · ${shortStr}`;
    return dt.toLocaleDateString('tr-TR', { day: 'numeric', month: 'short', year: 'numeric' });
  }

  /* ---- Storage Helpers ---- */
  function readJson(key, fallback) {
    try {
      const raw = localStorage.getItem(key);
      return raw ? JSON.parse(raw) : fallback;
    } catch {
      return fallback;
    }
  }

  function writeJson(key, val) {
    try {
      localStorage.setItem(key, JSON.stringify(val));
    } catch {
      showToast('Depolama alanı dolu olabilir, kayıt yazılamadı.');
    }
  }

  /* ---- App State ---- */
  let logs = readJson(STORAGE_KEYS.LOGS, []);
  const savedSettings = readJson(STORAGE_KEYS.SETTINGS, {});
  let settings = {
    ...DEFAULT_SETTINGS,
    ...savedSettings,
    appsScriptUrl: (savedSettings.appsScriptUrl || '').trim() || DEFAULT_SETTINGS.appsScriptUrl
  };
  let syncQueue = readJson(STORAGE_KEYS.QUEUE, []);
  let selectedDate = getLocalDateStr();
  let selectedWorkoutType = 'Güç';
  let selectedNoteTag = '';

  const pendingTimers = new Map(); // id -> { timerId, entry }
  let toastHideTimer = null;
  let activeUndoId = null;

  let tesseractLoadPromise = null;
  let tesseractWorkerPromise = null;

  /* ---- DOM References ---- */
  const el = {
    prevDayBtn: document.getElementById('prevDayBtn'),
    nextDayBtn: document.getElementById('nextDayBtn'),
    todayJumpBtn: document.getElementById('todayJumpBtn'),
    syncQueuePill: document.getElementById('syncQueuePill'),
    syncQueueCount: document.getElementById('syncQueueCount'),

    totalCalories: document.getElementById('totalCaloriesEl'),
    netEnergy: document.getElementById('netEnergyEl'),
    expenditureSub: document.getElementById('expenditureSubEl'),
    proteinText: document.getElementById('proteinTextEl'),
    proteinProgressBar: document.getElementById('proteinProgressBar'),
    proteinFill: document.getElementById('proteinFillEl'),
    totalCarb: document.getElementById('totalCarbEl'),
    totalFat: document.getElementById('totalFatEl'),
    totalSport: document.getElementById('totalSportEl'),

    logsTitle: document.getElementById('logsTitleEl'),
    logsCount: document.getElementById('logsCountEl'),
    logsList: document.getElementById('logsListEl'),

    copyDayBtn: document.getElementById('copyDayBtn'),
    exportCsvBtn: document.getElementById('exportCsvBtn'),
    openSettingsBtn: document.getElementById('openSettingsBtn'),

    backdrop: document.getElementById('modalBackdrop'),
    presetSheet: document.getElementById('presetSheet'),
    presetSheetTitle: document.getElementById('presetSheetTitle'),
    presetList: document.getElementById('presetListEl'),

    manualSheet: document.getElementById('manualSheet'),
    manualForm: document.getElementById('manualForm'),
    manualName: document.getElementById('manualNameInput'),
    manualCal: document.getElementById('manualCalInput'),
    manualPro: document.getElementById('manualProInput'),
    manualCarb: document.getElementById('manualCarbInput'),
    manualFat: document.getElementById('manualFatInput'),
    manualNote: document.getElementById('manualNoteInput'),

    workoutSheet: document.getElementById('workoutSheet'),
    workoutForm: document.getElementById('workoutForm'),
    workoutCal: document.getElementById('workoutCalInput'),
    workoutNote: document.getElementById('workoutNoteInput'),
    huaweiSsInput: document.getElementById('huaweiSsInput'),
    ocrStatusWrap: document.getElementById('ocrStatusWrap'),
    ocrPreviewImg: document.getElementById('ocrPreviewImg'),
    ocrStatusText: document.getElementById('ocrStatusText'),
    ocrBarFill: document.getElementById('ocrBarFill'),
    ocrRawDetails: document.getElementById('ocrRawDetails'),
    ocrRawText: document.getElementById('ocrRawText'),

    noteSheet: document.getElementById('noteSheet'),
    noteForm: document.getElementById('noteForm'),
    noteTagGroup: document.getElementById('noteTagGroup'),
    noteText: document.getElementById('noteTextInput'),

    settingsSheet: document.getElementById('settingsSheet'),
    settingsForm: document.getElementById('settingsForm'),
    appsScriptUrl: document.getElementById('appsScriptUrlInput'),
    baseMet: document.getElementById('baseMetInput'),
    dailyAct: document.getElementById('dailyActInput'),
    proteinTarget: document.getElementById('proteinTargetInput'),
    resetDefaultsBtn: document.getElementById('resetDefaultsBtn'),
    flushQueueBtn: document.getElementById('flushQueueBtn'),
    settingsQueueCount: document.getElementById('settingsQueueCount'),
    codeGsPreview: document.getElementById('codeGsPreview'),
    copyCodeGsBtn: document.getElementById('copyCodeGsBtn'),

    toast: document.getElementById('toastEl'),
    toastMsg: document.getElementById('toastMsgEl'),
    toastUndoBtn: document.getElementById('toastUndoBtn')
  };

  /* ---- Formatting & Numeric Helpers ---- */
  function round1(val) {
    return Math.round((Number(val) || 0) * 10) / 10;
  }

  function fmtNum(val, decimals = 1) {
    const n = Number(val) || 0;
    if (decimals === 0) return String(Math.round(n));
    return (Math.round(n * 10) / 10).toFixed(1).replace(/\.0$/, '');
  }

  function buildPayload(entry) {
    return {
      action: 'add',
      id: entry.id || '',
      tarih: entry.tarih,
      saat: entry.saat,
      kategori: entry.kategori,
      oge: entry.oge,
      kalori: Number(entry.kalori) || 0,
      protein: Number(entry.protein) || 0,
      karb: Number(entry.karb) || 0,
      yag: Number(entry.yag) || 0,
      aktifSpor: Number(entry.aktifSpor) || 0,
      not: entry.not || ''
    };
  }

  function getDayLogs(dateStr) {
    return logs.filter((item) => item.tarih === dateStr);
  }

  function computeDaySummary(dayLogs) {
    let calories = 0;
    let protein = 0;
    let carb = 0;
    let fat = 0;
    let activeSport = 0;

    for (const item of dayLogs) {
      calories += Number(item.kalori) || 0;
      protein += Number(item.protein) || 0;
      carb += Number(item.karb) || 0;
      fat += Number(item.yag) || 0;
      activeSport += Number(item.aktifSpor) || 0;
    }

    const baseMet = Number(settings.baseMetabolism) || 0;
    const dailyAct = Number(settings.dailyActivityBase) || 0;
    const proteinTarget = Math.max(1, Number(settings.proteinTarget) || 150);
    const totalExpenditure = baseMet + dailyAct + activeSport;
    const netEnergy = calories - totalExpenditure;

    return {
      calories: round1(calories),
      protein: round1(protein),
      carb: round1(carb),
      fat: round1(fat),
      activeSport: round1(activeSport),
      totalExpenditure: round1(totalExpenditure),
      netEnergy: round1(netEnergy),
      proteinTarget
    };
  }

  /* ---- Rendering ---- */
  function renderDateNav() {
    const today = getLocalDateStr();
    el.todayJumpBtn.textContent = formatDisplayDate(selectedDate);
    el.nextDayBtn.disabled = selectedDate >= today;

    const isToday = selectedDate === today;
    el.logsTitle.textContent = isToday ? 'Bugünün Kayıtları' : `${formatDisplayDate(selectedDate)} Kayıtları`;
    el.copyDayBtn.textContent = isToday ? 'Bugünü Kopyala' : 'Günü Kopyala';
  }

  function renderSummary(dayLogs) {
    const s = computeDaySummary(dayLogs);
    el.totalCalories.textContent = fmtNum(s.calories, 0);
    el.totalSport.textContent = `${fmtNum(s.activeSport, 0)} kcal`;
    el.totalCarb.textContent = `${fmtNum(s.carb)} g`;
    el.totalFat.textContent = `${fmtNum(s.fat)} g`;
    el.expenditureSub.textContent = `Harcama: ${fmtNum(s.totalExpenditure, 0)} kcal`;

    const netRounded = Math.round(s.netEnergy);
    el.netEnergy.textContent = netRounded > 0 ? `+${netRounded}` : String(netRounded);
    el.netEnergy.classList.toggle('is-deficit', netRounded <= 0);
    el.netEnergy.classList.toggle('is-surplus', netRounded > 0);

    const pctRaw = (s.protein / s.proteinTarget) * 100;
    const pctClamped = Math.min(100, Math.max(0, pctRaw));
    el.proteinText.textContent = `${fmtNum(s.protein)}g / ${s.proteinTarget}g (${Math.round(pctRaw)}%)`;
    el.proteinProgressBar.setAttribute('aria-valuemax', String(s.proteinTarget));
    el.proteinProgressBar.setAttribute('aria-valuenow', String(Math.round(s.protein)));
    el.proteinFill.style.width = `${pctClamped}%`;
    el.proteinFill.classList.toggle('is-target-hit', pctRaw >= 100);
  }

  function renderQueueBadges() {
    const count = syncQueue.length;
    el.syncQueueCount.textContent = String(count);
    el.settingsQueueCount.textContent = String(count);
    el.syncQueuePill.classList.toggle('hidden', count === 0);
    el.flushQueueBtn.classList.toggle('hidden', count === 0);
  }

  function createLogCard(item) {
    const card = document.createElement('article');
    const isNote = item.kategori === 'Ekstra Not';
    const isWorkout = item.kategori === 'Antrenman';
    card.className = `log-card${isNote ? ' is-note' : ''}${isWorkout ? ' is-workout' : ''}`;

    const main = document.createElement('div');
    main.className = 'log-main';

    const topRow = document.createElement('div');
    topRow.className = 'log-top-row';

    const timeSpan = document.createElement('span');
    timeSpan.className = 'log-time';
    timeSpan.textContent = item.saat;

    const badge = document.createElement('span');
    badge.className = `log-badge${isNote ? ' is-note' : ''}${isWorkout ? ' is-workout' : ''}`;
    badge.textContent = isNote ? `Not · ${item.oge}` : item.kategori;

    topRow.append(timeSpan, badge);
    main.appendChild(topRow);

    if (isNote) {
      const noteEl = document.createElement('div');
      noteEl.className = 'log-note-text';
      noteEl.textContent = item.not || item.oge;
      main.appendChild(noteEl);
    } else if (isWorkout) {
      const nameEl = document.createElement('div');
      nameEl.className = 'log-name';
      nameEl.textContent = `${item.oge} Antrenmanı · ${fmtNum(item.aktifSpor, 0)} kcal aktif`;
      main.appendChild(nameEl);

      if (item.not) {
        const noteEl = document.createElement('div');
        noteEl.className = 'log-macros';
        noteEl.textContent = item.not;
        main.appendChild(noteEl);
      }
    } else {
      const nameEl = document.createElement('div');
      nameEl.className = 'log-name';
      nameEl.textContent = item.oge;
      main.appendChild(nameEl);

      const macrosEl = document.createElement('div');
      macrosEl.className = 'log-macros';
      macrosEl.textContent = `${fmtNum(item.kalori, 0)} kcal · P:${fmtNum(item.protein)}g · C:${fmtNum(item.karb)}g · Y:${fmtNum(item.yag)}g`;
      main.appendChild(macrosEl);

      if (item.not) {
        const noteEl = document.createElement('div');
        noteEl.className = 'log-macros';
        noteEl.textContent = `Not: ${item.not}`;
        main.appendChild(noteEl);
      }
    }

    const delBtn = document.createElement('button');
    delBtn.className = 'log-delete-btn';
    delBtn.type = 'button';
    delBtn.setAttribute('aria-label', `${item.oge} kaydını sil`);
    delBtn.innerHTML = '&#x2715;';
    delBtn.addEventListener('click', () => deleteLocalEntry(item.id));

    card.append(main, delBtn);
    return card;
  }

  function renderLogsList(dayLogs) {
    el.logsCount.textContent = `${dayLogs.length} kayıt`;
    el.logsList.innerHTML = '';

    if (dayLogs.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'empty-state';
      empty.textContent = 'Bu gün için henüz kayıt yok. Yukarıdan tek dokunuşla ekleyebilirsin.';
      el.logsList.appendChild(empty);
      return;
    }

    // En yeni kayıt üstte
    const reversed = [...dayLogs].reverse();
    const frag = document.createDocumentFragment();
    for (const item of reversed) {
      frag.appendChild(createLogCard(item));
    }
    el.logsList.appendChild(frag);
  }

  function renderAll() {
    renderDateNav();
    const dayLogs = getDayLogs(selectedDate);
    renderSummary(dayLogs);
    renderLogsList(dayLogs);
    renderQueueBadges();
  }

  /* ---- Toast & Undo ---- */
  function hideToast() {
    clearTimeout(toastHideTimer);
    activeUndoId = null;
    el.toast.classList.add('hidden');
    el.toastUndoBtn.classList.add('hidden');
  }

  function showToast(message, undoEntryId = null) {
    clearTimeout(toastHideTimer);
    el.toastMsg.textContent = message;
    activeUndoId = undoEntryId;
    el.toastUndoBtn.classList.toggle('hidden', !undoEntryId);
    el.toast.classList.remove('hidden');

    toastHideTimer = setTimeout(() => {
      hideToast();
    }, undoEntryId ? UNDO_DELAY_MS : 2800);
  }

  /* ---- Sheets / Modals ---- */
  function closeAllSheets() {
    el.backdrop.classList.add('hidden');
    for (const sheet of [el.presetSheet, el.manualSheet, el.workoutSheet, el.noteSheet, el.settingsSheet]) {
      sheet.classList.add('hidden');
    }
  }

  function openSheet(sheetEl) {
    hideToast();
    closeAllSheets();
    el.backdrop.classList.remove('hidden');
    sheetEl.classList.remove('hidden');
  }

  function openPresetSheet(categoryName) {
    const items = PRESET_MENUS[categoryName] || [];
    el.presetSheetTitle.textContent = categoryName;
    el.presetList.innerHTML = '';

    const frag = document.createDocumentFragment();
    for (const item of items) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'preset-item';

      const info = document.createElement('div');
      info.className = 'preset-info';

      const name = document.createElement('span');
      name.className = 'preset-name';
      name.textContent = item.oge;

      const macros = document.createElement('span');
      macros.className = 'preset-macros';
      macros.textContent = `P:${fmtNum(item.protein)}g · C:${fmtNum(item.karb)}g · Y:${fmtNum(item.yag)}g`;

      info.append(name, macros);

      const kcal = document.createElement('span');
      kcal.className = 'preset-kcal';
      kcal.textContent = `${fmtNum(item.kalori, 0)} kcal`;

      btn.append(info, kcal);
      btn.addEventListener('click', () => {
        closeAllSheets();
        addEntry({
          kategori: categoryName,
          oge: item.oge,
          kalori: item.kalori,
          protein: item.protein,
          karb: item.karb,
          yag: item.yag,
          aktifSpor: 0,
          not: ''
        });
      });

      frag.appendChild(btn);
    }

    el.presetList.appendChild(frag);
    openSheet(el.presetSheet);
  }

  /* ---- Sync Engine (3.5s Undo + no-cors POST + Offline Queue) ---- */
  function isValidAppsScriptUrl(url) {
    return typeof url === 'string' && /^https:\/\/script\.google\.com\//i.test(url.trim());
  }

  function enqueuePayload(id, payload) {
    if (syncQueue.some((q) => q.id === id)) return;
    syncQueue.push({ id, payload });
    writeJson(STORAGE_KEYS.QUEUE, syncQueue);
    renderQueueBadges();
  }

  async function sendPayloadToSheets(payload, keepalive = false) {
    const url = (settings.appsScriptUrl || '').trim();
    if (!url) return 'no-url';
    if (!navigator.onLine) return 'offline';

    await fetch(url, {
      method: 'POST',
      mode: 'no-cors',
      keepalive,
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    return 'sent';
  }

  async function commitEntrySync(id, keepalive = false) {
    const pending = pendingTimers.get(id);
    if (!pending) return;

    clearTimeout(pending.timerId);
    pendingTimers.delete(id);

    const payload = buildPayload(pending.entry);
    const url = (settings.appsScriptUrl || '').trim();
    if (!url) return;

    try {
      const res = await sendPayloadToSheets(payload, keepalive);
      if (res === 'offline') {
        enqueuePayload(id, payload);
      }
    } catch {
      enqueuePayload(id, payload);
    }
  }

  async function flushSyncQueue(showFeedback = false) {
    const url = (settings.appsScriptUrl || '').trim();
    if (!url || syncQueue.length === 0) return;
    if (!navigator.onLine) {
      if (showFeedback) showToast('İnternet bağlantısı yok, kuyruk bekliyor.');
      return;
    }

    const remaining = [];
    let sentCount = 0;

    for (let i = 0; i < syncQueue.length; i++) {
      const item = syncQueue[i];
      try {
        const res = await sendPayloadToSheets(item.payload);
        if (res === 'sent') {
          sentCount++;
        } else {
          remaining.push(...syncQueue.slice(i));
          break;
        }
      } catch {
        remaining.push(...syncQueue.slice(i));
        break;
      }
    }

    syncQueue = remaining;
    writeJson(STORAGE_KEYS.QUEUE, syncQueue);
    renderQueueBadges();

    if (showFeedback && sentCount > 0) {
      showToast(`${sentCount} bekleyen kayıt Google Sheets'e gönderildi.`);
    }
  }

  function flushPendingOnExit() {
    const ids = Array.from(pendingTimers.keys());
    for (const id of ids) {
      commitEntrySync(id, true);
    }
  }

  /* ---- Entry Creation & Deletion ---- */
  function addEntry(data) {
    const now = new Date();
    const id = `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
    const entry = {
      id,
      tarih: getLocalDateStr(now),
      saat: getLocalTimeStr(now),
      kategori: data.kategori,
      oge: data.oge,
      kalori: Number(data.kalori) || 0,
      protein: Number(data.protein) || 0,
      karb: Number(data.karb) || 0,
      yag: Number(data.yag) || 0,
      aktifSpor: Number(data.aktifSpor) || 0,
      not: (data.not || '').trim()
    };

    selectedDate = entry.tarih;
    logs.push(entry);
    writeJson(STORAGE_KEYS.LOGS, logs);
    renderAll();

    const timerId = setTimeout(() => {
      commitEntrySync(id, false);
    }, UNDO_DELAY_MS);
    pendingTimers.set(id, { timerId, entry });

    const label = entry.kategori === 'Ekstra Not'
      ? `Not eklendi (${entry.oge})`
      : `${entry.oge} eklendi`;
    showToast(label, id);
  }

  async function deleteLocalEntry(id, isUndo = false) {
    const entry = logs.find((item) => item.id === id);
    const pending = pendingTimers.get(id);
    const wasPending = Boolean(pending);
    if (pending) {
      clearTimeout(pending.timerId);
      pendingTimers.delete(id);
    }

    const hadQueuedAdd = syncQueue.some((q) => q.id === id);
    const prevQueueLen = syncQueue.length;
    syncQueue = syncQueue.filter((q) => q.id !== id);
    if (syncQueue.length !== prevQueueLen) {
      writeJson(STORAGE_KEYS.QUEUE, syncQueue);
    }

    logs = logs.filter((item) => item.id !== id);
    writeJson(STORAGE_KEYS.LOGS, logs);
    renderAll();

    if (activeUndoId === id) {
      hideToast();
    }

    if (!entry || wasPending || hadQueuedAdd) {
      if (!isUndo && entry) showToast('Kayıt silindi.');
      return;
    }

    const url = (settings.appsScriptUrl || '').trim();
    if (!url) {
      if (!isUndo) showToast('Kayıt silindi.');
      return;
    }

    const deletePayload = {
      ...buildPayload(entry),
      action: 'delete'
    };

    try {
      const res = await sendPayloadToSheets(deletePayload, false);
      if (res === 'offline') {
        enqueuePayload(`del-${id}`, deletePayload);
        if (!isUndo) showToast('Silindi (internet gelince tablodan kalkacak).');
      } else if (!isUndo) {
        showToast('Kayıt silindi (tablodan kaldırılıyor).');
      }
    } catch {
      enqueuePayload(`del-${id}`, deletePayload);
      if (!isUndo) showToast('Silindi (tablodan silme kuyruğa alındı).');
    }
  }

  /* ---- Huawei Health Client-Side OCR (Zero API Key) ---- */
  function setWorkoutType(type) {
    selectedWorkoutType = type;
    const btns = el.workoutForm.querySelectorAll('.seg-btn');
    for (const btn of btns) {
      btn.classList.toggle('active', btn.dataset.workoutType === type);
    }
  }

  function setNoteTag(tag) {
    selectedNoteTag = selectedNoteTag === tag ? '' : tag;
    const chips = el.noteTagGroup.querySelectorAll('.chip-btn');
    for (const chip of chips) {
      chip.classList.toggle('active', chip.dataset.noteTag === selectedNoteTag);
    }
  }

  function loadTesseract() {
    if (window.Tesseract) return Promise.resolve(window.Tesseract);
    if (tesseractLoadPromise) return tesseractLoadPromise;

    tesseractLoadPromise = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = TESSERACT_CDN;
      script.async = true;
      script.onload = () => {
        if (window.Tesseract) resolve(window.Tesseract);
        else reject(new Error('Tesseract yüklenemedi.'));
      };
      script.onerror = () => {
        tesseractLoadPromise = null;
        reject(new Error('OCR kütüphanesi indirilemedi (internet gerekli).'));
      };
      document.head.appendChild(script);
    });
    return tesseractLoadPromise;
  }

  async function getOcrWorker(onProgress) {
    const Tesseract = await loadTesseract();
    if (!tesseractWorkerPromise) {
      tesseractWorkerPromise = Tesseract.createWorker('tur+eng', 1, {
        logger: (m) => {
          if (onProgress && typeof m.progress === 'number') {
            onProgress(m);
          }
        }
      }).catch((err) => {
        tesseractWorkerPromise = null;
        throw err;
      });
    }
    return tesseractWorkerPromise;
  }

  async function preprocessImageForOcr(file) {
    const dataUrl = await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(new Error('Görsel okunamadı.'));
      reader.readAsDataURL(file);
    });

    el.ocrPreviewImg.src = dataUrl;
    el.ocrPreviewImg.classList.remove('hidden');

    const img = await new Promise((resolve, reject) => {
      const image = new Image();
      image.onload = () => resolve(image);
      image.onerror = () => reject(new Error('Görsel çözümlenemedi.'));
      image.src = dataUrl;
    });

    const targetWidth = Math.min(1400, Math.max(900, img.naturalWidth));
    const scale = targetWidth / img.naturalWidth;
    const width = Math.round(img.naturalWidth * scale);
    const height = Math.round(img.naturalHeight * scale);

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(img, 0, 0, width, height);

    const imageData = ctx.getImageData(0, 0, width, height);
    const d = imageData.data;

    let lumSum = 0;
    const pixelCount = d.length / 4;
    for (let i = 0; i < d.length; i += 4) {
      lumSum += 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    }
    const avgLum = lumSum / pixelCount;
    const invert = avgLum < 128; // Huawei Sağlık koyu tema tespiti

    for (let i = 0; i < d.length; i += 4) {
      let gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      if (invert) gray = 255 - gray;
      // Kontrast artırma
      const contrasted = Math.min(255, Math.max(0, (gray - 128) * 1.45 + 128));
      d[i] = contrasted;
      d[i + 1] = contrasted;
      d[i + 2] = contrasted;
    }

    ctx.putImageData(imageData, 0, 0);
    return canvas.toDataURL('image/png');
  }

  function parseHuaweiHealthText(rawText) {
    const text = (rawText || '').replace(/\r/g, '');
    const lower = text.toLowerCase();

    // 1. Tür Tespiti (Koşu vs Güç)
    let type = null;
    if (/(koşu|kosu|koşma|running|outdoor run|indoor run|treadmill|yürüyüş|yuruyus)/i.test(lower)) {
      type = 'Koşu';
    } else if (/(güç|guc|kuvvet|ağırlık|agirlik|strength|serbest antrenman|free training|fitness|vücut geliştirme)/i.test(lower)) {
      type = 'Güç';
    } else if (/\b\d+[.,]\d+\s*km\b/i.test(lower) && /(tempo|pace|\/km)/i.test(lower)) {
      type = 'Koşu';
    }

    // 2. Aktif Kalori Tespiti
    let activeCalories = null;
    const activeCalMatch =
      text.match(/aktif\s*kalori[^\d\n]{0,20}(\d{2,4})\s*(?:kcal|kkal|kal)?/i) ||
      text.match(/active\s*calories?[^\d\n]{0,20}(\d{2,4})\s*(?:kcal|cal)?/i) ||
      text.match(/(\d{2,4})\s*(?:kcal|kkal)\s*(?:aktif|active)/i);

    if (activeCalMatch) {
      activeCalories = Number(activeCalMatch[1]);
    } else {
      const kcalMatches = [...text.matchAll(/(\d{2,4})\s*(?:kcal|kkal)\b/gi)];
      if (kcalMatches.length > 0) {
        // Eğer toplam + aktif iki değer varsa genellikle daha küçük olan veya ilk mantıklı kalori aktif kaloridir;
        // 'toplam' satırında olmayanı tercih et
        let picked = null;
        for (const m of kcalMatches) {
          const idx = m.index || 0;
          const ctxWindow = text.slice(Math.max(0, idx - 25), idx).toLowerCase();
          if (!/(toplam|total)/.test(ctxWindow)) {
            picked = Number(m[1]);
            break;
          }
        }
        activeCalories = picked ?? Number(kcalMatches[0][1]);
      }
    }

    // 3. Süre, Mesafe, Nabız, Tempo çıkarımı -> Not
    const noteParts = [];

    const hmsMatch = text.match(/\b(\d{1,2}:\d{2}:\d{2})\b/);
    const hmTextMatch = text.match(/(\d{1,2}\s*sa\s*\d{1,2}\s*dk|\d{1,3}\s*dk)/i);
    if (hmsMatch) {
      noteParts.push(`Süre: ${hmsMatch[1]}`);
    } else if (hmTextMatch) {
      noteParts.push(`Süre: ${hmTextMatch[1].replace(/\s+/g, ' ')}`);
    }

    const distMatch = text.match(/\b(\d{1,2}[.,]\d{1,2})\s*km\b/i);
    if (distMatch) {
      noteParts.push(`Mesafe: ${distMatch[1].replace(',', '.')} km`);
    }

    const hrMatch =
      text.match(/(?:ort\.?\s*kalp\s*h[ıi]z[ıi]|ortalama\s*nab[ıi]z|avg\.?\s*heart\s*rate)[^\d\n]{0,18}(\d{2,3})/i) ||
      text.match(/\b(\d{2,3})\s*(?:bpm|at[ıi]m\/dk|at[ıi]m)\b/i);
    if (hrMatch) {
      noteParts.push(`Ort. Nabız: ${hrMatch[1]} bpm`);
    }

    const paceMatch =
      text.match(/(\d{1,2}['’]\d{2}["”](?:\s*\/km)?)/i) ||
      text.match(/(\d{1,2}:\d{2})\s*\/km/i);
    if (paceMatch) {
      noteParts.push(`Tempo: ${paceMatch[1]}`);
    }

    return {
      type,
      activeCalories: activeCalories && activeCalories > 0 && activeCalories < 5000 ? activeCalories : null,
      note: noteParts.join(' | ')
    };
  }

  window.__parseHuaweiHealthText = parseHuaweiHealthText;

  async function handleHuaweiScreenshot(file) {
    if (!file) return;
    el.ocrStatusWrap.classList.remove('hidden');
    el.ocrRawDetails.classList.add('hidden');
    el.ocrBarFill.style.width = '10%';
    el.ocrStatusText.textContent = 'Görsel hazırlanıyor...';

    try {
      const processedDataUrl = await preprocessImageForOcr(file);
      el.ocrBarFill.style.width = '25%';
      el.ocrStatusText.textContent = 'OCR motoru yükleniyor (ilk seferde ~5-10 sn)...';

      const worker = await getOcrWorker((m) => {
        if (m.status === 'recognizing text') {
          const pct = Math.round(30 + m.progress * 65);
          el.ocrBarFill.style.width = `${pct}%`;
          el.ocrStatusText.textContent = `Metin okunuyor... %${Math.round(m.progress * 100)}`;
        }
      });

      const { data } = await worker.recognize(processedDataUrl);
      const rawText = (data && data.text) ? data.text.trim() : '';

      el.ocrBarFill.style.width = '100%';
      el.ocrRawText.textContent = rawText || '(Metin algılanamadı)';
      el.ocrRawDetails.classList.remove('hidden');

      const parsed = parseHuaweiHealthText(rawText);
      if (parsed.type) {
        setWorkoutType(parsed.type);
      }
      if (parsed.activeCalories !== null) {
        el.workoutCal.value = String(parsed.activeCalories);
      }
      if (parsed.note) {
        el.workoutNote.value = parsed.note;
      }

      if (parsed.activeCalories !== null) {
        el.ocrStatusText.textContent = `Okundu: ${parsed.type || selectedWorkoutType} · ${parsed.activeCalories} kcal (kontrol edip kaydet)`;
      } else {
        el.ocrStatusText.textContent = 'Görsel tarandı ancak kalori net okunamadı; lütfen elle kontrol et.';
      }
    } catch (err) {
      el.ocrBarFill.style.width = '0%';
      el.ocrStatusText.textContent = err && err.message ? err.message : 'OCR başarısız oldu, kaloriyi elle girebilirsin.';
    }
  }

  /* ---- Copy & CSV Export ---- */
  function buildDaySummaryText(dateStr) {
    const dayLogs = getDayLogs(dateStr);
    const s = computeDaySummary(dayLogs);
    const netRounded = Math.round(s.netEnergy);
    const netText = netRounded > 0 ? `+${netRounded}` : String(netRounded);

    const lines = [
      `📅 ${dateStr} — Günlük Özet`,
      `🔥 Alınan: ${fmtNum(s.calories, 0)} kcal | Spor: ${fmtNum(s.activeSport, 0)} kcal | Harcama: ${fmtNum(s.totalExpenditure, 0)} kcal`,
      `⚖️ Net Enerji Dengesi: ${netText} kcal`,
      `🥩 Protein: ${fmtNum(s.protein)}g / ${s.proteinTarget}g | Karb: ${fmtNum(s.carb)}g | Yağ: ${fmtNum(s.fat)}g`
    ];

    const mealsAndWorkouts = dayLogs.filter((i) => i.kategori !== 'Ekstra Not');
    const notes = dayLogs.filter((i) => i.kategori === 'Ekstra Not');

    lines.push('');
    lines.push('🍽️ Öğünler & Antrenmanlar:');
    if (mealsAndWorkouts.length === 0) {
      lines.push('- Kayıt yok');
    } else {
      for (const item of mealsAndWorkouts) {
        if (item.kategori === 'Antrenman') {
          const extra = item.not ? ` (${item.not})` : '';
          lines.push(`- ${item.saat} | [Antrenman: ${item.oge}] — ${fmtNum(item.aktifSpor, 0)} kcal aktif${extra}`);
        } else {
          const extra = item.not ? ` (${item.not})` : '';
          lines.push(`- ${item.saat} | ${item.oge} — ${fmtNum(item.kalori, 0)} kcal, P:${fmtNum(item.protein)}g${extra}`);
        }
      }
    }

    if (notes.length > 0) {
      lines.push('');
      lines.push('📝 Notlar:');
      for (const n of notes) {
        lines.push(`- ${n.saat} | [${n.oge}] ${n.not}`);
      }
    }

    return lines.join('\n');
  }

  async function copyTextToClipboard(text) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      try {
        await navigator.clipboard.writeText(text);
        return true;
      } catch {
        // Fallback below
      }
    }
    const ta = document.createElement('textarea');
    ta.value = text;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    let ok = false;
    try {
      ok = document.execCommand('copy');
    } catch {
      ok = false;
    }
    document.body.removeChild(ta);
    return ok;
  }

  function escapeCsvCell(val) {
    const str = String(val ?? '');
    if (/[",\r\n]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  }

  function exportDayCsv(dateStr) {
    const dayLogs = getDayLogs(dateStr);
    if (dayLogs.length === 0) {
      showToast('Bu gün için indirilecek kayıt yok.');
      return;
    }

    const headers = ['tarih', 'saat', 'kategori', 'oge', 'kalori', 'protein', 'karb', 'yag', 'aktifSpor', 'not'];
    const rows = [headers.join(',')];

    for (const item of dayLogs) {
      const p = buildPayload(item);
      rows.push(headers.map((h) => escapeCsvCell(p[h])).join(','));
    }

    const csvContent = `\uFEFF${rows.join('\r\n')}`;
    const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `beslenme-${dateStr}.csv`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
    showToast(`beslenme-${dateStr}.csv indirildi.`);
  }

  /* ---- Settings ---- */
  function openSettingsModal() {
    el.appsScriptUrl.value = settings.appsScriptUrl || '';
    el.baseMet.value = String(settings.baseMetabolism);
    el.dailyAct.value = String(settings.dailyActivityBase);
    el.proteinTarget.value = String(settings.proteinTarget);
    el.codeGsPreview.textContent = CODE_GS_SNIPPET;
    renderQueueBadges();
    openSheet(el.settingsSheet);
  }

  /* ---- Event Bindings ---- */
  function bindEvents() {
    // Kategori butonları
    document.querySelectorAll('.cat-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const action = btn.dataset.action;
        if (action === 'preset') {
          openPresetSheet(btn.dataset.category);
        } else if (action === 'manual') {
          el.manualForm.reset();
          openSheet(el.manualSheet);
        } else if (action === 'workout') {
          el.workoutForm.reset();
          setWorkoutType('Güç');
          el.ocrStatusWrap.classList.add('hidden');
          el.ocrRawDetails.classList.add('hidden');
          el.ocrPreviewImg.classList.add('hidden');
          openSheet(el.workoutSheet);
        } else if (action === 'note') {
          el.noteForm.reset();
          selectedNoteTag = '';
          el.noteTagGroup.querySelectorAll('.chip-btn').forEach((c) => c.classList.remove('active'));
          openSheet(el.noteSheet);
        }
      });
    });

    // Sheet kapatma
    el.backdrop.addEventListener('click', closeAllSheets);
    document.querySelectorAll('[data-close-sheet]').forEach((btn) => {
      btn.addEventListener('click', closeAllSheets);
    });

    // Tarih gezinme
    el.prevDayBtn.addEventListener('click', () => {
      selectedDate = shiftDateStr(selectedDate, -1);
      renderAll();
    });
    el.nextDayBtn.addEventListener('click', () => {
      const today = getLocalDateStr();
      if (selectedDate < today) {
        selectedDate = shiftDateStr(selectedDate, 1);
        renderAll();
      }
    });
    el.todayJumpBtn.addEventListener('click', () => {
      selectedDate = getLocalDateStr();
      renderAll();
    });

    // Manuel / KYK Yemeği form
    el.manualForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = el.manualName.value.trim();
      const cal = Number(el.manualCal.value);
      if (!name || Number.isNaN(cal) || cal < 0) return;

      closeAllSheets();
      addEntry({
        kategori: 'Manuel / KYK Yemeği',
        oge: name,
        kalori: cal,
        protein: Number(el.manualPro.value) || 0,
        karb: Number(el.manualCarb.value) || 0,
        yag: Number(el.manualFat.value) || 0,
        aktifSpor: 0,
        not: el.manualNote.value.trim()
      });
    });

    // Antrenman tür seçimi & SS yükleme & form
    el.workoutForm.querySelectorAll('.seg-btn').forEach((btn) => {
      btn.addEventListener('click', () => setWorkoutType(btn.dataset.workoutType));
    });

    el.huaweiSsInput.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) handleHuaweiScreenshot(file);
    });

    el.workoutForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const activeCal = Number(el.workoutCal.value);
      if (Number.isNaN(activeCal) || activeCal <= 0) return;

      closeAllSheets();
      addEntry({
        kategori: 'Antrenman',
        oge: selectedWorkoutType,
        kalori: 0,
        protein: 0,
        karb: 0,
        yag: 0,
        aktifSpor: activeCal,
        not: el.workoutNote.value.trim()
      });
    });

    // Ekstra / Notlar chip ve form
    el.noteTagGroup.querySelectorAll('.chip-btn').forEach((chip) => {
      chip.addEventListener('click', () => setNoteTag(chip.dataset.noteTag));
    });

    el.noteForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const text = el.noteText.value.trim();
      if (!text) return;

      closeAllSheets();
      addEntry({
        kategori: 'Ekstra Not',
        oge: selectedNoteTag || 'Not / Bildirim',
        kalori: 0,
        protein: 0,
        karb: 0,
        yag: 0,
        aktifSpor: 0,
        not: text
      });
    });

    // Alt butonlar
    el.copyDayBtn.addEventListener('click', async () => {
      const text = buildDaySummaryText(selectedDate);
      const ok = await copyTextToClipboard(text);
      showToast(ok ? 'Günlük özet panoya kopyalandı.' : 'Panoya kopyalanamadı.');
    });

    el.exportCsvBtn.addEventListener('click', () => exportDayCsv(selectedDate));
    el.openSettingsBtn.addEventListener('click', openSettingsModal);

    // Ayarlar formu
    el.settingsForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const url = el.appsScriptUrl.value.trim();
      if (url && !isValidAppsScriptUrl(url)) {
        showToast('Uyarı: URL genellikle https://script.google.com/... ile başlar.');
      }

      settings = {
        appsScriptUrl: url,
        baseMetabolism: Math.max(0, Number(el.baseMet.value) || 0),
        dailyActivityBase: Math.max(0, Number(el.dailyAct.value) || 0),
        proteinTarget: Math.max(1, Number(el.proteinTarget.value) || DEFAULT_SETTINGS.proteinTarget)
      };
      writeJson(STORAGE_KEYS.SETTINGS, settings);
      closeAllSheets();
      renderAll();
      showToast('Ayarlar kaydedildi.');
      flushSyncQueue(true);
    });

    el.resetDefaultsBtn.addEventListener('click', () => {
      el.baseMet.value = String(DEFAULT_SETTINGS.baseMetabolism);
      el.dailyAct.value = String(DEFAULT_SETTINGS.dailyActivityBase);
      el.proteinTarget.value = String(DEFAULT_SETTINGS.proteinTarget);
    });

    el.copyCodeGsBtn.addEventListener('click', async () => {
      const ok = await copyTextToClipboard(CODE_GS_SNIPPET);
      showToast(ok ? 'Code.gs panoya kopyalandı.' : 'Kopyalanamadı.');
    });

    el.flushQueueBtn.addEventListener('click', () => flushSyncQueue(true));
    el.syncQueuePill.addEventListener('click', () => flushSyncQueue(true));

    // Geri Al
    el.toastUndoBtn.addEventListener('click', () => {
      if (activeUndoId) {
        const undoId = activeUndoId;
        deleteLocalEntry(undoId, true);
        showToast('Kayıt geri alındı.');
      }
    });

    // Yaşam döngüsü & çevrimiçi senkronizasyon
    window.addEventListener('online', () => flushSyncQueue(true));
    window.addEventListener('pagehide', flushPendingOnExit);
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'hidden') flushPendingOnExit();
    });
  }

  /* ---- Service Worker Registration ---- */
  function registerServiceWorker() {
    if ('serviceWorker' in navigator) {
      window.addEventListener('load', () => {
        navigator.serviceWorker.register('./sw.js').catch(() => {});
      });
    }
  }

  /* ---- Init ---- */
  bindEvents();
  renderAll();
  registerServiceWorker();
  flushSyncQueue(false);
})();
