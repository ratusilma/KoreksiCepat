(() => {
  'use strict';

  const STORAGE_SETTINGS = 'koreksicepat_settings_v2';
  const STORAGE_SETTINGS_LEGACY = 'koreksicepat_settings_v1';
  const STORAGE_DRAFT_KEY = 'koreksicepat_draft_kunci_v1';
  const DEFAULT_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbzAWf4hd0dXN1ue6URNL9_CxdYdtwvJjhE2OiGFX4n8QO2EVLw0ZwGxCOlYpCytEHvc/exec';
  const DEFAULT_GEMINI_MODEL = 'gemini-3.5-flash-lite';
  const PG_COUNT = 25;
  const PG_OPTIONS = ['A', 'B', 'C', 'D', 'E'];
  const ESAI_START = 26;
  const ESAI_COUNT = 5;

  const GAS_CODE_TEMPLATE = `/**
 * KoreksiCepat - Google Apps Script Backend
 * Tempel di Extensions -> Apps Script pada Google Sheets baru, lalu Deploy sebagai Web App.
 * Tambahkan Script Property: GEMINI_API_KEY (Project Settings -> Script Properties).
 */
var SHEET_KUNCI = 'Kunci_Jawaban';
var SHEET_REKAP = 'Rekap_Nilai';
var DEFAULT_GEMINI_MODEL = 'gemini-3.5-flash-lite';
var ALLOWED_GEMINI_MODELS = ['gemini-3.5-flash-lite', 'gemini-flash-latest'];

function getOrCreateSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var kunciSheet = ss.getSheetByName(SHEET_KUNCI);
  if (!kunciSheet) {
    kunciSheet = ss.insertSheet(SHEET_KUNCI);
    kunciSheet.appendRow(['id_ujian', 'nama_ujian', 'kelas', 'bobot_pg', 'bobot_esai', 'kunci_pg_json', 'kunci_esai_json', 'updated_at']);
    kunciSheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  var rekapSheet = ss.getSheetByName(SHEET_REKAP);
  if (!rekapSheet) {
    rekapSheet = ss.insertSheet(SHEET_REKAP);
    rekapSheet.appendRow(['timestamp', 'id_ujian', 'nama_siswa', 'kelas', 'nama_ujian', 'pg_benar', 'pg_total', 'nilai_pg', 'esai_skor', 'esai_max', 'nilai_esai', 'bobot_pg', 'bobot_esai', 'nilai_akhir', 'detail_pg_json', 'detail_esai_json']);
    rekapSheet.getRange(1, 1, 1, 16).setFontWeight('bold');
  }
  return { kunciSheet: kunciSheet, rekapSheet: rekapSheet };
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(ContentService.MimeType.JSON);
}

function safeParseJson(value, fallback) {
  try { return typeof value === 'string' && value.trim() ? JSON.parse(value) : fallback; } catch (err) { return fallback; }
}

function extractJsonFromGeminiText(rawText) {
  var cleaned = String(rawText || '').trim();
  if (cleaned.indexOf('\`\`\`') === 0) {
    cleaned = cleaned.replace(/^\`\`\`(?:json)?\\s*/i, '').replace(/\\s*\`\`\`$/, '').trim();
  }
  try {
    return JSON.parse(cleaned);
  } catch (err) {
    var start = cleaned.indexOf('{');
    var end = cleaned.lastIndexOf('}');
    if (start !== -1 && end > start) return JSON.parse(cleaned.slice(start, end + 1));
    throw new Error('Hasil dari Gemini bukan format JSON yang valid.');
  }
}

function handlePeriksaAi(body) {
  var apiKey = String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) return jsonResponse({ status: 'error', message: 'GEMINI_API_KEY belum diatur di Project Settings -> Script Properties pada Google Apps Script.' });
  var images = Array.isArray(body.images) ? body.images : [];
  if (images.length === 0) return jsonResponse({ status: 'error', message: 'Minimal 1 foto lembar jawaban wajib dikirim untuk pemeriksaan AI.' });
  var prompt = String(body.prompt || '').trim();
  if (!prompt) return jsonResponse({ status: 'error', message: 'Prompt pemeriksaan AI tidak boleh kosong.' });
  var requestedModel = String(body.model || DEFAULT_GEMINI_MODEL).trim();
  var model = ALLOWED_GEMINI_MODELS.indexOf(requestedModel) !== -1 ? requestedModel : DEFAULT_GEMINI_MODEL;
  var parts = [{ text: prompt }];
  for (var i = 0; i < images.length; i++) {
    var img = images[i] || {};
    var b64 = String(img.data || '').trim();
    if (!b64) continue;
    var mimeType = String(img.mime_type || 'image/jpeg').trim().toLowerCase();
    if (mimeType.indexOf('image/') !== 0) mimeType = 'image/jpeg';
    parts.push({ inline_data: { mime_type: mimeType, data: b64 } });
  }
  if (parts.length < 2) return jsonResponse({ status: 'error', message: 'Data gambar base64 tidak valid atau kosong.' });
  var geminiPayload = { contents: [{ parts: parts }], generationConfig: { temperature: 0, responseMimeType: 'application/json' } };
  var sysInstruction = String(body.systemInstruction || '').trim();
  if (sysInstruction) geminiPayload.systemInstruction = { parts: [{ text: sysInstruction }] };
  var endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent';
  var resp = UrlFetchApp.fetch(endpoint, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': apiKey }, muteHttpExceptions: true, payload: JSON.stringify(geminiPayload) });
  var statusCode = resp.getResponseCode();
  var respJson = safeParseJson(resp.getContentText() || '', null);
  if (statusCode < 200 || statusCode >= 300) {
    var errMsg = (respJson && respJson.error && respJson.error.message) ? respJson.error.message : ('Gemini API HTTP ' + statusCode);
    return jsonResponse({ status: 'error', message: errMsg, code: statusCode });
  }
  var candidateParts = (respJson && respJson.candidates && respJson.candidates[0] && respJson.candidates[0].content && Array.isArray(respJson.candidates[0].content.parts)) ? respJson.candidates[0].content.parts : [];
  var textChunks = [];
  for (var p = 0; p < candidateParts.length; p++) { if (candidateParts[p] && candidateParts[p].text) textChunks.push(String(candidateParts[p].text)); }
  var candidateText = textChunks.join('').trim();
  if (!candidateText) return jsonResponse({ status: 'error', message: 'Gemini tidak mengembalikan hasil. Pastikan foto jelas dan coba lagi.' });
  return jsonResponse({ status: 'ok', model: model, data: extractJsonFromGeminiText(candidateText), text: candidateText });
}

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : 'ping';
    if (action === 'get_kunci') {
      var sheetsKunci = getOrCreateSheets();
      var rows = sheetsKunci.kunciSheet.getDataRange().getValues();
      var data = [];
      for (var i = 1; i < rows.length; i++) {
        var row = rows[i];
        if (!row[0] && !row[1]) continue;
        data.push({
          id_ujian: String(row[0]), nama_ujian: String(row[1]), kelas: String(row[2]),
          bobot_pg: Number(row[3]) || 70, bobot_esai: Number(row[4]) || 30,
          kunci_pg: safeParseJson(row[5], {}), kunci_esai: safeParseJson(row[6], []),
          updated_at: row[7] ? String(row[7]) : ''
        });
      }
      data.reverse();
      return jsonResponse({ status: 'ok', data: data });
    }
    if (action === 'get_rekap') {
      var sheetsRekap = getOrCreateSheets();
      var rRows = sheetsRekap.rekapSheet.getDataRange().getValues();
      var rekap = [];
      for (var j = 1; j < rRows.length; j++) {
        var r = rRows[j];
        if (!r[2] && !r[4]) continue;
        rekap.push({
          timestamp: r[0] ? String(r[0]) : '', id_ujian: String(r[1] || ''),
          nama_siswa: String(r[2] || ''), kelas: String(r[3] || ''), nama_ujian: String(r[4] || ''),
          pg_benar: Number(r[5]) || 0, pg_total: Number(r[6]) || 25, nilai_pg: Number(r[7]) || 0,
          esai_skor: Number(r[8]) || 0, esai_max: Number(r[9]) || 100, nilai_esai: Number(r[10]) || 0,
          bobot_pg: Number(r[11]) || 70, bobot_esai: Number(r[12]) || 30, nilai_akhir: Number(r[13]) || 0,
          detail_pg: safeParseJson(r[14], []), detail_esai: safeParseJson(r[15], [])
        });
      }
      rekap.reverse();
      return jsonResponse({ status: 'ok', data: rekap });
    }
    var hasGeminiKey = Boolean(String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim());
    return jsonResponse({ status: 'ok', message: 'KoreksiCepat Apps Script aktif', ai_configured: hasGeminiKey, default_model: DEFAULT_GEMINI_MODEL, actions: ['get_kunci', 'get_rekap', 'simpan_kunci', 'simpan_nilai', 'periksa_ai'] });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : '{}');
    var action = body.action ? String(body.action) : '';
    if (action === 'periksa_ai') return handlePeriksaAi(body);
    var sheets = getOrCreateSheets();
    var nowIso = new Date().toISOString();
    if (action === 'simpan_kunci') {
      var idUjian = body.id_ujian ? String(body.id_ujian) : ('UJ-' + new Date().getTime());
      var namaUjian = String(body.nama_ujian || '').trim();
      var kelas = String(body.kelas || '').trim();
      var bobotPg = isNaN(Number(body.bobot_pg)) ? 70 : Number(body.bobot_pg);
      var bobotEsai = isNaN(Number(body.bobot_esai)) ? 30 : Number(body.bobot_esai);
      if (!namaUjian || !kelas) return jsonResponse({ status: 'error', message: 'Nama ujian dan kelas wajib diisi.' });
      var rowValues = [idUjian, namaUjian, kelas, bobotPg, bobotEsai, JSON.stringify(body.kunci_pg || {}), JSON.stringify(body.kunci_esai || []), nowIso];
      var existing = sheets.kunciSheet.getDataRange().getValues();
      var updatedRow = -1;
      for (var i = 1; i < existing.length; i++) {
        var sameId = String(existing[i][0]) === idUjian;
        var sameNameClass = String(existing[i][1]).trim().toLowerCase() === namaUjian.toLowerCase() && String(existing[i][2]).trim().toLowerCase() === kelas.toLowerCase();
        if (sameId || sameNameClass) { updatedRow = i + 1; rowValues[0] = String(existing[i][0]) || idUjian; break; }
      }
      if (updatedRow > 0) sheets.kunciSheet.getRange(updatedRow, 1, 1, rowValues.length).setValues([rowValues]);
      else sheets.kunciSheet.appendRow(rowValues);
      return jsonResponse({ status: 'ok', message: 'Kunci jawaban berhasil disimpan', id_ujian: rowValues[0] });
    }
    if (action === 'simpan_nilai') {
      var namaSiswa = String(body.nama_siswa || '').trim();
      if (!namaSiswa) return jsonResponse({ status: 'error', message: 'Nama siswa wajib diisi.' });
      sheets.rekapSheet.appendRow([
        nowIso, String(body.id_ujian || ''), namaSiswa, String(body.kelas || ''), String(body.nama_ujian || ''),
        Number(body.pg_benar) || 0, Number(body.pg_total) || 25, Number(body.nilai_pg) || 0,
        Number(body.esai_skor) || 0, Number(body.esai_max) || 100, Number(body.nilai_esai) || 0,
        Number(body.bobot_pg) || 70, Number(body.bobot_esai) || 30, Number(body.nilai_akhir) || 0,
        JSON.stringify(body.detail_pg || []), JSON.stringify(body.detail_esai || [])
      ]);
      return jsonResponse({ status: 'ok', message: 'Nilai siswa berhasil disimpan ke rekap' });
    }
    return jsonResponse({ status: 'error', message: 'Action tidak dikenali: ' + action });
  } catch (err) {
    var msg = String((err && err.message) ? err.message : err).replace(/([?&]key=)[^&\\s]+/gi, '$1[REDACTED]');
    return jsonResponse({ status: 'error', message: msg });
  }
}`;

  const state = {
    settings: {
      gasUrl: DEFAULT_SCRIPT_URL,
      geminiModel: DEFAULT_GEMINI_MODEL
    },
    activeTab: 'kunci',
    draft: createEmptyDraft(),
    exams: [],
    examsLoaded: false,
    photos: [], // { dataUrl, base64, mimeType, label, sizeKB }
    camera: {
      stream: null,
      facingMode: 'environment',
      deviceId: '',
      devices: [],
      requestId: 0,
      isOpen: false,
      activeFacing: 'environment'
    },
    currentVerification: null, // { exam, nama_siswa, pg, esai }
    overridePgNo: null,
    rekap: [],
    rekapFiltered: [],
    rekapLoaded: false
  };

  function createEmptyDraft() {
    const kunciPg = {};
    for (let i = 1; i <= PG_COUNT; i++) kunciPg[String(i)] = '';
    const kunciEsai = [];
    for (let i = 0; i < ESAI_COUNT; i++) {
      kunciEsai.push({ no: ESAI_START + i, kata_kunci: '', max_skor: 20 });
    }
    return {
      nama_ujian: '',
      kelas: '',
      bobot_pg: 70,
      bobot_esai: 30,
      kunci_pg: kunciPg,
      kunci_esai: kunciEsai
    };
  }

  // ==================== DOM Helpers ====================
  const $ = (sel) => document.querySelector(sel);
  const $$ = (sel) => Array.from(document.querySelectorAll(sel));

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(message, type = 'info', duration = 3400) {
    const container = $('#toastContainer');
    const el = document.createElement('div');
    el.className = `toast toast--${type}`;
    el.textContent = message;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = '0';
      el.style.transform = 'translateY(-6px)';
      el.style.transition = 'opacity 0.2s ease, transform 0.2s ease';
      setTimeout(() => el.remove(), 220);
    }, duration);
  }

  function openModal(id) {
    const modal = document.getElementById(id);
    if (modal) {
      modal.classList.remove('hidden');
      document.body.style.overflow = 'hidden';
    }
  }

  function closeModal(id) {
    const modal = document.getElementById(id);
    if (modal) {
      modal.classList.add('hidden');
      if (id === 'cameraModal') {
        stopCameraStream();
      }
      const anyOpen = $$('.modal').some((m) => !m.classList.contains('hidden'));
      if (!anyOpen) document.body.style.overflow = '';
    }
  }

  function formatNumber(n, decimals = 1) {
    const num = Number(n);
    if (!Number.isFinite(num)) return '0';
    return Number.isInteger(num) ? String(num) : num.toFixed(decimals).replace(/\.0$/, '');
  }

  function gradeClass(score) {
    if (score >= 75) return 'good';
    if (score >= 60) return 'mid';
    return 'low';
  }

  function clamp(val, min, max) {
    return Math.max(min, Math.min(max, val));
  }

  // ==================== Storage & Settings ====================
  function loadSettings() {
    state.settings.gasUrl = DEFAULT_SCRIPT_URL;
    state.settings.geminiModel = DEFAULT_GEMINI_MODEL;

    try {
      const raw = localStorage.getItem(STORAGE_SETTINGS);
      if (raw) {
        const parsed = JSON.parse(raw);
        const customUrl = String(parsed.customGasUrl || '').trim();
        state.settings.gasUrl = customUrl || DEFAULT_SCRIPT_URL;
        state.settings.geminiModel = parsed.geminiModel === 'gemini-flash-latest'
          ? 'gemini-flash-latest'
          : DEFAULT_GEMINI_MODEL;
      } else {
        // Migrate away from legacy v1 settings so stale old Apps Script URLs
        // cached on other devices automatically switch to DEFAULT_SCRIPT_URL.
        const legacyRaw = localStorage.getItem(STORAGE_SETTINGS_LEGACY);
        if (legacyRaw) {
          const legacyParsed = JSON.parse(legacyRaw);
          state.settings.geminiModel = legacyParsed.geminiModel === 'gemini-flash-latest'
            ? 'gemini-flash-latest'
            : DEFAULT_GEMINI_MODEL;
          localStorage.removeItem(STORAGE_SETTINGS_LEGACY);
        }
      }
    } catch (_) {
      state.settings.gasUrl = DEFAULT_SCRIPT_URL;
      state.settings.geminiModel = DEFAULT_GEMINI_MODEL;
    }
    updateSettingsUI();
  }

  function saveSettings() {
    const trimmedUrl = String(state.settings.gasUrl || '').trim();
    const customGasUrl = (trimmedUrl && trimmedUrl !== DEFAULT_SCRIPT_URL) ? trimmedUrl : '';
    localStorage.setItem(STORAGE_SETTINGS, JSON.stringify({
      customGasUrl,
      geminiModel: state.settings.geminiModel
    }));
    updateSettingsUI();
  }

  function updateSettingsUI() {
    const hasGas = Boolean(state.settings.gasUrl);
    const pill = $('#statusPillBtn');
    const pillText = $('#statusPillText');
    const banner = $('#setupBanner');

    if (hasGas) {
      pill.className = 'status-pill status-pill--ok';
      pillText.textContent = 'Terhubung';
      banner.classList.add('hidden');
    } else {
      pill.className = 'status-pill status-pill--warn';
      pillText.textContent = 'URL Sheets?';
      banner.classList.remove('hidden');
    }
  }

  function populateSettingsModal() {
    $('#gasUrlInput').value = state.settings.gasUrl;
    $('#geminiModelInput').value = state.settings.geminiModel;
    $('#testConnResult').classList.add('hidden');
  }

  function loadDraft() {
    try {
      const raw = localStorage.getItem(STORAGE_DRAFT_KEY);
      if (!raw) return;
      const parsed = JSON.parse(raw);
      const base = createEmptyDraft();
      base.nama_ujian = String(parsed.nama_ujian || '');
      base.kelas = String(parsed.kelas || '');
      base.bobot_pg = Number.isFinite(Number(parsed.bobot_pg)) ? clamp(Number(parsed.bobot_pg), 0, 100) : 70;
      base.bobot_esai = Number.isFinite(Number(parsed.bobot_esai)) ? clamp(Number(parsed.bobot_esai), 0, 100) : 30;
      if (parsed.kunci_pg && typeof parsed.kunci_pg === 'object') {
        for (let i = 1; i <= PG_COUNT; i++) {
          const v = String(parsed.kunci_pg[String(i)] || '').toUpperCase();
          base.kunci_pg[String(i)] = PG_OPTIONS.includes(v) ? v : '';
        }
      }
      if (Array.isArray(parsed.kunci_esai)) {
        base.kunci_esai = base.kunci_esai.map((item, idx) => {
          const saved = parsed.kunci_esai[idx];
          if (!saved) return item;
          return {
            no: ESAI_START + idx,
            kata_kunci: String(saved.kata_kunci || ''),
            max_skor: Number(saved.max_skor) > 0 ? Number(saved.max_skor) : 20
          };
        });
      }
      state.draft = base;
    } catch (_) {
      // Ignore corrupt draft
    }
  }

  let draftTimer = null;
  function persistDraft() {
    const badge = $('#draftStatusBadge');
    if (badge) badge.textContent = 'Menyimpan...';
    clearTimeout(draftTimer);
    draftTimer = setTimeout(() => {
      try {
        localStorage.setItem(STORAGE_DRAFT_KEY, JSON.stringify(state.draft));
        if (badge) badge.textContent = 'Draf tersimpan';
      } catch (_) {
        if (badge) badge.textContent = 'Draf otomatis';
      }
    }, 250);
  }

  // ==================== Navigation ====================
  function switchTab(tabName) {
    state.activeTab = tabName;
    $$('.nav-tab').forEach((btn) => {
      const active = btn.dataset.tab === tabName;
      btn.classList.toggle('is-active', active);
      if (active) btn.setAttribute('aria-current', 'page');
      else btn.removeAttribute('aria-current');
    });
    $$('.tab-panel').forEach((panel) => {
      panel.classList.toggle('is-active', panel.id === `tab-${tabName}`);
    });
    window.scrollTo({ top: 0, behavior: 'smooth' });

    if (tabName === 'scan' && !state.examsLoaded && state.settings.gasUrl) {
      fetchExams();
    }
    if (tabName === 'rekap' && !state.rekapLoaded && state.settings.gasUrl) {
      fetchRekap();
    }
    if (tabName !== 'scan' && state.camera.isOpen) {
      closeModal('cameraModal');
    }
  }

  // ==================== Tab 1: Atur Kunci ====================
  function renderPgKeyGrid() {
    const grid = $('#pgKeyGrid');
    grid.innerHTML = '';
    for (let i = 1; i <= PG_COUNT; i++) {
      const selected = state.draft.kunci_pg[String(i)] || '';
      const row = document.createElement('div');
      row.className = `pg-row${selected ? ' is-answered' : ''}`;
      row.dataset.no = String(i);

      const numSpan = document.createElement('span');
      numSpan.className = 'pg-num';
      numSpan.textContent = `${i}.`;

      const opts = document.createElement('div');
      opts.className = 'pg-options';

      PG_OPTIONS.forEach((opt) => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `pg-opt-btn${selected === opt ? ' is-selected' : ''}`;
        btn.textContent = opt;
        btn.dataset.no = String(i);
        btn.dataset.opt = opt;
        btn.setAttribute('aria-label', `Soal ${i} jawaban ${opt}`);
        btn.setAttribute('aria-pressed', selected === opt ? 'true' : 'false');
        opts.appendChild(btn);
      });

      row.appendChild(numSpan);
      row.appendChild(opts);
      grid.appendChild(row);
    }
    updateKunciIndicators();
  }

  function renderEsaiKeyList() {
    const list = $('#esaiKeyList');
    list.innerHTML = '';
    state.draft.kunci_esai.forEach((item, idx) => {
      const wrap = document.createElement('div');
      wrap.className = 'esai-item';
      wrap.innerHTML = `
        <div class="esai-item-head">
          <span class="esai-num-badge">Esai No. ${item.no}</span>
          <label class="esai-max-wrap">
            <span>Poin Maks:</span>
            <input
              type="number"
              class="esai-max-input"
              data-esai-idx="${idx}"
              min="1"
              max="100"
              step="1"
              value="${escapeHtml(item.max_skor)}"
              aria-label="Poin maksimal soal ${item.no}"
            />
          </label>
        </div>
        <div class="field">
          <label for="esaiKey${item.no}" class="sr-only">Kata kunci soal ${item.no}</label>
          <textarea
            id="esaiKey${item.no}"
            data-esai-idx="${idx}"
            placeholder="Tulis kata kunci atau inti jawaban benar untuk soal nomor ${item.no}..."
          >${escapeHtml(item.kata_kunci)}</textarea>
        </div>
      `;
      list.appendChild(wrap);
    });
    updateKunciIndicators();
  }

  function syncDraftFormInputs() {
    $('#namaUjian').value = state.draft.nama_ujian;
    $('#kelasUjian').value = state.draft.kelas;
    $('#bobotPg').value = state.draft.bobot_pg;
    $('#bobotEsai').value = state.draft.bobot_esai;
  }

  function updateKunciIndicators() {
    // Bobot
    const totalBobot = (Number(state.draft.bobot_pg) || 0) + (Number(state.draft.bobot_esai) || 0);
    const bobotBadge = $('#bobotSummary');
    bobotBadge.textContent = `Total Bobot: ${totalBobot}%`;
    bobotBadge.className = totalBobot === 100 ? 'badge badge--success' : 'badge badge--warn';

    // PG count
    let answered = 0;
    for (let i = 1; i <= PG_COUNT; i++) {
      if (state.draft.kunci_pg[String(i)]) answered++;
    }
    const pgBadge = $('#pgProgressBadge');
    pgBadge.textContent = `${answered} / ${PG_COUNT} terisi`;
    pgBadge.className = answered === PG_COUNT ? 'badge badge--success' : 'badge badge--neutral';

    // Esai total points
    const totalEsaiPoin = state.draft.kunci_esai.reduce((sum, item) => sum + (Number(item.max_skor) || 0), 0);
    const esaiBadge = $('#esaiTotalBadge');
    esaiBadge.textContent = `Total Poin: ${totalEsaiPoin}`;
    esaiBadge.className = totalEsaiPoin === 100 ? 'badge badge--success' : 'badge badge--info';

    // Ready hint
    const readyText = $('#kunciReadyText');
    if (state.draft.nama_ujian.trim() && state.draft.kelas.trim() && answered === PG_COUNT) {
      readyText.textContent = 'Siap disimpan ke Google Sheets!';
    } else {
      const missing = [];
      if (!state.draft.nama_ujian.trim()) missing.push('Nama Ujian');
      if (!state.draft.kelas.trim()) missing.push('Kelas');
      if (answered < PG_COUNT) missing.push(`${PG_COUNT - answered} kunci PG`);
      readyText.textContent = `Belum lengkap: ${missing.join(', ')}.`;
    }
  }

  async function handleSaveKey(e) {
    e.preventDefault();

    if (!state.settings.gasUrl) {
      showToast('Masukkan Google Apps Script URL di Pengaturan terlebih dahulu.', 'warn');
      populateSettingsModal();
      openModal('settingsModal');
      return;
    }

    const namaUjian = state.draft.nama_ujian.trim();
    const kelas = state.draft.kelas.trim();
    if (!namaUjian || !kelas) {
      showToast('Nama Ujian dan Kelas wajib diisi.', 'error');
      (!namaUjian ? $('#namaUjian') : $('#kelasUjian')).focus();
      return;
    }

    const totalBobot = (Number(state.draft.bobot_pg) || 0) + (Number(state.draft.bobot_esai) || 0);
    if (totalBobot !== 100) {
      const ok = window.confirm(`Total bobot PG + Esai saat ini ${totalBobot}% (bukan 100%). Tetap simpan?`);
      if (!ok) return;
    }

    let pgFilled = 0;
    for (let i = 1; i <= PG_COUNT; i++) {
      if (state.draft.kunci_pg[String(i)]) pgFilled++;
    }
    if (pgFilled < PG_COUNT) {
      const ok = window.confirm(`Baru ${pgFilled} dari ${PG_COUNT} soal PG yang memiliki kunci. Tetap simpan?`);
      if (!ok) return;
    }

    const btn = $('#saveKeyBtn');
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.innerHTML = '<span>Menyimpan...</span>';

    try {
      const payload = {
        action: 'simpan_kunci',
        id_ujian: `UJ-${Date.now()}`,
        nama_ujian: namaUjian,
        kelas: kelas,
        bobot_pg: Number(state.draft.bobot_pg) || 0,
        bobot_esai: Number(state.draft.bobot_esai) || 0,
        kunci_pg: { ...state.draft.kunci_pg },
        kunci_esai: state.draft.kunci_esai.map((item) => ({
          no: item.no,
          kata_kunci: String(item.kata_kunci || '').trim(),
          max_skor: Number(item.max_skor) > 0 ? Number(item.max_skor) : 20
        }))
      };

      const res = await gasPost(payload);
      if (!isGasSuccess(res)) {
        throw new Error(res.message || 'Gagal menyimpan kunci jawaban.');
      }

      showToast(res.message || `Kunci "${namaUjian}" berhasil disimpan ke Sheets!`, 'success');
      state.examsLoaded = false;
      fetchExams({ silent: true });
    } catch (err) {
      showToast(`Gagal menyimpan: ${err.message}`, 'error', 5000);
    } finally {
      btn.disabled = false;
      btn.innerHTML = origHtml;
    }
  }

  // ==================== Google Apps Script API ====================
  function isGasSuccess(res) {
    const status = String((res && res.status) || '').trim().toLowerCase();
    return status === 'ok' || status === 'success';
  }

  async function gasGet(action) {
    if (!state.settings.gasUrl) {
      throw new Error('URL Google Apps Script belum diatur.');
    }
    const base = state.settings.gasUrl.trim();
    const sep = base.includes('?') ? '&' : '?';
    const url = `${base}${sep}action=${encodeURIComponent(action)}&_t=${Date.now()}`;
    const resp = await fetch(url, { method: 'GET', redirect: 'follow' });
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} dari Apps Script`);
    }
    const text = await resp.text();
    try {
      return JSON.parse(text);
    } catch (_) {
      throw new Error('Respon Apps Script bukan JSON valid. Pastikan deploy sebagai Web App dengan akses "Anyone".');
    }
  }

  async function gasPost(payload) {
    if (!state.settings.gasUrl) {
      throw new Error('URL Google Apps Script belum diatur.');
    }
    // Use text/plain to avoid CORS preflight OPTIONS on Google Apps Script Web Apps
    const resp = await fetch(state.settings.gasUrl.trim(), {
      method: 'POST',
      redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify(payload)
    });
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} dari Apps Script`);
    }
    const text = await resp.text();
    try {
      return JSON.parse(text);
    } catch (_) {
      throw new Error('Respon Apps Script bukan JSON valid. Periksa URL Web App dan izin akses "Anyone".');
    }
  }

  // ==================== Tab 2: Scan Ujian ====================
  async function fetchExams({ silent = false } = {}) {
    const select = $('#selectExam');
    if (!state.settings.gasUrl) {
      select.innerHTML = '<option value="">-- Atur URL Google Sheets di Pengaturan --</option>';
      $('#selectedExamInfo').classList.add('hidden');
      updateAnalyzeButtonState();
      return;
    }

    select.innerHTML = '<option value="">-- Memuat daftar ujian... --</option>';
    try {
      const json = await gasGet('get_kunci');
      if (!isGasSuccess(json) || !Array.isArray(json.data)) {
        throw new Error(json.message || 'Format data kunci tidak valid.');
      }
      state.exams = json.data;
      state.examsLoaded = true;
      renderExamOptions();
      if (!silent && state.exams.length === 0) {
        showToast('Belum ada kunci ujian tersimpan di Sheets.', 'info');
      }
    } catch (err) {
      select.innerHTML = '<option value="">-- Gagal memuat ujian --</option>';
      if (!silent) showToast(`Gagal memuat daftar ujian: ${err.message}`, 'error', 5000);
    }
    updateAnalyzeButtonState();
  }

  function renderExamOptions() {
    const select = $('#selectExam');
    const prevVal = select.value;
    select.innerHTML = '';

    if (state.exams.length === 0) {
      select.innerHTML = '<option value="">-- Belum ada ujian tersimpan --</option>';
      $('#selectedExamInfo').classList.add('hidden');
      return;
    }

    const placeholder = document.createElement('option');
    placeholder.value = '';
    placeholder.textContent = '-- Pilih Ujian --';
    select.appendChild(placeholder);

    state.exams.forEach((exam, idx) => {
      const opt = document.createElement('option');
      opt.value = String(idx);
      opt.textContent = `${exam.nama_ujian} — Kelas ${exam.kelas}`;
      select.appendChild(opt);
    });

    if (prevVal && Number(prevVal) < state.exams.length) {
      select.value = prevVal;
    } else if (state.exams.length === 1) {
      select.value = '0';
    }
    renderSelectedExamInfo();
  }

  function getSelectedExam() {
    const val = $('#selectExam').value;
    if (val === '') return null;
    return state.exams[Number(val)] || null;
  }

  function renderSelectedExamInfo() {
    const info = $('#selectedExamInfo');
    const exam = getSelectedExam();
    if (!exam) {
      info.classList.add('hidden');
      updateAnalyzeButtonState();
      return;
    }
    const maxEsai = (exam.kunci_esai || []).reduce((s, e) => s + (Number(e.max_skor) || 0), 0) || 100;
    info.innerHTML = `
      <span><strong>Kelas:</strong> ${escapeHtml(exam.kelas)}</span>
      <span><strong>Bobot:</strong> PG ${exam.bobot_pg}% / Esai ${exam.bobot_esai}%</span>
      <span><strong>Poin Esai:</strong> ${maxEsai}</span>
    `;
    info.classList.remove('hidden');
    updateAnalyzeButtonState();
  }

  function updateAnalyzeButtonState() {
    const exam = getSelectedExam();
    const count = state.photos.length;
    $('#analyzeBtn').disabled = !(exam && count > 0);
    $('#capturePhotoBtn').disabled = false;
    $('#pickGalleryBtn').disabled = false;
    const nativeBtn = $('#nativeCameraBtn');
    if (nativeBtn) {
      nativeBtn.disabled = false;
      nativeBtn.classList.toggle('hidden', !isLikelyMobileDevice());
    }
    $('#photoCountBadge').textContent = count > 0 ? `${count} foto siap` : '0 foto';
    $('#photoCountBadge').className = count > 0 ? 'badge badge--info' : 'badge badge--neutral';
    updateCameraModalPhotoMeta();
  }

  // ==================== Live Camera (HP & Laptop) ====================
  function isCameraApiSupported() {
    return Boolean(navigator.mediaDevices && typeof navigator.mediaDevices.getUserMedia === 'function');
  }

  function isLikelyMobileDevice() {
    return /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent || '')
      || (navigator.maxTouchPoints > 1 && window.matchMedia && window.matchMedia('(pointer: coarse)').matches);
  }

  function stopCameraStream() {
    state.camera.requestId += 1;
    state.camera.isOpen = false;
    const video = $('#cameraVideo');
    if (state.camera.stream) {
      try {
        state.camera.stream.getTracks().forEach((track) => track.stop());
      } catch (_) {
        // Ignore stop errors
      }
      state.camera.stream = null;
    }
    if (video) {
      video.srcObject = null;
      video.classList.remove('is-mirrored');
    }
    const shutter = $('#shutterBtn');
    if (shutter) shutter.disabled = true;
  }

  function updateCameraModalPhotoMeta() {
    const badge = $('#cameraCapturedBadge');
    const doneBtn = $('#cameraDoneBtn');
    const thumbBtn = $('#cameraLastThumbBtn');
    const thumbImg = $('#cameraLastThumbImg');
    const thumbCount = $('#cameraLastThumbCount');
    if (!badge || !doneBtn || !thumbBtn || !thumbImg || !thumbCount) return;

    const count = state.photos.length;
    badge.textContent = `${count} foto`;
    doneBtn.textContent = count > 0 ? `Selesai (${count})` : 'Selesai';

    let lastPreviewIdx = -1;
    for (let i = state.photos.length - 1; i >= 0; i--) {
      if (state.photos[i].previewSupported) {
        lastPreviewIdx = i;
        break;
      }
    }
    if (count > 0 && lastPreviewIdx >= 0) {
      thumbImg.src = state.photos[lastPreviewIdx].dataUrl;
      thumbCount.textContent = String(count);
      thumbBtn.dataset.previewIdx = String(lastPreviewIdx);
      thumbBtn.classList.remove('hidden');
    } else {
      thumbBtn.classList.add('hidden');
      delete thumbBtn.dataset.previewIdx;
    }
  }

  function setCameraError(title, message) {
    $('#cameraLoading').classList.add('hidden');
    $('#cameraGuide').classList.add('hidden');
    $('#cameraErrorTitle').textContent = title;
    $('#cameraErrorMessage').textContent = message;
    $('#cameraError').classList.remove('hidden');
    $('#cameraStatusText').textContent = 'Kamera tidak aktif';
    $('#shutterBtn').disabled = true;
    const nativeBtn = $('#cameraFallbackNativeBtn');
    if (nativeBtn) {
      nativeBtn.classList.toggle('hidden', !isLikelyMobileDevice());
    }
  }

  function describeCameraError(err) {
    const name = String((err && err.name) || '');
    if (!isCameraApiSupported()) {
      const insecure = window.isSecureContext === false;
      return {
        title: 'Kamera langsung tidak tersedia',
        message: insecure
          ? 'Browser hanya mengizinkan akses kamera langsung melalui HTTPS atau localhost. Buka lewat alamat HTTPS, atau gunakan tombol Kamera Bawaan HP / Upload File.'
          : 'Browser ini belum mendukung akses kamera langsung. Gunakan tombol Kamera Bawaan HP atau Upload File / Galeri.'
      };
    }
    if (name === 'NotAllowedError' || name === 'PermissionDeniedError') {
      return {
        title: 'Izin kamera ditolak',
        message: 'Izinkan akses kamera pada browser (ikon gembok/kamera di address bar HP atau laptop), lalu klik Coba Lagi.'
      };
    }
    if (name === 'NotFoundError' || name === 'DevicesNotFoundError') {
      return {
        title: 'Kamera tidak ditemukan',
        message: 'Tidak ada kamera yang terdeteksi di perangkat ini. Sambungkan webcam atau gunakan tombol Upload File / Galeri.'
      };
    }
    if (name === 'NotReadableError' || name === 'TrackStartError') {
      return {
        title: 'Kamera sedang digunakan',
        message: 'Kamera sedang dipakai oleh aplikasi lain (seperti Zoom, Google Meet, atau tab lain). Tutup aplikasi tersebut lalu klik Coba Lagi.'
      };
    }
    if (name === 'OverconstrainedError' || name === 'ConstraintNotSatisfiedError') {
      return {
        title: 'Mode kamera tidak didukung',
        message: 'Kamera yang dipilih tidak mendukung pengaturan ini. Coba ganti kamera atau gunakan Upload File / Galeri.'
      };
    }
    return {
      title: 'Gagal membuka kamera',
      message: (err && err.message)
        ? `${err.message}. Anda tetap bisa memakai Upload File / Galeri.`
        : 'Terjadi kendala saat mengakses kamera. Silakan coba lagi atau gunakan Upload File / Galeri.'
    };
  }

  async function refreshCameraDevices(activeDeviceId) {
    if (!navigator.mediaDevices || typeof navigator.mediaDevices.enumerateDevices !== 'function') return;
    try {
      const all = await navigator.mediaDevices.enumerateDevices();
      const videoInputs = all.filter((d) => d.kind === 'videoinput');
      state.camera.devices = videoInputs;

      const select = $('#cameraDeviceSelect');
      const toolbar = $('#cameraToolbar');
      const switchBtn = $('#switchCameraBtn');

      if (select && toolbar) {
        select.innerHTML = '';
        videoInputs.forEach((dev, idx) => {
          const opt = document.createElement('option');
          opt.value = dev.deviceId;
          opt.textContent = dev.label || `Kamera ${idx + 1}`;
          select.appendChild(opt);
        });
        if (activeDeviceId && videoInputs.some((d) => d.deviceId === activeDeviceId)) {
          select.value = activeDeviceId;
        }
        toolbar.classList.toggle('hidden', videoInputs.length < 2);
      }

      if (switchBtn) {
        switchBtn.classList.toggle('hidden', videoInputs.length < 2 && !isLikelyMobileDevice());
      }
    } catch (_) {
      // Ignore device enumeration errors
    }
  }

  async function requestCameraStream({ deviceId = '', facingMode = 'environment' } = {}) {
    const attempts = [];
    if (deviceId) {
      attempts.push({ video: { deviceId: { exact: deviceId }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false });
      attempts.push({ video: { deviceId: { exact: deviceId } }, audio: false });
    } else if (isLikelyMobileDevice()) {
      attempts.push({ video: { facingMode: { ideal: facingMode }, width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false });
      attempts.push({ video: { facingMode: facingMode }, audio: false });
      attempts.push({ video: true, audio: false });
    } else {
      attempts.push({ video: { width: { ideal: 1920 }, height: { ideal: 1080 } }, audio: false });
      attempts.push({ video: { width: { ideal: 1280 }, height: { ideal: 720 } }, audio: false });
      attempts.push({ video: true, audio: false });
    }

    let lastErr = null;
    for (const constraints of attempts) {
      try {
        return await navigator.mediaDevices.getUserMedia(constraints);
      } catch (err) {
        lastErr = err;
        const name = String((err && err.name) || '');
        if (name === 'NotAllowedError' || name === 'PermissionDeniedError' || name === 'NotReadableError' || name === 'TrackStartError') {
          throw err;
        }
      }
    }
    throw lastErr || new Error('Kamera tidak tersedia.');
  }

  async function startCameraStream(options = {}) {
    const requestId = ++state.camera.requestId;

    if (state.camera.stream) {
      try {
        state.camera.stream.getTracks().forEach((t) => t.stop());
      } catch (_) {
        // Ignore
      }
      state.camera.stream = null;
    }

    $('#cameraError').classList.add('hidden');
    $('#cameraLoading').classList.remove('hidden');
    $('#cameraGuide').classList.add('hidden');
    $('#shutterBtn').disabled = true;
    $('#cameraStatusText').textContent = 'Menyiapkan kamera...';

    if (!isCameraApiSupported()) {
      const info = describeCameraError(null);
      setCameraError(info.title, info.message);
      return;
    }

    const desiredDeviceId = options.deviceId !== undefined ? options.deviceId : state.camera.deviceId;
    const desiredFacing = options.facingMode || state.camera.facingMode || 'environment';

    try {
      const stream = await requestCameraStream({
        deviceId: desiredDeviceId,
        facingMode: desiredFacing
      });

      if (requestId !== state.camera.requestId || !state.camera.isOpen) {
        stream.getTracks().forEach((t) => t.stop());
        return;
      }

      state.camera.stream = stream;
      state.camera.facingMode = desiredFacing;

      const track = stream.getVideoTracks()[0];
      const settings = track && typeof track.getSettings === 'function' ? track.getSettings() : {};
      const activeDeviceId = settings.deviceId || desiredDeviceId || '';
      state.camera.deviceId = activeDeviceId;

      const detectedFacing = settings.facingMode || (isLikelyMobileDevice() ? desiredFacing : '');
      state.camera.activeFacing = detectedFacing;

      const video = $('#cameraVideo');
      video.srcObject = stream;
      // Mirror only selfie/front camera preview; captured image remains un-mirrored so AI reads text properly.
      video.classList.toggle('is-mirrored', detectedFacing === 'user');
      await video.play();

      if (requestId !== state.camera.requestId || !state.camera.isOpen) {
        stream.getTracks().forEach((t) => t.stop());
        return;
      }

      $('#cameraLoading').classList.add('hidden');
      $('#cameraGuide').classList.remove('hidden');
      $('#shutterBtn').disabled = false;

      const w = video.videoWidth || settings.width || 0;
      const h = video.videoHeight || settings.height || 0;
      const resText = w && h ? `${w}×${h}` : 'Aktif';
      const label = (track && track.label) ? track.label : (detectedFacing === 'user' ? 'Kamera Depan' : 'Kamera Belakang');
      $('#cameraStatusText').textContent = `${label} • ${resText}`;

      await refreshCameraDevices(activeDeviceId);
    } catch (err) {
      if (requestId !== state.camera.requestId || !state.camera.isOpen) return;
      const info = describeCameraError(err);
      setCameraError(info.title, info.message);
    }
  }

  function openCameraModal() {
    updateCameraModalPhotoMeta();
    state.camera.isOpen = true;
    openModal('cameraModal');
    startCameraStream();
  }

  async function switchCamera() {
    if (!state.camera.isOpen) return;
    if (state.camera.devices.length >= 2) {
      const curIdx = state.camera.devices.findIndex((d) => d.deviceId === state.camera.deviceId);
      const nextDev = state.camera.devices[(curIdx + 1) % state.camera.devices.length];
      state.camera.deviceId = nextDev.deviceId;
      const nextFacing = state.camera.facingMode === 'environment' ? 'user' : 'environment';
      await startCameraStream({ deviceId: nextDev.deviceId, facingMode: nextFacing });
      return;
    }
    const nextFacing = state.camera.facingMode === 'environment' ? 'user' : 'environment';
    state.camera.deviceId = '';
    await startCameraStream({ deviceId: '', facingMode: nextFacing });
  }

  function captureFromCameraVideo(maxDimension = 1600, quality = 0.86) {
    const video = $('#cameraVideo');
    if (!video || !state.camera.stream || video.readyState < 2 || !video.videoWidth || !video.videoHeight) {
      showToast('Kamera belum siap. Tunggu sebentar lalu coba lagi.', 'warn');
      return;
    }

    let width = video.videoWidth;
    let height = video.videoHeight;
    if (width > maxDimension || height > maxDimension) {
      if (width >= height) {
        height = Math.round((height * maxDimension) / width);
        width = maxDimension;
      } else {
        width = Math.round((width * maxDimension) / height);
        height = maxDimension;
      }
    }

    const canvas = document.createElement('canvas');
    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      showToast('Browser gagal memproses gambar dari kamera.', 'error');
      return;
    }
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, width, height);
    ctx.drawImage(video, 0, 0, width, height);

    const dataUrl = canvas.toDataURL('image/jpeg', quality);
    const base64 = dataUrl.split(',')[1] || '';
    if (!base64) {
      showToast('Gagal mengambil gambar dari kamera.', 'error');
      return;
    }

    const approxKB = Math.max(1, Math.round((base64.length * 3) / 4 / 1024));
    const idx = state.photos.length + 1;
    state.photos.push({
      dataUrl,
      base64,
      mimeType: 'image/jpeg',
      sizeKB: approxKB,
      fileName: `kamera_${Date.now()}.jpg`,
      extLabel: 'JPG',
      previewSupported: true,
      compressed: true,
      label: `Foto ${idx}`
    });

    const flash = $('#cameraFlash');
    if (flash) {
      flash.classList.add('is-active');
      requestAnimationFrame(() => {
        setTimeout(() => flash.classList.remove('is-active'), 60);
      });
    }

    renderPhotoPreviews();
    updateAnalyzeButtonState();
    showToast(`Foto ${idx} berhasil diambil!`, 'success', 1600);
  }

  function inferImageMimeType(file) {
    const rawType = String((file && file.type) || '').trim().toLowerCase();
    if (rawType === 'image/jpg') return 'image/jpeg';
    if (rawType === 'image/x-png') return 'image/png';
    if (rawType.startsWith('image/')) return rawType;

    const name = String((file && file.name) || '').trim().toLowerCase();
    const dotIdx = name.lastIndexOf('.');
    const ext = dotIdx >= 0 ? name.slice(dotIdx + 1) : '';
    const extMap = {
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      png: 'image/png',
      webp: 'image/webp',
      heic: 'image/heic',
      heif: 'image/heif',
      gif: 'image/gif',
      bmp: 'image/bmp',
      avif: 'image/avif'
    };
    return extMap[ext] || 'image/jpeg';
  }

  function formatExtLabel(fileName, mimeType) {
    const name = String(fileName || '').trim();
    const dotIdx = name.lastIndexOf('.');
    if (dotIdx >= 0 && dotIdx < name.length - 1) {
      return name.slice(dotIdx + 1).toUpperCase();
    }
    const sub = String(mimeType || '').split('/')[1] || 'IMG';
    return sub.replace(/^x-/, '').toUpperCase();
  }

  async function compressImageFile(file, maxDimension = 1600, quality = 0.84) {
    return new Promise((resolve, reject) => {
      const mimeType = inferImageMimeType(file);
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('Gagal membaca file gambar.'));
      reader.onload = () => {
        const rawResult = String(reader.result || '');
        const commaIdx = rawResult.indexOf(',');
        const originalBase64 = commaIdx >= 0 ? rawResult.slice(commaIdx + 1) : '';
        if (!originalBase64) {
          reject(new Error('Isi file gambar kosong atau tidak valid.'));
          return;
        }
        const normalizedDataUrl = `data:${mimeType};base64,${originalBase64}`;
        const originalKB = Math.max(1, Math.round((originalBase64.length * 3) / 4 / 1024));

        const resolveOriginal = () => {
          resolve({
            dataUrl: normalizedDataUrl,
            base64: originalBase64,
            mimeType,
            sizeKB: originalKB,
            fileName: file.name || `foto.${formatExtLabel('', mimeType).toLowerCase()}`,
            extLabel: formatExtLabel(file.name, mimeType),
            previewSupported: false,
            compressed: false
          });
        };

        // HEIC/HEIF often cannot be decoded on canvas in non-Safari browsers;
        // still try decoding so Safari can compress it, and gracefully fallback to original base64 on error.
        const img = new Image();
        img.onerror = () => resolveOriginal();
        img.onload = () => {
          try {
            let width = img.naturalWidth || img.width;
            let height = img.naturalHeight || img.height;
            if (!width || !height) {
              resolveOriginal();
              return;
            }
            if (width > maxDimension || height > maxDimension) {
              if (width >= height) {
                height = Math.round((height * maxDimension) / width);
                width = maxDimension;
              } else {
                width = Math.round((width * maxDimension) / height);
                height = maxDimension;
              }
            }
            const canvas = document.createElement('canvas');
            canvas.width = width;
            canvas.height = height;
            const ctx = canvas.getContext('2d');
            if (!ctx) {
              resolveOriginal();
              return;
            }
            ctx.fillStyle = '#FFFFFF';
            ctx.fillRect(0, 0, width, height);
            ctx.drawImage(img, 0, 0, width, height);

            const dataUrl = canvas.toDataURL('image/jpeg', quality);
            const compressedBase64 = dataUrl.split(',')[1];
            if (!compressedBase64) {
              resolveOriginal();
              return;
            }
            const approxKB = Math.max(1, Math.round((compressedBase64.length * 3) / 4 / 1024));
            resolve({
              dataUrl,
              base64: compressedBase64,
              mimeType: 'image/jpeg',
              sizeKB: approxKB,
              fileName: file.name || 'foto.jpg',
              extLabel: 'JPG',
              previewSupported: true,
              compressed: true
            });
          } catch (_) {
            resolveOriginal();
          }
        };
        img.src = normalizedDataUrl;
      };
      reader.readAsDataURL(file);
    });
  }

  async function handleFilesSelected(fileList) {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;

    for (const file of files) {
      try {
        const processed = await compressImageFile(file);
        const idx = state.photos.length + 1;
        state.photos.push({
          ...processed,
          label: `Foto ${idx}`
        });
        if (!processed.previewSupported) {
          showToast(
            `File ${processed.extLabel} ditambahkan tanpa kompresi. Data asli siap dikirim ke Gemini AI.`,
            'info',
            4200
          );
        }
      } catch (err) {
        showToast(err.message, 'error');
      }
    }

    renderPhotoPreviews();
    updateAnalyzeButtonState();
  }

  function renderPhotoPreviews() {
    const grid = $('#photoPreviewGrid');
    if (state.photos.length === 0) {
      grid.classList.add('hidden');
      grid.innerHTML = '';
      return;
    }

    grid.classList.remove('hidden');
    grid.innerHTML = '';
    state.photos.forEach((photo, idx) => {
      photo.label = `Foto ${idx + 1}`;
      const card = document.createElement('div');
      card.className = 'photo-card';
      const mediaHtml = photo.previewSupported
        ? `<img src="${photo.dataUrl}" alt="${escapeHtml(photo.label)}" data-zoom-idx="${idx}" />`
        : `<div class="photo-fallback">
             <span class="photo-fallback-ext">${escapeHtml(photo.extLabel || 'IMG')}</span>
             <span class="photo-fallback-name" title="${escapeHtml(photo.fileName || '')}">${escapeHtml(photo.fileName || photo.label)}</span>
             <span class="photo-fallback-hint">Siap dikirim ke AI (pratinjau tidak tersedia di browser ini)</span>
           </div>`;
      card.innerHTML = `
        ${mediaHtml}
        <div class="photo-card-bar">
          <span class="photo-label">${escapeHtml(photo.label)} <span class="muted">(${photo.sizeKB} KB)</span></span>
          <button type="button" class="photo-remove-btn" data-remove-idx="${idx}">Hapus</button>
        </div>
      `;
      const imgEl = card.querySelector('img');
      if (imgEl) {
        imgEl.addEventListener('error', () => {
          photo.previewSupported = false;
          renderPhotoPreviews();
        });
      }
      grid.appendChild(card);
    });
  }

  function buildGeminiSystemInstruction() {
    return [
      'Anda adalah pemeriksa ujian kertas profesional yang SANGAT JUJUR, KETAT, OBJEKTIF, dan ANTI-HALUSINASI.',
      'Patuhi aturan mutlak berikut tanpa pengecualian:',
      '1. DILARANG MENGARANG ATAU MENEBAK: Jika tulisan siswa tidak terbaca, buram, terpotong, kosong, atau nomor soal tersebut tidak tampak di foto mana pun yang dilampirkan, tulis tepat "TIDAK TERBACA" atau "KOSONG" pada "jawaban_siswa" dan WAJIB beri "skor": 0 beserta alasan jujur.',
      '2. PENILAIAN ESAI KETAT & OBJEKTIF: Bandingkan jawaban siswa secara ketat dengan "kata_kunci" dari guru.',
      '   - Jika jawaban siswa berbeda jauh, tidak nyambung, salah fakta/angka/tanggal, atau hanya menyalin soal: WAJIB beri skor rendah (0 sampai 5) dan jelaskan secara jujur mengapa jawaban itu salah atau tidak sesuai kata kunci.',
      '   - Contoh tegas: Jika kata kunci guru "24" tetapi tulisan siswa "28 September 2021", itu tidak sesuai sama sekali -> WAJIB beri skor 0 (BUKAN skor penuh).',
      '   - Berikan skor penuh ("max_skor") HANYA jika inti jawaban siswa benar-benar sesuai dan tepat terhadap kata kunci guru.',
      '   - Jika benar sebagian, berikan skor proporsional sesuai bagian yang benar saja dan jelaskan kekurangannya.',
      '   - Jangan pernah bersikap "ramah" dengan menaikkan skor jawaban yang salah.',
      '3. PILIHAN GANDA KETAT: Hanya baca huruf A, B, C, D, atau E yang benar-benar jelas terlihat disilang (X), dilingkari, dicentang, atau ditulis tangan pada foto. Jika kosong, ragu, buram, tidak tampak, atau ada lebih dari satu tanda yang membingungkan, WAJIB tulis "?" pada "jawaban_siswa" dan "benar": false. Dilarang menebak.',
      '4. OUTPUT MURNI JSON: Kembalikan HANYA JSON valid sesuai skema yang diminta, tanpa teks pembuka/penutup dan tanpa markdown code fence.'
    ].join('\n');
  }

  function buildGeminiPrompt(exam, manualStudentName) {
    const kunciPgMap = {};
    for (let i = 1; i <= PG_COUNT; i++) {
      kunciPgMap[String(i)] = String((exam.kunci_pg && exam.kunci_pg[String(i)]) || '').toUpperCase();
    }

    const kunciEsaiList = [];
    for (let i = 0; i < ESAI_COUNT; i++) {
      const no = ESAI_START + i;
      const found = (exam.kunci_esai || []).find((e) => Number(e.no) === no) || (exam.kunci_esai || [])[i];
      kunciEsaiList.push({
        no,
        kata_kunci: found ? String(found.kata_kunci || '') : '',
        max_skor: found && Number(found.max_skor) > 0 ? Number(found.max_skor) : 20
      });
    }

    return [
      `Ujian: ${exam.nama_ujian} | Kelas: ${exam.kelas} | Jumlah foto terlampir: ${state.photos.length} foto (seluruh foto adalah bagian dari satu berkas ujian siswa yang sama).`,
      manualStudentName
        ? `Nama siswa sudah diisi manual: "${manualStudentName}". Gunakan nama tersebut di field "nama_siswa".`
        : 'Baca tulisan tangan nama siswa dari lembar jawaban dan tulis di field "nama_siswa" (jika tidak terbaca/kosong, tulis "").',
      '',
      'INSTRUKSI PEMERIKSAAN KETAT:',
      '1. Pilihan Ganda (nomor 1 sampai 25):',
      '   - Hanya baca huruf A, B, C, D, atau E yang BENAR-BENAR disilang (X), dilingkari, dicentang, atau ditulis jelas di foto.',
      '   - Jika ragu, buram, kosong, terpotong, atau tidak tampak di foto, WAJIB tulis "?" (bukan menebak huruf) dan set "benar": false.',
      '   - Kunci jawaban PG:',
      JSON.stringify(kunciPgMap),
      '2. Esai (nomor 26 sampai 30):',
      '   - Transkripsikan tulisan tangan siswa apa adanya ke "jawaban_siswa".',
      '   - Jika tidak terbaca tulis tepat "TIDAK TERBACA" (skor 0). Jika kosong atau tidak ada di foto tulis tepat "KOSONG" (skor 0). Dilarang mengarang jawaban.',
      '   - Cocokkan secara objektif dan ketat dengan "kata_kunci" guru berikut:',
      JSON.stringify(kunciEsaiList),
      '   - Jika jawaban siswa berbeda jauh / tidak nyambung / salah angka atau fakta dibanding kata kunci guru, WAJIB beri skor rendah (0–5) dengan alasan jujur mengapa salah dalam Bahasa Indonesia.',
      '   - Skor penuh (max_skor) HANYA untuk jawaban yang benar-benar tepat sesuai kata kunci.',
      '',
      'ATURAN OUTPUT:',
      '- Kembalikan HANYA JSON murni valid tanpa teks pembuka, tanpa penutup, tanpa markdown code fence.',
      '- Gunakan struktur PERSIS seperti ini:',
      `{
  "nama_siswa": "...",
  "pg": {
    "benar": 0,
    "total": 25,
    "detail": [
      {"no": 1, "jawaban_siswa": "A", "kunci": "A", "benar": true},
      {"no": 2, "jawaban_siswa": "?", "kunci": "B", "benar": false}
    ]
  },
  "esai": [
    {"no": 26, "jawaban_siswa": "TIDAK TERBACA / KOSONG / transkripsi asli", "skor": 0, "max_skor": 20, "alasan": "Alasan jujur & spesifik"}
  ]
}`,
      '- Array "pg.detail" wajib berisi lengkap 25 elemen berurutan (no 1 sampai 25).',
      '- Array "esai" wajib berisi lengkap 5 elemen berurutan (no 26 sampai 30).'
    ].join('\n');
  }

  function extractJsonFromText(rawText) {
    let cleaned = String(rawText || '').trim();
    if (cleaned.startsWith('```')) {
      cleaned = cleaned.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '').trim();
    }
    try {
      return JSON.parse(cleaned);
    } catch (_) {
      const start = cleaned.indexOf('{');
      const end = cleaned.lastIndexOf('}');
      if (start !== -1 && end > start) {
        return JSON.parse(cleaned.slice(start, end + 1));
      }
      throw new Error('Hasil dari Gemini bukan format JSON yang valid.');
    }
  }

  function normalizeVerificationData(exam, rawResult, manualStudentName) {
    const kunciPg = exam.kunci_pg || {};
    const rawDetail = (rawResult.pg && Array.isArray(rawResult.pg.detail)) ? rawResult.pg.detail : [];

    const pgDetail = [];
    for (let i = 1; i <= PG_COUNT; i++) {
      const found = rawDetail.find((d) => Number(d.no) === i);
      const rawAns = String((found && found.jawaban_siswa) || '').trim().toUpperCase();
      let ans = '?';
      if (rawAns === '?') {
        ans = '?';
      } else {
        const cleanLetter = rawAns.replace(/[^A-E]/g, '');
        ans = cleanLetter.length === 1 ? cleanLetter : '?';
      }
      const key = String(kunciPg[String(i)] || (found && found.kunci) || '')
        .trim()
        .toUpperCase();
      pgDetail.push({
        no: i,
        jawaban_siswa: ans,
        kunci: key,
        benar: Boolean(key && PG_OPTIONS.includes(ans) && ans === key)
      });
    }

    const rawEsai = Array.isArray(rawResult.esai) ? rawResult.esai : [];
    const esaiList = [];
    for (let i = 0; i < ESAI_COUNT; i++) {
      const no = ESAI_START + i;
      const keyItem = (exam.kunci_esai || []).find((e) => Number(e.no) === no) || (exam.kunci_esai || [])[i] || {};
      const maxSkor = Number(keyItem.max_skor) > 0 ? Number(keyItem.max_skor) : 20;
      const found = rawEsai.find((e) => Number(e.no) === no) || rawEsai[i] || {};
      const transcriptRaw = String(found.jawaban_siswa || '').trim();
      const transcript = transcriptRaw || 'KOSONG';
      const upperTranscript = transcript.toUpperCase();
      const isBlankOrUnreadable =
        upperTranscript === 'KOSONG' ||
        upperTranscript === 'TIDAK TERBACA' ||
        upperTranscript.includes('TIDAK ADA JAWABAN') ||
        upperTranscript.includes('TIDAK TERBACA');
      const skorRaw = Number(found.skor);
      const skor = isBlankOrUnreadable ? 0 : (Number.isFinite(skorRaw) ? clamp(skorRaw, 0, maxSkor) : 0);

      esaiList.push({
        no,
        kata_kunci: String(keyItem.kata_kunci || ''),
        jawaban_siswa: transcript,
        skor,
        max_skor: maxSkor,
        alasan: String(
          found.alasan || (isBlankOrUnreadable
            ? 'Jawaban siswa kosong atau tidak terbaca pada foto sehingga diberi skor 0.'
            : 'Periksa dan sesuaikan skor sesuai penilaian guru.')
        ).trim()
      });
    }

    return {
      exam,
      nama_siswa: manualStudentName || String(rawResult.nama_siswa || '').trim(),
      pgDetail,
      esaiList
    };
  }

  async function handleAnalyze() {
    const exam = getSelectedExam();
    if (!exam) {
      showToast('Pilih ujian terlebih dahulu.', 'warn');
      return;
    }
    if (state.photos.length === 0) {
      showToast('Upload atau ambil minimal 1 foto lembar jawaban.', 'warn');
      return;
    }
    if (!state.settings.gasUrl) {
      showToast('URL Google Apps Script belum diatur.', 'warn');
      populateSettingsModal();
      openModal('settingsModal');
      return;
    }

    const manualName = $('#scanStudentName').value.trim();
    const model = state.settings.geminiModel || DEFAULT_GEMINI_MODEL;

    $('#scanSetupView').classList.add('hidden');
    $('#verificationView').classList.add('hidden');
    $('#scanLoadingView').classList.remove('hidden');
    $('#loadingTitle').textContent = 'Memeriksa Lembar Jawaban...';
    $('#loadingSubtitle').textContent = `Mengirim ${state.photos.length} foto melalui Apps Script ke ${model}...`;

    try {
      const res = await gasPost({
        action: 'periksa_ai',
        model,
        systemInstruction: buildGeminiSystemInstruction(),
        prompt: buildGeminiPrompt(exam, manualName),
        images: state.photos.map((photo) => ({
          mime_type: photo.mimeType,
          data: photo.base64
        }))
      });

      if (!isGasSuccess(res)) {
        throw new Error(res.message || 'Gagal memeriksa lembar jawaban via Apps Script.');
      }

      const parsed = (res.data && typeof res.data === 'object')
        ? res.data
        : extractJsonFromText(res.text || '');
      state.currentVerification = normalizeVerificationData(exam, parsed, manualName);

      renderVerificationView();
      $('#scanLoadingView').classList.add('hidden');
      $('#verificationView').classList.remove('hidden');
      window.scrollTo({ top: 0, behavior: 'smooth' });
      showToast('Pemeriksaan selesai! Silakan verifikasi sebelum menyimpan.', 'success');
    } catch (err) {
      $('#scanLoadingView').classList.add('hidden');
      $('#scanSetupView').classList.remove('hidden');
      showToast(`Pemeriksaan AI gagal: ${err.message}`, 'error', 6000);
    }
  }

  // ==================== Verification (Human-in-the-Loop) ====================
  function computeCurrentScores() {
    const v = state.currentVerification;
    const bobotPg = Number(v.exam.bobot_pg ?? 70);
    const bobotEsai = Number(v.exam.bobot_esai ?? 30);

    const pgBenar = v.pgDetail.filter((d) => d.benar).length;
    const pgTotal = PG_COUNT;
    const nilaiPg = (pgBenar / pgTotal) * 100;

    const esaiSkor = v.esaiList.reduce((sum, e) => sum + (Number(e.skor) || 0), 0);
    const esaiMax = v.esaiList.reduce((sum, e) => sum + (Number(e.max_skor) || 0), 0) || 100;
    const nilaiEsai = (esaiSkor / esaiMax) * 100;

    const contribPg = nilaiPg * (bobotPg / 100);
    const contribEsai = nilaiEsai * (bobotEsai / 100);
    const nilaiAkhir = Math.round((contribPg + contribEsai) * 10) / 10;

    return {
      pgBenar,
      pgTotal,
      nilaiPg: Math.round(nilaiPg * 10) / 10,
      esaiSkor: Math.round(esaiSkor * 10) / 10,
      esaiMax,
      nilaiEsai: Math.round(nilaiEsai * 10) / 10,
      bobotPg,
      bobotEsai,
      contribPg: Math.round(contribPg * 10) / 10,
      contribEsai: Math.round(contribEsai * 10) / 10,
      nilaiAkhir
    };
  }

  function updateVerificationScoresUI() {
    if (!state.currentVerification) return;
    const s = computeCurrentScores();

    $('#verifyBobotPg').textContent = s.bobotPg;
    $('#verifyBobotEsai').textContent = s.bobotEsai;
    $('#verifyPgSummary').textContent = `${s.pgBenar} / ${s.pgTotal}`;
    $('#verifyPgWeighted').textContent = `Kontribusi: ${formatNumber(s.contribPg)}`;
    $('#verifyEsaiSummary').textContent = `${formatNumber(s.esaiSkor)} / ${s.esaiMax}`;
    $('#verifyEsaiWeighted').textContent = `Kontribusi: ${formatNumber(s.contribEsai)}`;

    $('#pgBenarChip').textContent = `${s.pgBenar} Benar`;
    $('#pgSalahChip').textContent = `${s.pgTotal - s.pgBenar} Salah`;

    const formattedFinal = formatNumber(s.nilaiAkhir);
    $('#finalScoreValue').textContent = formattedFinal;
    $('#stickyFinalScore').textContent = formattedFinal;

    const circle = $('#finalScoreCircle');
    circle.classList.remove('grade--good', 'grade--mid', 'grade--low');
    circle.classList.add(`grade--${gradeClass(s.nilaiAkhir)}`);
  }

  function renderVerifyPgGrid() {
    const grid = $('#verifyPgGrid');
    grid.innerHTML = '';
    state.currentVerification.pgDetail.forEach((item) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `verify-pg-cell ${item.benar ? 'is-correct' : 'is-wrong'}`;
      btn.dataset.pgNo = String(item.no);
      btn.innerHTML = `
        <span class="cell-no">${item.no}</span>
        <span class="cell-ans">${escapeHtml(item.jawaban_siswa || '–')}</span>
        <span class="cell-key">K:${escapeHtml(item.kunci || '?')}</span>
      `;
      btn.title = `Soal ${item.no}: Siswa ${item.jawaban_siswa || 'Kosong'}, Kunci ${item.kunci || '-'}. Ketuk untuk koreksi.`;
      grid.appendChild(btn);
    });
  }

  function renderVerifyEsaiList() {
    const list = $('#verifyEsaiList');
    list.innerHTML = '';
    state.currentVerification.esaiList.forEach((item, idx) => {
      const card = document.createElement('div');
      card.className = 'verify-esai-card';
      card.innerHTML = `
        <div class="verify-esai-head">
          <span class="verify-esai-title">Esai Nomor ${item.no}</span>
          <span class="badge badge--info" id="esaiRatioBadge-${idx}">${formatNumber(item.skor)} / ${item.max_skor}</span>
        </div>
        ${item.kata_kunci ? `<div class="esai-ref"><strong>Kata Kunci Guru:</strong> ${escapeHtml(item.kata_kunci)}</div>` : ''}
        <div class="esai-transcript">
          <strong>Transkripsi Tulisan Siswa</strong>
          ${escapeHtml(item.jawaban_siswa)}
        </div>
        <div class="esai-reason">
          <strong>Alasan Penilaian AI</strong>
          ${escapeHtml(item.alasan)}
        </div>
        <div class="esai-score-control">
          <span class="small muted"><strong>Skor Manual Guru:</strong></span>
          <div class="stepper">
            <button type="button" class="stepper-btn" data-step="-1" data-esai-idx="${idx}" aria-label="Kurangi skor soal ${item.no}">−</button>
            <input
              type="number"
              class="esai-score-input"
              data-esai-idx="${idx}"
              min="0"
              max="${item.max_skor}"
              step="1"
              value="${escapeHtml(item.skor)}"
              aria-label="Skor esai nomor ${item.no}"
            />
            <button type="button" class="stepper-btn" data-step="1" data-esai-idx="${idx}" aria-label="Tambah skor soal ${item.no}">+</button>
            <span class="esai-score-max">/ ${item.max_skor}</span>
          </div>
        </div>
      `;
      list.appendChild(card);
    });
  }

  function renderVerificationView() {
    const v = state.currentVerification;
    $('#verifyStudentName').value = v.nama_siswa;
    $('#verifyExamMeta').textContent = `${v.exam.nama_ujian} • Kelas ${v.exam.kelas}`;

    const photoBar = $('#verifyPhotosBar');
    const chips = $('#verifyPhotoChips');
    if (state.photos.length > 0) {
      photoBar.classList.remove('hidden');
      chips.innerHTML = '';
      state.photos.forEach((p, idx) => {
        const chip = document.createElement('button');
        chip.type = 'button';
        chip.className = 'btn btn--secondary btn--sm';
        chip.textContent = p.label;
        chip.addEventListener('click', () => openLightbox(idx));
        chips.appendChild(chip);
      });
    } else {
      photoBar.classList.add('hidden');
    }

    renderVerifyPgGrid();
    renderVerifyEsaiList();
    updateVerificationScoresUI();
  }

  function openPgOverrideModal(no) {
    const item = state.currentVerification.pgDetail.find((d) => d.no === no);
    if (!item) return;
    state.overridePgNo = no;
    $('#pgOverrideTitle').textContent = `Koreksi Bacaan Soal #${no}`;
    $('#pgOverrideSubtitle').textContent = `Kunci Jawaban: ${item.kunci || '(Kosong)'}`;

    const container = $('#pgOverrideOptions');
    container.innerHTML = '';
    [...PG_OPTIONS, '?'].forEach((opt) => {
      const isActive = opt === '?'
        ? (item.jawaban_siswa === '?' || item.jawaban_siswa === '')
        : item.jawaban_siswa === opt;
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = `override-btn${isActive ? ' is-active' : ''}`;
      btn.textContent = opt === '?' ? '? / Kosong' : opt;
      btn.addEventListener('click', () => {
        item.jawaban_siswa = opt;
        item.benar = Boolean(item.kunci && PG_OPTIONS.includes(opt) && opt === item.kunci);
        renderVerifyPgGrid();
        updateVerificationScoresUI();
        closeModal('pgOverrideModal');
      });
      container.appendChild(btn);
    });

    openModal('pgOverrideModal');
  }

  function resetScanToStart() {
    state.photos = [];
    state.currentVerification = null;
    $('#scanStudentName').value = '';
    $('#cameraInput').value = '';
    $('#galleryInput').value = '';
    renderPhotoPreviews();
    updateAnalyzeButtonState();
    $('#verificationView').classList.add('hidden');
    $('#scanLoadingView').classList.add('hidden');
    $('#scanSetupView').classList.remove('hidden');
  }

  async function handleSaveScore() {
    if (!state.currentVerification) return;
    if (!state.settings.gasUrl) {
      showToast('URL Google Apps Script belum diatur.', 'warn');
      populateSettingsModal();
      openModal('settingsModal');
      return;
    }

    const namaSiswa = $('#verifyStudentName').value.trim();
    if (!namaSiswa) {
      showToast('Masukkan nama siswa sebelum menyimpan nilai.', 'error');
      $('#verifyStudentName').focus();
      return;
    }

    state.currentVerification.nama_siswa = namaSiswa;
    const s = computeCurrentScores();
    const exam = state.currentVerification.exam;

    const btn = $('#saveScoreBtn');
    const origHtml = btn.innerHTML;
    btn.disabled = true;
    btn.innerHTML = '<span>Menyimpan Nilai...</span>';

    try {
      const payload = {
        action: 'simpan_nilai',
        id_ujian: exam.id_ujian || '',
        nama_siswa: namaSiswa,
        kelas: exam.kelas || '',
        nama_ujian: exam.nama_ujian || '',
        pg_benar: s.pgBenar,
        pg_total: s.pgTotal,
        nilai_pg: s.nilaiPg,
        esai_skor: s.esaiSkor,
        esai_max: s.esaiMax,
        nilai_esai: s.nilaiEsai,
        bobot_pg: s.bobotPg,
        bobot_esai: s.bobotEsai,
        nilai_akhir: s.nilaiAkhir,
        detail_pg: state.currentVerification.pgDetail,
        detail_esai: state.currentVerification.esaiList.map(({ no, jawaban_siswa, skor, max_skor, alasan }) => ({
          no,
          jawaban_siswa,
          skor,
          max_skor,
          alasan
        }))
      };

      const res = await gasPost(payload);
      if (!isGasSuccess(res)) {
        throw new Error(res.message || 'Gagal menyimpan nilai siswa.');
      }

      showToast(`Nilai ${namaSiswa} (${formatNumber(s.nilaiAkhir)}) berhasil disimpan!`, 'success', 4000);
      state.rekapLoaded = false;
      resetScanToStart();
      window.scrollTo({ top: 0, behavior: 'smooth' });
    } catch (err) {
      showToast(`Gagal menyimpan nilai: ${err.message}`, 'error', 5000);
    } finally {
      btn.disabled = false;
      btn.innerHTML = origHtml;
    }
  }

  // ==================== Tab 3: Rekap Nilai ====================
  async function fetchRekap() {
    if (!state.settings.gasUrl) {
      $('#rekapLoading').classList.add('hidden');
      $('#rekapTableWrap').classList.add('hidden');
      $('#rekapEmpty').classList.remove('hidden');
      $('#rekapEmptyTitle').textContent = 'Google Sheets belum terhubung';
      $('#rekapEmptyDesc').textContent = 'Masukkan URL Google Apps Script di menu Pengaturan untuk melihat rekap nilai.';
      $('#exportCsvBtn').disabled = true;
      return;
    }

    $('#rekapEmpty').classList.add('hidden');
    $('#rekapTableWrap').classList.add('hidden');
    $('#rekapLoading').classList.remove('hidden');

    try {
      const json = await gasGet('get_rekap');
      if (!isGasSuccess(json) || !Array.isArray(json.data)) {
        throw new Error(json.message || 'Format data rekap tidak valid.');
      }
      state.rekap = json.data;
      state.rekapLoaded = true;
      populateRekapFilters();
      applyRekapFilters();
    } catch (err) {
      $('#rekapEmpty').classList.remove('hidden');
      $('#rekapEmptyTitle').textContent = 'Gagal memuat rekap';
      $('#rekapEmptyDesc').textContent = err.message;
      showToast(`Gagal memuat rekap: ${err.message}`, 'error', 5000);
    } finally {
      $('#rekapLoading').classList.add('hidden');
    }
  }

  function populateRekapFilters() {
    const kelasSel = $('#rekapFilterKelas');
    const ujianSel = $('#rekapFilterUjian');
    const curKelas = kelasSel.value;
    const curUjian = ujianSel.value;

    const kelasSet = [...new Set(state.rekap.map((r) => r.kelas).filter(Boolean))].sort();
    const ujianSet = [...new Set(state.rekap.map((r) => r.nama_ujian).filter(Boolean))].sort();

    kelasSel.innerHTML = '<option value="">Semua Kelas</option>';
    kelasSet.forEach((k) => {
      const opt = document.createElement('option');
      opt.value = k;
      opt.textContent = k;
      kelasSel.appendChild(opt);
    });
    if (kelasSet.includes(curKelas)) kelasSel.value = curKelas;

    ujianSel.innerHTML = '<option value="">Semua Ujian</option>';
    ujianSet.forEach((u) => {
      const opt = document.createElement('option');
      opt.value = u;
      opt.textContent = u;
      ujianSel.appendChild(opt);
    });
    if (ujianSet.includes(curUjian)) ujianSel.value = curUjian;
  }

  function applyRekapFilters() {
    const query = $('#rekapSearch').value.trim().toLowerCase();
    const kelas = $('#rekapFilterKelas').value;
    const ujian = $('#rekapFilterUjian').value;

    state.rekapFiltered = state.rekap.filter((r) => {
      if (query && !String(r.nama_siswa || '').toLowerCase().includes(query)) return false;
      if (kelas && r.kelas !== kelas) return false;
      if (ujian && r.nama_ujian !== ujian) return false;
      return true;
    });

    renderRekapStats(state.rekapFiltered);
    renderRekapTable(state.rekapFiltered);
  }

  function renderRekapStats(rows) {
    $('#statTotal').textContent = String(rows.length);
    if (rows.length === 0) {
      $('#statAvg').textContent = '-';
      $('#statMax').textContent = '-';
      $('#statMin').textContent = '-';
      return;
    }
    const scores = rows.map((r) => Number(r.nilai_akhir) || 0);
    const avg = scores.reduce((a, b) => a + b, 0) / scores.length;
    $('#statAvg').textContent = formatNumber(avg);
    $('#statMax').textContent = formatNumber(Math.max(...scores));
    $('#statMin').textContent = formatNumber(Math.min(...scores));
  }

  function renderRekapTable(rows) {
    const tbody = $('#rekapTableBody');
    const wrap = $('#rekapTableWrap');
    const empty = $('#rekapEmpty');
    const exportBtn = $('#exportCsvBtn');

    if (rows.length === 0) {
      wrap.classList.add('hidden');
      empty.classList.remove('hidden');
      $('#rekapEmptyTitle').textContent = state.rekap.length === 0 ? 'Belum ada data rekap' : 'Tidak ada data yang cocok';
      $('#rekapEmptyDesc').textContent = state.rekap.length === 0
        ? 'Hasil pemeriksaan yang Anda simpan akan muncul di sini.'
        : 'Coba ubah kata kunci pencarian atau filter.';
      exportBtn.disabled = true;
      return;
    }

    empty.classList.add('hidden');
    wrap.classList.remove('hidden');
    exportBtn.disabled = false;
    tbody.innerHTML = '';

    rows.forEach((r) => {
      const tr = document.createElement('tr');
      const finalScore = Number(r.nilai_akhir) || 0;
      const gCls = gradeClass(finalScore);
      const badgeCls = gCls === 'good' ? 'badge--success' : gCls === 'mid' ? 'badge--warn' : 'badge--danger';

      tr.innerHTML = `
        <td class="student-name-cell">${escapeHtml(r.nama_siswa)}</td>
        <td>${escapeHtml(r.kelas)}</td>
        <td>${escapeHtml(r.nama_ujian)}</td>
        <td class="num">${escapeHtml(r.pg_benar)}/${escapeHtml(r.pg_total || 25)}</td>
        <td class="num">${escapeHtml(formatNumber(r.esai_skor))}/${escapeHtml(r.esai_max || 100)}</td>
        <td class="num"><span class="badge ${badgeCls}">${escapeHtml(formatNumber(finalScore))}</span></td>
      `;
      tbody.appendChild(tr);
    });
  }

  function csvCell(val) {
    const str = String(val ?? '');
    if (/[",\n\r]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  }

  function exportRekapCsv() {
    const rows = state.rekapFiltered;
    if (rows.length === 0) {
      showToast('Tidak ada data untuk diekspor.', 'warn');
      return;
    }
    const header = ['Nama Siswa', 'Kelas', 'Ujian', 'PG Benar', 'PG Total', 'Skor Esai', 'Poin Maks Esai', 'Nilai Akhir'];
    const lines = [header.map(csvCell).join(',')];
    rows.forEach((r) => {
      lines.push([
        r.nama_siswa,
        r.kelas,
        r.nama_ujian,
        r.pg_benar,
        r.pg_total || 25,
        r.esai_skor,
        r.esai_max || 100,
        r.nilai_akhir
      ].map(csvCell).join(','));
    });

    const bom = '\uFEFF';
    const blob = new Blob([bom + lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const dateStr = new Date().toISOString().slice(0, 10);
    a.href = url;
    a.download = `Rekap_Nilai_KoreksiCepat_${dateStr}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast('File CSV berhasil diunduh.', 'success');
  }

  // ==================== Lightbox ====================
  function openLightbox(idx) {
    const photo = state.photos[idx];
    if (!photo) return;
    if (!photo.previewSupported) {
      showToast(`Pratinjau ${photo.extLabel || 'file'} tidak didukung di browser ini, tetapi file asli tetap siap dikirim ke Gemini AI.`, 'info', 4000);
      return;
    }
    $('#lightboxImg').src = photo.dataUrl;
    $('#lightboxCaption').textContent = `${photo.label} (${photo.sizeKB} KB)`;
    openModal('lightboxModal');
  }

  // ==================== Event Bindings ====================
  function bindEvents() {
    // Tabs
    $$('.nav-tab').forEach((btn) => {
      btn.addEventListener('click', () => switchTab(btn.dataset.tab));
    });

    // Settings triggers
    ['#openSettingsBtn', '#statusPillBtn', '#bannerSettingsBtn'].forEach((sel) => {
      $(sel).addEventListener('click', () => {
        populateSettingsModal();
        openModal('settingsModal');
      });
    });

    // Close modals
    $$('[data-close]').forEach((el) => {
      el.addEventListener('click', () => closeModal(el.dataset.close));
    });
    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        $$('.modal').forEach((m) => {
          if (!m.classList.contains('hidden')) closeModal(m.id);
        });
        return;
      }
      if (e.code === 'Space' && state.camera.isOpen && $('#lightboxModal').classList.contains('hidden')) {
        const tag = (e.target && e.target.tagName) ? e.target.tagName.toUpperCase() : '';
        const allowButton = tag !== 'BUTTON' || e.target.id === 'shutterBtn';
        if (tag !== 'INPUT' && tag !== 'TEXTAREA' && tag !== 'SELECT' && allowButton && !$('#shutterBtn').disabled) {
          e.preventDefault();
          captureFromCameraVideo();
        }
      }
    });

    window.addEventListener('pagehide', stopCameraStream);

    // Reset GAS URL to default
    $('#resetGasUrlBtn').addEventListener('click', () => {
      $('#gasUrlInput').value = DEFAULT_SCRIPT_URL;
      showToast('URL dikembalikan ke default. Klik Simpan Pengaturan untuk menerapkan.', 'info');
    });

    // Save settings
    $('#settingsForm').addEventListener('submit', (e) => {
      e.preventDefault();
      state.settings.gasUrl = $('#gasUrlInput').value.trim() || DEFAULT_SCRIPT_URL;
      state.settings.geminiModel = $('#geminiModelInput').value || DEFAULT_GEMINI_MODEL;
      saveSettings();
      state.examsLoaded = false;
      state.rekapLoaded = false;
      closeModal('settingsModal');
      showToast('Pengaturan berhasil disimpan di browser.', 'success');
      if (state.activeTab === 'scan') fetchExams({ silent: true });
      if (state.activeTab === 'rekap') fetchRekap();
    });

    // Test GAS connection
    $('#testConnBtn').addEventListener('click', async () => {
      const url = $('#gasUrlInput').value.trim() || DEFAULT_SCRIPT_URL;
      const box = $('#testConnResult');
      box.className = 'test-result';
      box.textContent = 'Mengetes koneksi ke Google Sheets & Apps Script...';
      box.classList.remove('hidden');

      try {
        const sep = url.includes('?') ? '&' : '?';
        const [kunciResp, pingResp] = await Promise.all([
          fetch(`${url}${sep}action=get_kunci&_t=${Date.now()}`, { redirect: 'follow' }),
          fetch(`${url}${sep}action=ping&_t=${Date.now()}`, { redirect: 'follow' }).catch(() => null)
        ]);
        const json = await kunciResp.json();
        if (!isGasSuccess(json)) {
          throw new Error(json.message || 'Status respons tidak valid');
        }
        const count = Array.isArray(json.data) ? json.data.length : 0;
        let aiNote = '';
        if (pingResp && pingResp.ok) {
          try {
            const pingJson = await pingResp.json();
            if (pingJson && Array.isArray(pingJson.actions)) {
              const hasPeriksaAi = pingJson.actions.includes('periksa_ai');
              if (!hasPeriksaAi) {
                aiNote = ' Endpoint periksa_ai belum terdeteksi (update & deploy ulang Code.gs).';
              } else if (pingJson.ai_configured === false) {
                aiNote = ' GEMINI_API_KEY belum diatur di Script Properties.';
              } else if (pingJson.ai_configured === true) {
                aiNote = ' Endpoint AI siap digunakan.';
              }
            }
          } catch (_) {
            // Ignore optional ping parse error
          }
        }
        box.className = 'test-result is-ok';
        box.textContent = `Berhasil terhubung! Ditemukan ${count} kunci ujian tersimpan.${aiNote}`;
      } catch (err) {
        box.className = 'test-result is-err';
        box.textContent = `Gagal terhubung: ${err.message}`;
      }
    });

    // Script modal
    $('#gasCodePreview').textContent = GAS_CODE_TEMPLATE;
    $('#openScriptGuideBtn').addEventListener('click', () => openModal('scriptModal'));
    $('#copyGasCodeBtn').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(GAS_CODE_TEMPLATE);
        showToast('Kode Code.gs berhasil disalin!', 'success');
      } catch (_) {
        showToast('Gagal menyalin otomatis. Silakan blok dan salin manual.', 'warn');
      }
    });

    // Tab 1: Form inputs
    $('#namaUjian').addEventListener('input', (e) => {
      state.draft.nama_ujian = e.target.value;
      persistDraft();
      updateKunciIndicators();
    });
    $('#kelasUjian').addEventListener('input', (e) => {
      state.draft.kelas = e.target.value;
      persistDraft();
      updateKunciIndicators();
    });
    $('#bobotPg').addEventListener('input', (e) => {
      const val = clamp(Number(e.target.value) || 0, 0, 100);
      state.draft.bobot_pg = val;
      if ($('#autoBalanceBobot').checked) {
        state.draft.bobot_esai = 100 - val;
        $('#bobotEsai').value = state.draft.bobot_esai;
      }
      persistDraft();
      updateKunciIndicators();
    });
    $('#bobotEsai').addEventListener('input', (e) => {
      const val = clamp(Number(e.target.value) || 0, 0, 100);
      state.draft.bobot_esai = val;
      if ($('#autoBalanceBobot').checked) {
        state.draft.bobot_pg = 100 - val;
        $('#bobotPg').value = state.draft.bobot_pg;
      }
      persistDraft();
      updateKunciIndicators();
    });

    // PG grid click delegation
    $('#pgKeyGrid').addEventListener('click', (e) => {
      const btn = e.target.closest('.pg-opt-btn');
      if (!btn) return;
      const no = btn.dataset.no;
      const opt = btn.dataset.opt;
      const current = state.draft.kunci_pg[no];
      const next = current === opt ? '' : opt;
      state.draft.kunci_pg[no] = next;

      const row = btn.closest('.pg-row');
      row.classList.toggle('is-answered', Boolean(next));
      row.querySelectorAll('.pg-opt-btn').forEach((b) => {
        const active = b.dataset.opt === next;
        b.classList.toggle('is-selected', active);
        b.setAttribute('aria-pressed', active ? 'true' : 'false');
      });

      persistDraft();
      updateKunciIndicators();
    });

    // Esai inputs delegation
    $('#esaiKeyList').addEventListener('input', (e) => {
      const idx = Number(e.target.dataset.esaiIdx);
      if (!Number.isInteger(idx)) return;
      if (e.target.tagName === 'TEXTAREA') {
        state.draft.kunci_esai[idx].kata_kunci = e.target.value;
      } else if (e.target.classList.contains('esai-max-input')) {
        state.draft.kunci_esai[idx].max_skor = clamp(Number(e.target.value) || 0, 0, 100);
      }
      persistDraft();
      updateKunciIndicators();
    });

    // Reset draft
    $('#resetKeyFormBtn').addEventListener('click', () => {
      if (!window.confirm('Reset seluruh isian form kunci jawaban?')) return;
      state.draft = createEmptyDraft();
      syncDraftFormInputs();
      renderPgKeyGrid();
      renderEsaiKeyList();
      persistDraft();
      showToast('Form kunci jawaban telah direset.', 'info');
    });

    // Save key submit
    $('#kunciForm').addEventListener('submit', handleSaveKey);

    // Tab 2: Scan Ujian
    $('#refreshExamsBtn').addEventListener('click', () => fetchExams());
    $('#selectExam').addEventListener('change', renderSelectedExamInfo);

    $('#capturePhotoBtn').addEventListener('click', openCameraModal);
    $('#nativeCameraBtn').addEventListener('click', () => $('#cameraInput').click());
    $('#pickGalleryBtn').addEventListener('click', () => $('#galleryInput').click());

    // Live camera modal controls
    $('#shutterBtn').addEventListener('click', () => captureFromCameraVideo());
    $('#switchCameraBtn').addEventListener('click', () => switchCamera());
    $('#cameraDeviceSelect').addEventListener('change', (e) => {
      state.camera.deviceId = e.target.value;
      startCameraStream({ deviceId: e.target.value });
    });
    $('#cameraRetryBtn').addEventListener('click', () => startCameraStream());
    $('#cameraFallbackNativeBtn').addEventListener('click', () => {
      closeModal('cameraModal');
      $('#cameraInput').click();
    });
    $('#cameraFallbackGalleryBtn').addEventListener('click', () => {
      closeModal('cameraModal');
      $('#galleryInput').click();
    });
    $('#cameraDoneBtn').addEventListener('click', () => closeModal('cameraModal'));
    $('#cameraLastThumbBtn').addEventListener('click', (e) => {
      const idx = Number(e.currentTarget.dataset.previewIdx);
      if (Number.isInteger(idx) && idx >= 0) openLightbox(idx);
    });
    $('#cameraInput').addEventListener('change', (e) => {
      handleFilesSelected(e.target.files);
      e.target.value = '';
    });
    $('#galleryInput').addEventListener('change', (e) => {
      handleFilesSelected(e.target.files);
      e.target.value = '';
    });

    $('#photoPreviewGrid').addEventListener('click', (e) => {
      const rem = e.target.closest('[data-remove-idx]');
      if (rem) {
        const idx = Number(rem.dataset.removeIdx);
        state.photos.splice(idx, 1);
        renderPhotoPreviews();
        updateAnalyzeButtonState();
        return;
      }
      const zoom = e.target.closest('[data-zoom-idx]');
      if (zoom) {
        openLightbox(Number(zoom.dataset.zoomIdx));
      }
    });

    $('#analyzeBtn').addEventListener('click', handleAnalyze);
    $('#backToScanBtn').addEventListener('click', () => {
      if (window.confirm('Kembali ke halaman scan? Perubahan skor yang belum disimpan akan hilang.')) {
        $('#verificationView').classList.add('hidden');
        $('#scanSetupView').classList.remove('hidden');
      }
    });

    // Verification PG override
    $('#verifyPgGrid').addEventListener('click', (e) => {
      const cell = e.target.closest('.verify-pg-cell');
      if (!cell) return;
      openPgOverrideModal(Number(cell.dataset.pgNo));
    });

    // Verification Esai manual score edits
    $('#verifyEsaiList').addEventListener('input', (e) => {
      if (!e.target.classList.contains('esai-score-input')) return;
      const idx = Number(e.target.dataset.esaiIdx);
      const item = state.currentVerification.esaiList[idx];
      if (!item) return;
      const raw = Number(e.target.value);
      item.skor = Number.isFinite(raw) ? clamp(raw, 0, item.max_skor) : 0;
      const badge = $(`#esaiRatioBadge-${idx}`);
      if (badge) badge.textContent = `${formatNumber(item.skor)} / ${item.max_skor}`;
      updateVerificationScoresUI();
    });

    $('#verifyEsaiList').addEventListener('click', (e) => {
      const stepBtn = e.target.closest('.stepper-btn');
      if (!stepBtn) return;
      const idx = Number(stepBtn.dataset.esaiIdx);
      const delta = Number(stepBtn.dataset.step);
      const item = state.currentVerification.esaiList[idx];
      if (!item) return;
      item.skor = clamp((Number(item.skor) || 0) + delta, 0, item.max_skor);
      const input = stepBtn.parentElement.querySelector('.esai-score-input');
      if (input) input.value = item.skor;
      const badge = $(`#esaiRatioBadge-${idx}`);
      if (badge) badge.textContent = `${formatNumber(item.skor)} / ${item.max_skor}`;
      updateVerificationScoresUI();
    });

    $('#saveScoreBtn').addEventListener('click', handleSaveScore);

    // Tab 3: Rekap
    $('#refreshRekapBtn').addEventListener('click', () => fetchRekap());
    $('#exportCsvBtn').addEventListener('click', exportRekapCsv);
    $('#rekapSearch').addEventListener('input', applyRekapFilters);
    $('#rekapFilterKelas').addEventListener('change', applyRekapFilters);
    $('#rekapFilterUjian').addEventListener('change', applyRekapFilters);
  }

  // ==================== Init ====================
  function init() {
    loadSettings();
    loadDraft();
    syncDraftFormInputs();
    renderPgKeyGrid();
    renderEsaiKeyList();
    updateAnalyzeButtonState();
    bindEvents();

    if (state.settings.gasUrl) {
      fetchExams({ silent: true });
    } else {
      $('#selectExam').innerHTML = '<option value="">-- Atur URL Google Sheets di Pengaturan --</option>';
    }
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init);
  } else {
    init();
  }
})();

