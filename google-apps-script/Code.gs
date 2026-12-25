/**
 * KoreksiCepat - Google Apps Script Backend
 *
 * Cara Deploy:
 * 1. Buat Google Spreadsheet baru.
 * 2. Buka Extensions -> Apps Script.
 * 3. Hapus semua kode lama, tempel file ini, lalu Save.
 * 4. Tambahkan API Key Gemini di Project Settings -> Script Properties:
 *    - Property: GEMINI_API_KEY
 *    - Value   : (API Key dari Google AI Studio)
 * 5. Klik Deploy -> New deployment -> Web app.
 * 6. Execute as: Me | Who has access: Anyone.
 * 7. Salin URL Web App jika ingin mengganti URL default di menu Pengaturan.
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
    kunciSheet.appendRow([
      'id_ujian',
      'nama_ujian',
      'kelas',
      'bobot_pg',
      'bobot_esai',
      'kunci_pg_json',
      'kunci_esai_json',
      'updated_at'
    ]);
    kunciSheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  }

  var rekapSheet = ss.getSheetByName(SHEET_REKAP);
  if (!rekapSheet) {
    rekapSheet = ss.insertSheet(SHEET_REKAP);
    rekapSheet.appendRow([
      'timestamp',
      'id_ujian',
      'nama_siswa',
      'kelas',
      'nama_ujian',
      'pg_benar',
      'pg_total',
      'nilai_pg',
      'esai_skor',
      'esai_max',
      'nilai_esai',
      'bobot_pg',
      'bobot_esai',
      'nilai_akhir',
      'detail_pg_json',
      'detail_esai_json'
    ]);
    rekapSheet.getRange(1, 1, 1, 16).setFontWeight('bold');
  }

  return { kunciSheet: kunciSheet, rekapSheet: rekapSheet };
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function safeParseJson(value, fallback) {
  try {
    return typeof value === 'string' && value.trim() ? JSON.parse(value) : fallback;
  } catch (err) {
    return fallback;
  }
}

function extractJsonFromGeminiText(rawText) {
  var cleaned = String(rawText || '').trim();
  if (cleaned.indexOf('```') === 0) {
    cleaned = cleaned.replace(/^```(?:json)?\s*/i, '').replace(/\s*```$/, '').trim();
  }
  try {
    return JSON.parse(cleaned);
  } catch (err) {
    var start = cleaned.indexOf('{');
    var end = cleaned.lastIndexOf('}');
    if (start !== -1 && end > start) {
      return JSON.parse(cleaned.slice(start, end + 1));
    }
    throw new Error('Hasil dari Gemini bukan format JSON yang valid.');
  }
}

function handlePeriksaAi(body) {
  var props = PropertiesService.getScriptProperties();
  var apiKey = String(props.getProperty('GEMINI_API_KEY') || '').trim();
  if (!apiKey) {
    return jsonResponse({
      status: 'error',
      message: 'GEMINI_API_KEY belum diatur di Project Settings -> Script Properties pada Google Apps Script.'
    });
  }

  var images = Array.isArray(body.images) ? body.images : [];
  if (images.length === 0) {
    return jsonResponse({
      status: 'error',
      message: 'Minimal 1 foto lembar jawaban wajib dikirim untuk pemeriksaan AI.'
    });
  }

  var prompt = String(body.prompt || '').trim();
  if (!prompt) {
    return jsonResponse({
      status: 'error',
      message: 'Prompt pemeriksaan AI tidak boleh kosong.'
    });
  }

  var requestedModel = String(body.model || DEFAULT_GEMINI_MODEL).trim();
  var model = ALLOWED_GEMINI_MODELS.indexOf(requestedModel) !== -1
    ? requestedModel
    : DEFAULT_GEMINI_MODEL;

  var parts = [{ text: prompt }];
  for (var i = 0; i < images.length; i++) {
    var img = images[i] || {};
    var b64 = String(img.data || '').trim();
    if (!b64) continue;
    var mimeType = String(img.mime_type || 'image/jpeg').trim().toLowerCase();
    if (mimeType.indexOf('image/') !== 0) mimeType = 'image/jpeg';
    parts.push({
      inline_data: {
        mime_type: mimeType,
        data: b64
      }
    });
  }

  if (parts.length < 2) {
    return jsonResponse({
      status: 'error',
      message: 'Data gambar base64 tidak valid atau kosong.'
    });
  }

  var geminiPayload = {
    contents: [{ parts: parts }],
    generationConfig: {
      temperature: 0,
      responseMimeType: 'application/json'
    }
  };

  var sysInstruction = String(body.systemInstruction || '').trim();
  if (sysInstruction) {
    geminiPayload.systemInstruction = {
      parts: [{ text: sysInstruction }]
    };
  }

  var endpoint = 'https://generativelanguage.googleapis.com/v1beta/models/'
    + encodeURIComponent(model)
    + ':generateContent?key='
    + encodeURIComponent(apiKey);

  var resp = UrlFetchApp.fetch(endpoint, {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    payload: JSON.stringify(geminiPayload)
  });

  var statusCode = resp.getResponseCode();
  var respText = resp.getContentText() || '';
  var respJson = safeParseJson(respText, null);

  if (statusCode < 200 || statusCode >= 300) {
    var errMsg = (respJson && respJson.error && respJson.error.message)
      ? respJson.error.message
      : ('Gemini API HTTP ' + statusCode);
    return jsonResponse({
      status: 'error',
      message: errMsg,
      code: statusCode
    });
  }

  if (!respJson || !Array.isArray(respJson.candidates) || respJson.candidates.length === 0) {
    var blockReason = (respJson && respJson.promptFeedback && respJson.promptFeedback.blockReason)
      ? (' (' + respJson.promptFeedback.blockReason + ')')
      : '';
    return jsonResponse({
      status: 'error',
      message: 'Gemini tidak mengembalikan hasil' + blockReason + '. Pastikan foto jelas dan coba lagi.'
    });
  }

  var candidateParts = (respJson.candidates[0].content && Array.isArray(respJson.candidates[0].content.parts))
    ? respJson.candidates[0].content.parts
    : [];
  var textChunks = [];
  for (var p = 0; p < candidateParts.length; p++) {
    if (candidateParts[p] && candidateParts[p].text) {
      textChunks.push(String(candidateParts[p].text));
    }
  }
  var candidateText = textChunks.join('').trim();
  if (!candidateText) {
    return jsonResponse({
      status: 'error',
      message: 'Respon teks dari Gemini kosong. Pastikan foto jelas dan coba lagi.'
    });
  }

  var parsedData = extractJsonFromGeminiText(candidateText);
  return jsonResponse({
    status: 'ok',
    model: model,
    data: parsedData,
    text: candidateText
  });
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
          id_ujian: String(row[0]),
          nama_ujian: String(row[1]),
          kelas: String(row[2]),
          bobot_pg: Number(row[3]) || 70,
          bobot_esai: Number(row[4]) || 30,
          kunci_pg: safeParseJson(row[5], {}),
          kunci_esai: safeParseJson(row[6], []),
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
          timestamp: r[0] ? String(r[0]) : '',
          id_ujian: String(r[1] || ''),
          nama_siswa: String(r[2] || ''),
          kelas: String(r[3] || ''),
          nama_ujian: String(r[4] || ''),
          pg_benar: Number(r[5]) || 0,
          pg_total: Number(r[6]) || 25,
          nilai_pg: Number(r[7]) || 0,
          esai_skor: Number(r[8]) || 0,
          esai_max: Number(r[9]) || 100,
          nilai_esai: Number(r[10]) || 0,
          bobot_pg: Number(r[11]) || 70,
          bobot_esai: Number(r[12]) || 30,
          nilai_akhir: Number(r[13]) || 0,
          detail_pg: safeParseJson(r[14], []),
          detail_esai: safeParseJson(r[15], [])
        });
      }
      rekap.reverse();
      return jsonResponse({ status: 'ok', data: rekap });
    }

    var hasGeminiKey = Boolean(String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim());
    return jsonResponse({
      status: 'ok',
      message: 'KoreksiCepat Apps Script aktif',
      ai_configured: hasGeminiKey,
      default_model: DEFAULT_GEMINI_MODEL,
      actions: ['get_kunci', 'get_rekap', 'simpan_kunci', 'simpan_nilai', 'periksa_ai']
    });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    var body = JSON.parse(raw);
    var action = body.action ? String(body.action) : '';
    var nowIso = new Date().toISOString();

    if (action === 'periksa_ai') {
      return handlePeriksaAi(body);
    }

    var sheets = getOrCreateSheets();

    if (action === 'simpan_kunci') {
      var idUjian = body.id_ujian ? String(body.id_ujian) : ('UJ-' + new Date().getTime());
      var namaUjian = String(body.nama_ujian || '').trim();
      var kelas = String(body.kelas || '').trim();
      var bobotPg = Number(body.bobot_pg);
      var bobotEsai = Number(body.bobot_esai);
      if (isNaN(bobotPg)) bobotPg = 70;
      if (isNaN(bobotEsai)) bobotEsai = 30;

      if (!namaUjian || !kelas) {
        return jsonResponse({ status: 'error', message: 'Nama ujian dan kelas wajib diisi.' });
      }

      var rowValues = [
        idUjian,
        namaUjian,
        kelas,
        bobotPg,
        bobotEsai,
        JSON.stringify(body.kunci_pg || {}),
        JSON.stringify(body.kunci_esai || []),
        nowIso
      ];

      // Upsert berdasarkan id_ujian atau pasangan nama_ujian + kelas
      var existing = sheets.kunciSheet.getDataRange().getValues();
      var updatedRow = -1;
      for (var i = 1; i < existing.length; i++) {
        var sameId = String(existing[i][0]) === idUjian;
        var sameNameClass =
          String(existing[i][1]).trim().toLowerCase() === namaUjian.toLowerCase() &&
          String(existing[i][2]).trim().toLowerCase() === kelas.toLowerCase();
        if (sameId || sameNameClass) {
          updatedRow = i + 1;
          rowValues[0] = String(existing[i][0]) || idUjian;
          break;
        }
      }

      if (updatedRow > 0) {
        sheets.kunciSheet.getRange(updatedRow, 1, 1, rowValues.length).setValues([rowValues]);
      } else {
        sheets.kunciSheet.appendRow(rowValues);
      }

      return jsonResponse({
        status: 'ok',
        message: 'Kunci jawaban berhasil disimpan',
        id_ujian: rowValues[0],
        updated: updatedRow > 0
      });
    }

    if (action === 'simpan_nilai') {
      var namaSiswa = String(body.nama_siswa || '').trim();
      if (!namaSiswa) {
        return jsonResponse({ status: 'error', message: 'Nama siswa wajib diisi.' });
      }

      sheets.rekapSheet.appendRow([
        nowIso,
        String(body.id_ujian || ''),
        namaSiswa,
        String(body.kelas || ''),
        String(body.nama_ujian || ''),
        Number(body.pg_benar) || 0,
        Number(body.pg_total) || 25,
        Number(body.nilai_pg) || 0,
        Number(body.esai_skor) || 0,
        Number(body.esai_max) || 100,
        Number(body.nilai_esai) || 0,
        Number(body.bobot_pg) || 70,
        Number(body.bobot_esai) || 30,
        Number(body.nilai_akhir) || 0,
        JSON.stringify(body.detail_pg || []),
        JSON.stringify(body.detail_esai || [])
      ]);

      return jsonResponse({
        status: 'ok',
        message: 'Nilai siswa berhasil disimpan ke rekap'
      });
    }

    return jsonResponse({ status: 'error', message: 'Action tidak dikenali: ' + action });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.message || String(err) });
  }
}

