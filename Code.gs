const SPREADSHEET_ID = '1G9xUZrrFN10nXeggxTL65RTDw55uWeHhNGznqQCGWSc';
const SNAPSHOT_SHEET = 'SIMPTK_SNAPSHOT_V1';
const SNAPSHOT_CHUNKS_SHEET = 'SIMPTK_SNAP_CHUNKS';
const ABSEN_SHEET = 'ABSEN_PENGAWAS_V1';
const ABSEN_ROWS_SHEET = 'ABSEN_PENGAWAS_ROWS';
const LOGIN_LOG_SHEET = 'RIWAYAT_LOGIN_V1';
const MAX_CELL_CHARS = 45000;

function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = String(params.action || '').trim();

    if (action === 'verify_login') {
      const userKey = String(params.user || '').trim().toUpperCase();
      const pinKey = String(params.pin || '').trim();
      const snap = readSnapshotPayload();
      const users = (snap && Array.isArray(snap.users) && snap.users.length > 0)
        ? snap.users
        : buildDefaultUsersFromGtk((snap && snap.gtk) || []);

      const found = users.find(u =>
        String(u.kode || '').trim().toUpperCase() === userKey ||
        (u.nip && String(u.nip).trim() === userKey) ||
        String(u.nama || '').trim().toUpperCase() === userKey
      );

      if (!found) {
        return jsonOut({ status: 'err', message: 'Akun GTK tidak ditemukan di database.' });
      }

      const isAdmin = (
        found.kode === 'RM' ||
        found.kode === 'HP' ||
        found.role === 'Kepala Madrasah' ||
        found.role === 'Admin / Waka Kurikulum'
      );
      const expectedPin = (found.pin && String(found.pin).trim())
        ? String(found.pin).trim()
        : (isAdmin ? '123456' : '1234');

      if (pinKey !== expectedPin) {
        return jsonOut({ status: 'err', message: 'PIN keamanan akun tidak sesuai.' });
      }

      const userObj = {
        gtkId: found.gtkId || found.id || found.kode,
        kode: found.kode,
        nama: found.nama,
        nip: found.nip || '',
        role: found.role || (isAdmin ? 'Admin / Waka Kurikulum' : 'Guru')
      };
      appendLoginLogRow(userObj);
      return jsonOut({ status: 'ok', user: userObj });
    }

    if (action === 'get_absen_pengawas') {
      const absMap = readAbsensiMap();
      return jsonOut({ status: 'ok', absensiPengawas: absMap });
    }

    if (action === 'load_simptk') {
      const snap = readSnapshotPayload();
      const absMap = readAbsensiMap();
      const serverLogins = readLoginLogRows();
      if (!snap && Object.keys(absMap).length === 0 && serverLogins.length === 0) {
        return jsonOut({ status: 'empty', message: 'Snapshot belum tersedia.' });
      }
      const baseSnap = snap || {};
      if (!baseSnap.asesmen2026) baseSnap.asesmen2026 = {};
      baseSnap.asesmen2026.absensiPengawas = {
        ...(baseSnap.asesmen2026.absensiPengawas || {}),
        ...absMap
      };
      baseSnap.loginHistory = mergeServerAndSnapLogins(serverLogins, baseSnap.loginHistory || []);
      return jsonOut({ status: 'ok', payload: baseSnap });
    }

    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('SIM-PTK MIN 4 Batang Hari')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return jsonOut({ status: 'err', message: err.message || String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);
    const action = String(body.action || '').trim();

    if (action === 'save_absen_pengawas') {
      const absMap = body.absensiPengawas || {};
      writeAbsensiMap(absMap, body.updatedBy || 'Pengawas');
      return jsonOut({ status: 'ok', message: 'Absensi pengawas tersimpan.' });
    }

    if (action === 'save_simptk') {
      const payload = body.payload || {};
      writeSnapshotPayload(payload, body.updatedBy || 'SIM-PTK Web');
      if (payload.asesmen2026 && payload.asesmen2026.absensiPengawas) {
        writeAbsensiMap(payload.asesmen2026.absensiPengawas, body.updatedBy || 'SIM-PTK Web');
      }
      return jsonOut({ status: 'ok', message: 'Data SIM-PTK tersimpan.' });
    }

    return jsonOut({ status: 'err', message: 'Action tidak dikenal: ' + action });
  } catch (err) {
    return jsonOut({ status: 'err', message: err.message || String(err) });
  }
}

function verifyLoginFromClient(userKey, pinKey) {
  const uKey = String(userKey || '').trim().toUpperCase();
  const pKey = String(pinKey || '').trim();
  const snap = readSnapshotPayload();
  const users = (snap && Array.isArray(snap.users) && snap.users.length > 0)
    ? snap.users
    : buildDefaultUsersFromGtk((snap && snap.gtk) || []);
  const found = users.find(u =>
    String(u.kode || '').trim().toUpperCase() === uKey ||
    (u.nip && String(u.nip).trim() === uKey) ||
    String(u.nama || '').trim().toUpperCase() === uKey
  );
  if (!found) return { status: 'err', message: 'Akun GTK tidak ditemukan.' };
  const isAdmin = (
    found.kode === 'RM' ||
    found.kode === 'HP' ||
    found.role === 'Kepala Madrasah' ||
    found.role === 'Admin / Waka Kurikulum'
  );
  const expectedPin = (found.pin && String(found.pin).trim())
    ? String(found.pin).trim()
    : (isAdmin ? '123456' : '1234');
  if (pKey !== expectedPin) return { status: 'err', message: 'PIN keamanan akun tidak sesuai.' };
  const userObj = {
    gtkId: found.gtkId || found.id || found.kode,
    kode: found.kode,
    nama: found.nama,
    nip: found.nip || '',
    role: found.role || (isAdmin ? 'Admin / Waka Kurikulum' : 'Guru')
  };
  appendLoginLogRow(userObj);
  return { status: 'ok', user: userObj };
}

function loadSimptkForClient() {
  const snap = readSnapshotPayload();
  const absMap = readAbsensiMap();
  const serverLogins = readLoginLogRows();
  if (!snap && Object.keys(absMap).length === 0 && serverLogins.length === 0) return { status: 'empty' };
  const baseSnap = snap || {};
  if (!baseSnap.asesmen2026) baseSnap.asesmen2026 = {};
  baseSnap.asesmen2026.absensiPengawas = {
    ...(baseSnap.asesmen2026.absensiPengawas || {}),
    ...absMap
  };
  baseSnap.loginHistory = mergeServerAndSnapLogins(serverLogins, baseSnap.loginHistory || []);
  return { status: 'ok', payload: baseSnap };
}

function saveSimptkFromClient(payload, updatedBy) {
  writeSnapshotPayload(payload, updatedBy || 'GAS Client');
  if (payload && payload.asesmen2026 && payload.asesmen2026.absensiPengawas) {
    writeAbsensiMap(payload.asesmen2026.absensiPengawas, updatedBy || 'GAS Client');
  }
  return { status: 'ok' };
}

function appendLoginLogRow(userObj) {
  try {
    const sh = getOrCreateSheet(LOGIN_LOG_SHEET, ['log_id', 'kode', 'nama', 'nip', 'role', 'hari', 'tanggal', 'jam', 'timestamp_iso']);
    const now = new Date();
    const tz = 'Asia/Jakarta';
    const hariList = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
    const bulanList = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
    const wibStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm:ss');
    const parts = wibStr.split(' ');
    const dParts = parts[0].split('-');
    const dtLocal = new Date(Number(dParts[0]), Number(dParts[1]) - 1, Number(dParts[2]));
    const hari = hariList[dtLocal.getDay()];
    const tanggal = dParts[2] + ' ' + bulanList[Number(dParts[1]) - 1] + ' ' + dParts[0];
    const jam = parts[1];
    const logId = 'SRV-' + now.getTime();
    sh.appendRow([logId, userObj.kode || '-', userObj.nama || '-', userObj.nip || '-', userObj.role || '-', hari, tanggal, jam, now.toISOString()]);
  } catch (e) {}
}

function readLoginLogRows() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const sh = ss.getSheetByName(LOGIN_LOG_SHEET);
    if (!sh || sh.getLastRow() < 2) return [];
    const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    return vals.map(r => ({
      id: String(r[0] || ''),
      kode: String(r[1] || '-'),
      nama: String(r[2] || '-'),
      nip: String(r[3] || '-'),
      role: String(r[4] || '-'),
      hari: String(r[5] || '-'),
      tanggal: String(r[6] || '-'),
      jam: String(r[7] || '-'),
      timestampIso: String(r[8] || '')
    })).reverse();
  } catch (e) {
    return [];
  }
}

function mergeServerAndSnapLogins(serverList, snapList) {
  const seen = {};
  const merged = [];
  const all = [].concat(serverList || [], snapList || []);
  all.forEach(it => {
    if (!it) return;
    const k = it.id || (it.kode + '_' + it.tanggal + '_' + it.jam);
    if (seen[k]) return;
    seen[k] = true;
    merged.push(it);
  });
  merged.sort((a, b) => String(b.timestampIso || '').localeCompare(String(a.timestampIso || '')));
  return merged.slice(0, 300);
}

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length > 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  return sh;
}

function writeSnapshotPayload(payload, updatedBy) {
  const ts = new Date().toISOString();
  const by = String(updatedBy || '');
  const clone = JSON.parse(JSON.stringify(payload || {}));
  if (clone && clone.asesmen2026 && clone.asesmen2026.absensiPengawas) {
    delete clone.asesmen2026.absensiPengawas;
  }
  const jsonStr = JSON.stringify(clone);
  const shChunks = getOrCreateSheet(SNAPSHOT_CHUNKS_SHEET, ['chunk_index', 'updated_at', 'updated_by', 'chunk_json']);
  shChunks.clearContents();
  shChunks.getRange(1, 1, 1, 4).setValues([['chunk_index', 'updated_at', 'updated_by', 'chunk_json']]);

  const rows = [];
  for (let i = 0, idx = 0; i < jsonStr.length; i += MAX_CELL_CHARS, idx++) {
    rows.push([idx, ts, by, jsonStr.slice(i, i + MAX_CELL_CHARS)]);
  }
  if (rows.length > 0) {
    shChunks.getRange(2, 1, rows.length, 4).setValues(rows);
  }

  const shMeta = getOrCreateSheet(SNAPSHOT_SHEET, ['updated_at', 'updated_by', 'summary_info']);
  const infoText = 'CHUNKS:' + rows.length + ' | LEN:' + jsonStr.length;
  if (shMeta.getLastRow() >= 2) {
    shMeta.getRange(2, 1, 1, 3).setValues([[ts, by, infoText]]);
  } else {
    shMeta.appendRow([ts, by, infoText]);
  }
}

function readSnapshotPayload() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const shChunks = ss.getSheetByName(SNAPSHOT_CHUNKS_SHEET);
  if (shChunks && shChunks.getLastRow() >= 2) {
    const vals = shChunks.getRange(2, 1, shChunks.getLastRow() - 1, 4).getValues();
    vals.sort((a, b) => Number(a[0]) - Number(b[0]));
    const fullStr = vals.map(r => String(r[3] || '')).join('');
    if (fullStr) {
      try {
        return JSON.parse(fullStr);
      } catch (e) {}
    }
  }
  const sh = ss.getSheetByName(SNAPSHOT_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const raw = sh.getRange(2, 3).getValue();
  if (!raw || String(raw).indexOf('CHUNKS:') === 0) return null;
  try {
    return JSON.parse(String(raw));
  } catch (e) {
    return null;
  }
}

function writeAbsensiMap(absMap, updatedBy) {
  const ts = new Date().toISOString();
  const by = String(updatedBy || '');
  const mapObj = (absMap && typeof absMap === 'object') ? absMap : {};
  const keys = Object.keys(mapObj);

  const shRows = getOrCreateSheet(ABSEN_ROWS_SHEET, [
    'abs_key', 'hadir', 'waktu_hadir', 'ttd_data_url', 'foto_data_url', 'updated_at', 'updated_by'
  ]);

  const existingMap = {};
  if (shRows.getLastRow() >= 2) {
    const data = shRows.getRange(2, 1, shRows.getLastRow() - 1, 7).getValues();
    data.forEach((row, idx) => {
      const k = String(row[0] || '').trim();
      if (k) {
        existingMap[k] = {
          rowIndex: idx + 2,
          hadir: !!row[1],
          waktuHadir: String(row[2] || ''),
          ttdDataUrl: String(row[3] || ''),
          fotoDataUrl: String(row[4] || '')
        };
      }
    });
  }

  keys.forEach(k => {
    const incoming = mapObj[k] || {};
    const prev = existingMap[k] || { hadir: false, waktuHadir: '', ttdDataUrl: '', fotoDataUrl: '' };
    const mergedTtd = String(incoming.ttdDataUrl || prev.ttdDataUrl || '').slice(0, MAX_CELL_CHARS);
    const mergedFoto = String(incoming.fotoDataUrl || prev.fotoDataUrl || '').slice(0, MAX_CELL_CHARS);
    const mergedHadir = !!(incoming.hadir || prev.hadir || mergedTtd || mergedFoto);
    const mergedWaktu = String(incoming.waktuHadir || prev.waktuHadir || '');

    const rowValues = [String(k), mergedHadir, mergedWaktu, mergedTtd, mergedFoto, ts, by];
    if (prev.rowIndex) {
      shRows.getRange(prev.rowIndex, 1, 1, 7).setValues([rowValues]);
    } else {
      shRows.appendRow(rowValues);
    }
  });

  const shSummary = getOrCreateSheet(ABSEN_SHEET, ['updated_at', 'updated_by', 'summary_count']);
  const totalRows = Math.max(0, shRows.getLastRow() - 1);
  if (shSummary.getLastRow() >= 2) {
    shSummary.getRange(2, 1, 1, 3).setValues([[ts, by, 'TOTAL_ENTRIES:' + totalRows]]);
  } else {
    shSummary.appendRow([ts, by, 'TOTAL_ENTRIES:' + totalRows]);
  }
}

function readAbsensiMap() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const out = {};

  const sh = ss.getSheetByName(ABSEN_SHEET);
  if (sh && sh.getLastRow() >= 2) {
    const raw = sh.getRange(2, 3).getValue();
    if (raw && String(raw).indexOf('TOTAL_ENTRIES:') !== 0) {
      try {
        const legacy = JSON.parse(String(raw));
        if (legacy && typeof legacy === 'object') {
          Object.assign(out, legacy);
        }
      } catch (e) {}
    }
  }

  const shRows = ss.getSheetByName(ABSEN_ROWS_SHEET);
  if (shRows && shRows.getLastRow() >= 2) {
    const data = shRows.getRange(2, 1, shRows.getLastRow() - 1, 5).getValues();
    data.forEach(row => {
      const k = String(row[0] || '').trim();
      if (!k) return;
      const ttd = String(row[3] || '');
      const foto = String(row[4] || '');
      const hadir = !!(row[1] || ttd || foto);
      out[k] = {
        hadir: hadir,
        waktuHadir: String(row[2] || ''),
        ttdDataUrl: ttd,
        fotoDataUrl: foto
      };
    });
  }

  return out;
}

function buildDefaultUsersFromGtk(gtkList) {
  return (gtkList || []).map(g => {
    let role = 'Guru';
    if (g.id === 'KM-01' || g.kode === 'RM') role = 'Kepala Madrasah';
    else if (g.id === 'GR-08' || g.kode === 'HP') role = 'Admin / Waka Kurikulum';
    else if (g.kategori === 'Tenaga Kependidikan') role = 'Tendik';
    return {
      gtkId: g.id,
      kode: g.kode,
      nama: g.nama,
      nip: g.nip || '',
      role: role
    };
  });
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
