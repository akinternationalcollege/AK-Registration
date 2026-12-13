(function () {
  'use strict';

  const CONFIG_STORAGE_KEY = 'akhm_config_v3';
  const SUBS_FALLBACK_KEY = 'akhm_submissions_fallback_v1';
  const IDB_NAME = 'akhm_portal_db';
  const IDB_STORE = 'submissions';

  const DEFAULT_DOCS = [
    { key: 'doc10th', icon: '📄', label: '10th Marksheet', hint: 'Photo or PDF (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'doc12th', icon: '📑', label: '12th Marksheet', hint: 'Photo or PDF (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docMigration12th', icon: '🏫', label: '12th Migration Certificate', hint: 'Migration of 12th class (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docJanaadhar', icon: '🪪', label: 'Jan Aadhaar Card', hint: 'Photo or PDF (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docAadhaar', icon: '🆔', label: 'Aadhaar Card', hint: 'Photo or PDF (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docMool', icon: '🏠', label: 'Mool Niwas (Domicile)', hint: 'Bonafide / Domicile (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docJati', icon: '📜', label: 'Jati Praman Patra (Caste)', hint: 'Caste certificate (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docIncome', icon: '💼', label: 'Income Certificate', hint: 'Family income certificate (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'docPassbook', icon: '🏦', label: 'Bank Passbook', hint: 'Front page photo / PDF (Optional)', multiple: false, maxFiles: 1, enabled: true },
    { key: 'doc4Page', icon: '📚', label: '4-Page Form / Undertaking', hint: 'Up to 4 page photos or 1 PDF (Optional)', multiple: true, maxFiles: 4, enabled: true }
  ];

  const DEFAULT_CONFIG = {
    collegeName: 'AK International College of Hotel Management',
    admissionBadge: 'Admissions Open 2026–27',
    bannerText: 'Admissions Open 2026–27 • Speak with Counselor Chetna Mam at +91 94608 25584 • Almost everything is optional for quick registration!',
    tagline: 'Launch your global career in Hospitality, Culinary Arts, Luxury Resort Operations & Aviation! Fast, joyful student registration — fill basic details now and upload optional documents anytime.',
    counselorName: 'Chetna Mam',
    counselorPhone: '+919460825584',
    counselorNote: '"Welcome future hospitality leaders! Only Name, Parents\' Names, 2 Contacts, Age, Gender & Address are required. Everything else is completely optional!"',
    theme: 'coral-pop',
    highlights: [
      '👨‍🍳 100% Practical Kitchens',
      '✈️ Global Internship Placements',
      '🎓 Scholarship Support',
      '⚡ 2-Min Quick Apply'
    ],
    courses: [
      'BHM Degree (4 Years)',
      'B.Voc Degree (3 Years)',
      'Advance Diploma in BHM (2 Years)',
      'Diploma in BHM (1 Year)'
    ],
    docDefs: DEFAULT_DOCS,
    customFields: [],
    payment: {
      showPayment: true,
      upiId: '9460825584@upi',
      payeeName: 'AK International College (Chetna Mam)',
      mobile: '+919460825584',
      feeAmount: 2500,
      qrMinutes: 10,
      bankVerifyApi: ''
    },
    webhookUrl: '',
    adminPin: 'CHETANA2026'
  };

  const APPS_SCRIPT_TEMPLATE = `function getOrCreateSheet(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0 && headers) sheet.appendRow(headers);
  return sheet;
}

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheets()[0];
    var rows = sheet.getDataRange().getValues();
    var reqUser = (e && e.parameter && e.parameter.username) ? String(e.parameter.username).trim().toLowerCase() : '';
    var submissions = [];
    for (var i = 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r[1]) continue;
      var uname = String(r[24] || '').trim().toLowerCase();
      if (reqUser && uname !== reqUser) continue;
      var extra = {};
      try { extra = r[22] ? JSON.parse(r[22]) : {}; } catch (ex) {}
      submissions.push({
        createdAt: r[0] || '',
        regId: String(r[1]),
        studentName: r[2] || '',
        fatherName: r[3] || '',
        motherName: r[4] || '',
        studentContact: String(r[5] || ''),
        fatherContact: String(r[6] || ''),
        age: String(r[7] || ''),
        gender: r[8] || '',
        address: r[9] || '',
        course: r[10] || '',
        email: r[11] || '',
        dob: r[12] || '',
        category: r[13] || '',
        tenthPercent: r[14] || '',
        twelfthPercent: r[15] || '',
        aadhaarNumber: String(r[16] || ''),
        janaadhaarNumber: String(r[17] || ''),
        payment: { status: r[18] || 'Unpaid', utr: String(r[19] || ''), amount: Number(r[20] || 2500) },
        counselorRemark: r[23] || '',
        username: r[24] || '',
        documentTextNotes: r[25] || '',
        docDetailsSummary: r[26] || '',
        customValues: extra
      });
    }
    var cfgRaw = PropertiesService.getScriptProperties().getProperty('AKHM_SITE_CONFIG');
    var config = cfgRaw ? JSON.parse(cfgRaw) : null;
    return ContentService.createTextOutput(JSON.stringify({ ok: true, config: config, submissions: submissions }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheets()[0];
    var payload = JSON.parse(e.postData.contents);
    var action = payload.action || 'submit';

    if (action === 'saveConfig' && payload.config) {
      PropertiesService.getScriptProperties().setProperty('AKHM_SITE_CONFIG', JSON.stringify(payload.config));
      return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
    }

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Timestamp', 'Reg ID', 'Student Name', 'Father Name', 'Mother Name',
        'Student Contact', 'Father Contact', 'Age', 'Gender', 'Address',
        'Course', 'Email', 'DOB', 'Category', '10th %', '12th %',
        'Aadhaar No', 'Jan Aadhaar No', 'Payment Status', 'UTR', 'Amount',
        'Uploaded Docs Count', 'Extra JSON', 'Remark', 'Username', 'PDF/Doc Text Notes', 'Doc Details'
      ]);
    }

    if (action === 'updatePayment' || action === 'delete') {
      var dataRows = sheet.getDataRange().getValues();
      for (var i = 1; i < dataRows.length; i++) {
        if (String(dataRows[i][1]) === String(payload.regId)) {
          if (action === 'delete') {
            sheet.deleteRow(i + 1);
          } else {
            sheet.getRange(i + 1, 19).setValue(payload.status || 'Unpaid');
            sheet.getRange(i + 1, 20).setValue(payload.utr || '');
            sheet.getRange(i + 1, 21).setValue(payload.amount || '');
            sheet.getRange(i + 1, 24).setValue(payload.remark || '');
          }
          break;
        }
      }
      return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
    }

    var data = payload.record || payload;
    var docCount = data.documents ? Object.keys(data.documents).length : 0;
    var rowValues = [
      data.createdAt || new Date().toISOString(),
      data.regId || '',
      data.studentName || '',
      data.fatherName || '',
      data.motherName || '',
      data.studentContact || '',
      data.fatherContact || '',
      data.age || '',
      data.gender || '',
      data.address || '',
      data.course || '',
      data.email || '',
      data.dob || '',
      data.category || '',
      data.tenthPercent || '',
      data.twelfthPercent || '',
      data.aadhaarNumber || '',
      data.janaadhaarNumber || '',
      (data.payment && data.payment.status) || 'Unpaid',
      (data.payment && data.payment.utr) || '',
      (data.payment && data.payment.amount) || '',
      docCount,
      JSON.stringify(data.customValues || {}),
      data.counselorRemark || '',
      data.username || '',
      data.documentTextNotes || '',
      JSON.stringify(data.documents || {}).slice(0, 40000)
    ];
    var existingRows = sheet.getDataRange().getValues();
    var updated = false;
    for (var rIdx = 1; rIdx < existingRows.length; rIdx++) {
      if (String(existingRows[rIdx][1]) === String(data.regId)) {
        sheet.getRange(rIdx + 1, 1, 1, rowValues.length).setValues([rowValues]);
        updated = true;
        break;
      }
    }
    if (!updated) sheet.appendRow(rowValues);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}`;

  // Runtime State
  let appConfig = loadConfig();
  let submissionsCache = [];
  let uploadedDocs = {}; // key -> [{ name, type, size, dataUrl }]
  let customFileValues = {}; // fieldId -> { name, type, size, dataUrl }
  let selfieDataUrl = '';
  let cameraStream = null;
  let signatureDataUrl = '';
  let hasDrawnSignature = false;
  let signaturePenColor = '#181838';
  let paymentState = {
    status: 'Unpaid', // 'Unpaid' | 'UTR Submitted' | 'Verified'
    utr: '',
    amount: 0,
    ref: '',
    paidAt: '',
    screenshot: null
  };
  let qrTimerHandle = null;
  let qrRemainingSeconds = 0;
  let adminUnlocked = false;
  let currentDossierId = null;

  // ---------- Helpers ----------
  function $(id) {
    return document.getElementById(id);
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(msg) {
    const container = $('toast-container');
    if (!container) return;
    const el = document.createElement('div');
    el.className = 'toast';
    el.textContent = msg;
    container.appendChild(el);
    setTimeout(() => el.remove(), 3600);
  }

  function cloneDeep(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function getPaymentBadgeInfo(payment) {
    const status = (payment && payment.status) || 'Unpaid';
    if (status === 'Unpaid') {
      return {
        isPaid: false,
        isPending: false,
        label: 'UNPAID',
        sublabel: 'Registered without fee payment',
        pillClass: 'pay-pill-unpaid',
        bannerClass: 'is-unpaid',
        adminBadgeClass: 'badge-unpaid'
      };
    }
    const utrNote = payment && payment.utr ? `UTR: ${payment.utr}` : 'Payment Recorded';
    if (status === 'Verified') {
      return {
        isPaid: true,
        isPending: false,
        label: 'PAID',
        sublabel: `${utrNote} • Verified`,
        pillClass: 'pay-pill-paid',
        bannerClass: 'is-paid',
        adminBadgeClass: 'badge-paid'
      };
    }
    return {
      isPaid: false,
      isPending: true,
      label: 'PENDING VERIFY',
      sublabel: `${utrNote} • Manual Check by ${appConfig.counselorName}`,
      pillClass: 'pay-pill-pending',
      bannerClass: 'is-pending',
      adminBadgeClass: 'badge-utr'
    };
  }

  function updateLivePaymentIndicators() {
    const info = getPaymentBadgeInfo(paymentState);
    const liveBadge = $('pay-live-badge');
    const submitPill = $('submit-payment-pill');
    const text = info.isPaid ? 'PAID' : info.isPending ? 'PENDING VERIFY' : 'UNPAID';
    if (liveBadge) {
      liveBadge.className = `pay-status-pill ${info.pillClass}`;
      liveBadge.textContent = `● ${text}`;
    }
    if (submitPill) {
      submitPill.className = `pay-status-pill ${info.pillClass}`;
      submitPill.textContent = `Fee: ${text}`;
    }
  }

  function loadConfig() {
    try {
      const raw = localStorage.getItem(CONFIG_STORAGE_KEY);
      if (!raw) return cloneDeep(DEFAULT_CONFIG);
      const parsed = JSON.parse(raw);
      const merged = Object.assign(cloneDeep(DEFAULT_CONFIG), parsed);
      merged.payment = Object.assign(cloneDeep(DEFAULT_CONFIG.payment), parsed.payment || {});
      if (!Array.isArray(merged.docDefs) || !merged.docDefs.length) {
        merged.docDefs = cloneDeep(DEFAULT_DOCS);
      }
      if (!Array.isArray(merged.customFields)) merged.customFields = [];
      if (!Array.isArray(merged.courses)) merged.courses = cloneDeep(DEFAULT_CONFIG.courses);
      if (!Array.isArray(merged.highlights)) merged.highlights = cloneDeep(DEFAULT_CONFIG.highlights);
      if (merged.adminPin === 'CHETNA2026') merged.adminPin = 'CHETANA2026';
      return merged;
    } catch {
      return cloneDeep(DEFAULT_CONFIG);
    }
  }

  function saveConfig(cfg, pushCloud = true) {
    appConfig = cfg;
    localStorage.setItem(CONFIG_STORAGE_KEY, JSON.stringify(cfg));
    if (pushCloud) {
      postToCloud({ action: 'saveConfig', config: cfg });
    }
  }

  async function postToCloud(payload) {
    const url = (appConfig.webhookUrl || '').trim();
    if (!url) return false;
    try {
      await fetch(url, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify(payload)
      });
      return true;
    } catch {
      return false;
    }
  }

  async function syncFromCloud() {
    const url = (appConfig.webhookUrl || '').trim();
    if (!url) return false;
    try {
      const resp = await fetch(url);
      if (!resp.ok) return false;
      const data = await resp.json();
      if (data && data.config) {
        const merged = Object.assign(cloneDeep(DEFAULT_CONFIG), data.config);
        merged.payment = Object.assign(cloneDeep(DEFAULT_CONFIG.payment), data.config.payment || {});
        merged.webhookUrl = url;
        saveConfig(merged, false);
        applySiteConfig();
        if (adminUnlocked) populateAdminEditorFields();
      }
      if (data && Array.isArray(data.submissions)) {
        const localSubs = await dbGetAllSubmissions();
        const localMap = new Map(localSubs.map((s) => [s.regId, s]));
        for (const remote of data.submissions) {
          if (!remote || !remote.regId) continue;
          const local = localMap.get(remote.regId) || {};
          const mergedRec = Object.assign({}, local, remote);
          if (local.documents && !remote.documents) mergedRec.documents = local.documents;
          if (local.selfie && !remote.selfie) mergedRec.selfie = local.selfie;
          if (local.signature && !remote.signature) mergedRec.signature = local.signature;
          await dbPutSubmission(mergedRec);
        }
        if (adminUnlocked) refreshAdminSubmissions();
      }
      return true;
    } catch {
      return false;
    }
  }

  // ---------- IndexedDB Submission Persistence ----------
  function openDB() {
    return new Promise((resolve, reject) => {
      if (typeof indexedDB === 'undefined') {
        reject(new Error('IndexedDB unavailable'));
        return;
      }
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = (ev) => {
        const db = ev.target.result;
        if (!db.objectStoreNames.contains(IDB_STORE)) {
          db.createObjectStore(IDB_STORE, { keyPath: 'regId' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function dbGetAllSubmissions() {
    try {
      const db = await openDB();
      return await new Promise((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readonly');
        const store = tx.objectStore(IDB_STORE);
        const req = store.getAll();
        req.onsuccess = () => {
          const list = req.result || [];
          list.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''));
          resolve(list);
        };
        req.onerror = () => reject(req.error);
      });
    } catch {
      try {
        const raw = localStorage.getItem(SUBS_FALLBACK_KEY);
        return raw ? JSON.parse(raw) : [];
      } catch {
        return [];
      }
    }
  }

  async function dbPutSubmission(record) {
    try {
      const db = await openDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).put(record);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
    } catch {
      try {
        const existing = await dbGetAllSubmissions();
        const idx = existing.findIndex((x) => x.regId === record.regId);
        if (idx >= 0) existing[idx] = record;
        else existing.unshift(record);
        localStorage.setItem(SUBS_FALLBACK_KEY, JSON.stringify(existing));
      } catch {
        // Fallback if localStorage quota is tight: save record without heavy base64 blobs
        try {
          const lite = cloneDeep(record);
          lite.documents = {};
          lite.selfie = '';
          lite.signature = '';
          const existing = (await dbGetAllSubmissions()).slice(0, 20);
          existing.unshift(lite);
          localStorage.setItem(SUBS_FALLBACK_KEY, JSON.stringify(existing));
        } catch {
          // Ignore storage quota failure so pass display & cloud sync still succeed
        }
      }
    }
  }

  async function dbDeleteSubmission(regId) {
    try {
      const db = await openDB();
      await new Promise((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).delete(regId);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
    } catch {
      const existing = (await dbGetAllSubmissions()).filter((x) => x.regId !== regId);
      localStorage.setItem(SUBS_FALLBACK_KEY, JSON.stringify(existing));
    }
  }

  // ---------- File Compression / Reading ----------
  function readFileAsDataURL(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result));
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(file);
    });
  }

  async function extractFileTextPreview(file) {
    try {
      const name = (file.name || '').toLowerCase();
      const type = (file.type || '').toLowerCase();
      if (type.startsWith('text/') || /\.(txt|csv|md|json)$/i.test(name)) {
        const txt = await file.text();
        return txt.slice(0, 4000).trim();
      }
      if (type === 'application/pdf' || name.endsWith('.pdf')) {
        const buf = await file.slice(0, 350000).arrayBuffer();
        const raw = new TextDecoder('latin1').decode(buf);
        const matches = [];
        const re = /\(([^()\\]{2,120})\)/g;
        let m;
        while ((m = re.exec(raw)) !== null && matches.length < 150) {
          const cleaned = m[1].replace(/[^\x20-\x7E]/g, ' ').trim();
          if (cleaned.length >= 2) matches.push(cleaned);
        }
        return matches.join(' ').replace(/\s+/g, ' ').slice(0, 3000).trim();
      }
    } catch {
      return '';
    }
    return '';
  }

  async function processUploadedFile(file) {
    const isImage = file.type && file.type.startsWith('image/');
    const uploadedAt = new Date().toISOString();
    if (!isImage) {
      if (file.size > 4 * 1024 * 1024) {
        throw new Error(`${file.name} exceeds 4 MB limit for PDF/non-image files.`);
      }
      const [dataUrl, textContent] = await Promise.all([
        readFileAsDataURL(file),
        extractFileTextPreview(file)
      ]);
      return { name: file.name, type: file.type || 'application/octet-stream', size: file.size, uploadedAt, textContent, dataUrl };
    }

    const rawUrl = await readFileAsDataURL(file);
    return await new Promise((resolve) => {
      const img = new Image();
      img.onload = () => {
        const maxSide = 1100;
        let w = img.width;
        let h = img.height;
        if (w > maxSide || h > maxSide) {
          if (w >= h) {
            h = Math.round((h * maxSide) / w);
            w = maxSide;
          } else {
            w = Math.round((w * maxSide) / h);
            h = maxSide;
          }
        }
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.drawImage(img, 0, 0, w, h);
        const compressed = canvas.toDataURL('image/jpeg', 0.78);
        resolve({ name: file.name, type: 'image/jpeg', size: compressed.length, uploadedAt, textContent: '', dataUrl: compressed });
      };
      img.onerror = () => resolve({ name: file.name, type: file.type, size: file.size, uploadedAt, textContent: '', dataUrl: rawUrl });
      img.src = rawUrl;
    });
  }

  // ---------- Render Site Content from Config ----------
  function applySiteConfig() {
    document.body.setAttribute('data-theme', appConfig.theme || 'coral-pop');
    document.title = `${appConfig.collegeName} — Student Registration`;

    $('display-college-name').textContent = appConfig.collegeName;
    $('display-admission-badge').textContent = appConfig.admissionBadge;
    $('display-banner-text').textContent = appConfig.bannerText;
    $('display-tagline').textContent = appConfig.tagline;
    $('display-counselor-name').textContent = appConfig.counselorName;
    $('display-counselor-note').textContent = appConfig.counselorNote;

    const cleanDigits = (appConfig.counselorPhone || '+919460825584').replace(/[^0-9]/g, '');
    $('link-counselor-call').href = `tel:${appConfig.counselorPhone}`;
    $('link-counselor-call').textContent = `📞 Call ${appConfig.counselorPhone}`;
    $('link-counselor-wa').href = `https://wa.me/${cleanDigits}`;

    $('footer-college-name').textContent = appConfig.collegeName;
    $('footer-counselor').textContent = appConfig.counselorName;

    // Highlights
    const hlWrap = $('display-highlights');
    hlWrap.innerHTML = '';
    (appConfig.highlights || []).forEach((txt) => {
      const span = document.createElement('span');
      span.className = 'chip';
      span.textContent = txt;
      hlWrap.appendChild(span);
    });

    // Courses Select
    const courseSel = $('course');
    const prevCourse = courseSel.value;
    courseSel.innerHTML = `<option value="">Decide later with ${escapeHtml(appConfig.counselorName)}</option>`;
    (appConfig.courses || []).forEach((c) => {
      const opt = document.createElement('option');
      opt.value = c;
      opt.textContent = c;
      courseSel.appendChild(opt);
    });
    if (prevCourse) courseSel.value = prevCourse;

    // Payment display
    const paySection = $('section-payment');
    if (appConfig.payment.showPayment) {
      paySection.classList.remove('hidden');
    } else {
      paySection.classList.add('hidden');
    }
    $('pay-display-payee').textContent = appConfig.payment.payeeName;
    $('pay-display-mobile').textContent = appConfig.payment.mobile;
    $('pay-display-mins').textContent = String(appConfig.payment.qrMinutes || 10);
    $('pay-idle-mobile').textContent = appConfig.payment.mobile;
    $('pay-idle-upi').textContent = appConfig.payment.upiId;
    $('pay-idle-amount').textContent = `₹${appConfig.payment.feeAmount}`;
    $('qr-amount-label').textContent = `₹${appConfig.payment.feeAmount}`;
    $('confirm-target-mobile').textContent = appConfig.payment.mobile;

    if (appConfig.payment.bankVerifyApi) {
      $('bank-api-status-note').textContent = `🔗 Live Gateway API connected (${appConfig.payment.bankVerifyApi}). Confirmation will query your configured endpoint.`;
    } else {
      $('bank-api-status-note').textContent = `ℹ️ Static GitHub Pages mode: Records your UTR & notifies Counselor ${appConfig.counselorName} for bank SMS/passbook confirmation (or connects automatically if a Payment Gateway API URL is set in Admin).`;
    }

    renderDocumentCards();
    renderCustomFields();
    updateRequiredProgress();
  }

  function renderDocumentCards() {
    const grid = $('docs-grid');
    grid.innerHTML = '';
    (appConfig.docDefs || []).forEach((doc) => {
      if (doc.enabled === false) return;
      const files = uploadedDocs[doc.key] || [];
      const card = document.createElement('div');
      card.className = `doc-card${files.length ? ' has-file' : ''}`;
      card.dataset.docKey = doc.key;

      const head = document.createElement('div');
      head.className = 'doc-card-head';
      head.innerHTML = `<div class="doc-title"><span>${escapeHtml(doc.icon)}</span><span>${escapeHtml(doc.label)}</span></div>
        <span class="opt">${files.length ? `${files.length} attached` : 'Optional'}</span>`;

      const hint = document.createElement('p');
      hint.className = 'doc-subtitle';
      hint.textContent = doc.hint;

      const previews = document.createElement('div');
      previews.className = 'doc-preview-list';
      files.forEach((f) => {
        const item = document.createElement('div');
        item.className = 'doc-thumb-item';
        if (f.type && f.type.startsWith('image/')) {
          const img = document.createElement('img');
          img.src = f.dataUrl;
          img.alt = f.name;
          item.appendChild(img);
        } else {
          item.textContent = `📄 ${f.name.slice(0, 14)}`;
        }
        previews.appendChild(item);
      });

      const actions = document.createElement('div');
      actions.className = 'doc-actions';

      const labelBtn = document.createElement('label');
      labelBtn.className = 'btn btn-outline btn-sm file-btn';
      labelBtn.textContent = files.length ? (doc.multiple ? '➕ Add / Replace' : '🔄 Replace') : '📤 Upload';
      const input = document.createElement('input');
      input.type = 'file';
      input.accept = 'image/*,application/pdf';
      input.hidden = true;
      if (doc.multiple) input.multiple = true;

      input.addEventListener('change', async (e) => {
        const chosen = Array.from(e.target.files || []);
        if (!chosen.length) return;
        const limit = doc.maxFiles || 1;
        const slice = chosen.slice(0, limit);
        try {
          const processed = [];
          for (const f of slice) {
            processed.push(await processUploadedFile(f));
          }
          if (doc.multiple && uploadedDocs[doc.key]) {
            const combined = uploadedDocs[doc.key].concat(processed).slice(0, limit);
            uploadedDocs[doc.key] = combined;
          } else {
            uploadedDocs[doc.key] = processed;
          }
          renderDocumentCards();
          showToast(`${doc.label} attached!`);
        } catch (err) {
          showToast(err.message || 'Could not process file.');
        }
      });

      labelBtn.appendChild(input);
      actions.appendChild(labelBtn);

      if (files.length) {
        const clearBtn = document.createElement('button');
        clearBtn.type = 'button';
        clearBtn.className = 'btn btn-ghost btn-sm';
        clearBtn.textContent = 'Clear';
        clearBtn.addEventListener('click', () => {
          delete uploadedDocs[doc.key];
          renderDocumentCards();
        });
        actions.appendChild(clearBtn);
      }

      card.appendChild(head);
      card.appendChild(hint);
      if (files.length) card.appendChild(previews);
      card.appendChild(actions);
      grid.appendChild(card);
    });
  }

  function renderCustomFields() {
    const wrap = $('custom-fields-container');
    wrap.innerHTML = '';
    (appConfig.customFields || []).forEach((cf) => {
      const div = document.createElement('div');
      div.className = 'field-group';
      const reqMark = cf.required ? '<span class="req">*</span>' : '<span class="opt">(Optional)</span>';
      const label = document.createElement('label');
      label.setAttribute('for', `cf_${cf.id}`);
      label.innerHTML = `${escapeHtml(cf.label)} ${reqMark}`;
      div.appendChild(label);

      let control;
      if (cf.type === 'textarea') {
        control = document.createElement('textarea');
        control.rows = 2;
      } else if (cf.type === 'select') {
        control = document.createElement('select');
        const emptyOpt = document.createElement('option');
        emptyOpt.value = '';
        emptyOpt.textContent = 'Select...';
        control.appendChild(emptyOpt);
        (cf.options || []).forEach((optTxt) => {
          const o = document.createElement('option');
          o.value = optTxt;
          o.textContent = optTxt;
          control.appendChild(o);
        });
      } else if (cf.type === 'file') {
        control = document.createElement('input');
        control.type = 'file';
        control.accept = 'image/*,application/pdf';
        control.addEventListener('change', async (e) => {
          const f = e.target.files && e.target.files[0];
          if (!f) {
            delete customFileValues[cf.id];
            return;
          }
          try {
            customFileValues[cf.id] = await processUploadedFile(f);
            showToast(`${cf.label} uploaded!`);
          } catch (err) {
            showToast(err.message);
          }
        });
      } else {
        control = document.createElement('input');
        control.type = cf.type || 'text';
      }

      control.id = `cf_${cf.id}`;
      control.dataset.customFieldId = cf.id;
      if (cf.required) control.required = true;
      div.appendChild(control);
      wrap.appendChild(div);
    });
  }

  // ---------- Required Fields Progress ----------
  const CORE_REQUIRED_IDS = [
    'studentName',
    'fatherName',
    'motherName',
    'studentContact',
    'fatherContact',
    'age',
    'gender',
    'address'
  ];

  function updateRequiredProgress() {
    let filled = 0;
    CORE_REQUIRED_IDS.forEach((id) => {
      const el = $(id);
      if (el && String(el.value || '').trim().length > 0) filled++;
    });
    const total = CORE_REQUIRED_IDS.length;
    const pct = Math.round((filled / total) * 100);
    $('req-progress-text').textContent = `${filled}/${total}`;
    $('req-progress-bar').style.width = `${pct}%`;

    $('submit-readiness-msg').style.color = '';
    if (filled === total) {
      $('submit-readiness-msg').textContent = 'All 8 required fields complete! You can submit anytime — everything else is optional.';
    } else {
      $('submit-readiness-msg').textContent = `${total - filled} required field(s) remaining in Step 1.`;
    }
  }

  // ---------- Live Selfie Studio ----------
  function stopCamera() {
    if (cameraStream) {
      cameraStream.getTracks().forEach((t) => t.stop());
      cameraStream = null;
    }
    $('selfie-video').srcObject = null;
    $('selfie-video').classList.add('hidden');
  }

  function updateSelfieUI() {
    if (selfieDataUrl) {
      $('selfie-placeholder').classList.add('hidden');
      $('selfie-video').classList.add('hidden');
      $('selfie-preview').src = selfieDataUrl;
      $('selfie-preview').classList.remove('hidden');
      $('btn-snap-selfie').classList.add('hidden');
      $('btn-start-camera').classList.add('hidden');
      $('btn-retake-selfie').classList.remove('hidden');
      $('btn-clear-selfie').classList.remove('hidden');
      $('selfie-status').textContent = 'Captured ✓';
      $('selfie-status').classList.add('ready');
    } else {
      $('selfie-preview').classList.add('hidden');
      $('selfie-placeholder').classList.remove('hidden');
      $('btn-start-camera').classList.remove('hidden');
      $('btn-snap-selfie').classList.add('hidden');
      $('btn-retake-selfie').classList.add('hidden');
      $('btn-clear-selfie').classList.add('hidden');
      $('selfie-status').textContent = 'Not Captured';
      $('selfie-status').classList.remove('ready');
    }
  }

  async function startCamera() {
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      showToast('Camera API not supported in this browser. Use Upload Photo instead!');
      return;
    }
    try {
      stopCamera();
      cameraStream = await navigator.mediaDevices.getUserMedia({
        video: { facingMode: 'user', width: { ideal: 720 }, height: { ideal: 540 } },
        audio: false
      });
      const video = $('selfie-video');
      video.srcObject = cameraStream;
      video.classList.remove('hidden');
      $('selfie-placeholder').classList.add('hidden');
      $('selfie-preview').classList.add('hidden');
      $('btn-start-camera').classList.add('hidden');
      $('btn-retake-selfie').classList.add('hidden');
      $('btn-snap-selfie').classList.remove('hidden');
      $('btn-clear-selfie').classList.remove('hidden');
    } catch {
      showToast('Camera permission blocked or unavailable — use "Upload Photo" button!');
    }
  }

  function captureSelfieSnap() {
    const video = $('selfie-video');
    if (!video || !video.videoWidth) return;
    const canvas = $('selfie-canvas');
    const w = 640;
    const h = Math.round((video.videoHeight / video.videoWidth) * w) || 480;
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');
    ctx.translate(w, 0);
    ctx.scale(-1, 1);
    ctx.drawImage(video, 0, 0, w, h);
    selfieDataUrl = canvas.toDataURL('image/jpeg', 0.84);
    stopCamera();
    updateSelfieUI();
    showToast('Live selfie captured!');
  }

  // ---------- Digital Signature Pad ----------
  function initSignaturePad() {
    const canvas = $('signature-pad');
    const ctx = canvas.getContext('2d');
    let drawing = false;

    function getPos(ev) {
      const rect = canvas.getBoundingClientRect();
      const scaleX = canvas.width / rect.width;
      const scaleY = canvas.height / rect.height;
      return {
        x: (ev.clientX - rect.left) * scaleX,
        y: (ev.clientY - rect.top) * scaleY
      };
    }

    canvas.addEventListener('pointerdown', (e) => {
      drawing = true;
      canvas.setPointerCapture(e.pointerId);
      const p = getPos(e);
      ctx.beginPath();
      ctx.moveTo(p.x, p.y);
      ctx.lineWidth = 3;
      ctx.lineCap = 'round';
      ctx.lineJoin = 'round';
      ctx.strokeStyle = signaturePenColor;
    });

    canvas.addEventListener('pointermove', (e) => {
      if (!drawing) return;
      const p = getPos(e);
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
      hasDrawnSignature = true;
      $('sign-hint').classList.add('hidden');
      $('sign-status').textContent = 'Signed ✓';
      $('sign-status').classList.add('ready');
      signatureDataUrl = canvas.toDataURL('image/png');
    });

    const stopDraw = () => { drawing = false; };
    canvas.addEventListener('pointerup', stopDraw);
    canvas.addEventListener('pointercancel', stopDraw);

    document.querySelectorAll('.color-dot').forEach((dot) => {
      dot.addEventListener('click', () => {
        document.querySelectorAll('.color-dot').forEach((d) => d.classList.remove('active'));
        dot.classList.add('active');
        signaturePenColor = dot.dataset.color || '#181838';
      });
    });

    $('btn-clear-sign').addEventListener('click', clearSignaturePad);

    $('sign-file-input').addEventListener('change', async (e) => {
      const file = e.target.files && e.target.files[0];
      if (!file) return;
      try {
        const processed = await processUploadedFile(file);
        const img = new Image();
        img.onload = () => {
          ctx.clearRect(0, 0, canvas.width, canvas.height);
          const scale = Math.min(canvas.width / img.width, canvas.height / img.height);
          const dw = img.width * scale;
          const dh = img.height * scale;
          ctx.drawImage(img, (canvas.width - dw) / 2, (canvas.height - dh) / 2, dw, dh);
          hasDrawnSignature = true;
          signatureDataUrl = canvas.toDataURL('image/png');
          $('sign-hint').classList.add('hidden');
          $('sign-status').textContent = 'Uploaded ✓';
          $('sign-status').classList.add('ready');
          showToast('Signature image loaded!');
        };
        img.src = processed.dataUrl;
      } catch (err) {
        showToast(err.message);
      }
    });
  }

  function clearSignaturePad() {
    const canvas = $('signature-pad');
    const ctx = canvas.getContext('2d');
    ctx.clearRect(0, 0, canvas.width, canvas.height);
    hasDrawnSignature = false;
    signatureDataUrl = '';
    $('sign-hint').classList.remove('hidden');
    $('sign-status').textContent = 'Not Signed';
    $('sign-status').classList.remove('ready');
  }

  // ---------- 10-Min UPI QR Payment Flow ----------
  function stopQrTimer() {
    if (qrTimerHandle) {
      clearInterval(qrTimerHandle);
      qrTimerHandle = null;
    }
  }

  function formatMMSS(sec) {
    const m = Math.floor(sec / 60);
    const s = sec % 60;
    return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
  }

  function showPaymentPane(mode) {
    ['pay-state-idle', 'pay-state-active', 'pay-state-done', 'pay-state-expired'].forEach((id) => {
      $(id).classList.toggle('hidden', id !== mode);
    });
  }

  function vanishQrAndReset() {
    stopQrTimer();
    $('qr-svg-wrap').innerHTML = '';
    $('upi-deep-link').href = '#';
  }

  function generatePaymentQR() {
    const cfg = appConfig.payment;
    const ref = `AKHM${Date.now().toString().slice(-6)}`;
    const studentName = ($('studentName').value || 'Student').trim().slice(0, 20);
    const amount = Number(cfg.feeAmount || 2500);
    const pn = (cfg.payeeName || 'AK International College').slice(0, 32);
    const tn = `${ref} ${studentName}`.trim().slice(0, 35);

    const upiUri = `upi://pay?pa=${encodeURIComponent(cfg.upiId)}&pn=${encodeURIComponent(pn)}&am=${encodeURIComponent(String(amount))}&cu=INR&tn=${encodeURIComponent(tn)}`;

    try {
      const svg = window.SimpleQR.toSVG(upiUri, { size: 220, margin: 4 });
      $('qr-svg-wrap').innerHTML = svg;
    } catch {
      $('qr-svg-wrap').innerHTML = '<p>Could not render QR</p>';
    }

    $('upi-deep-link').href = upiUri;
    paymentState.ref = ref;
    paymentState.amount = amount;

    const mins = Math.max(1, Number(cfg.qrMinutes || 10));
    qrRemainingSeconds = mins * 60;
    $('qr-countdown').textContent = formatMMSS(qrRemainingSeconds);

    showPaymentPane('pay-state-active');
    stopQrTimer();
    qrTimerHandle = setInterval(() => {
      qrRemainingSeconds--;
      $('qr-countdown').textContent = formatMMSS(Math.max(0, qrRemainingSeconds));
      if (qrRemainingSeconds <= 0) {
        vanishQrAndReset();
        showPaymentPane('pay-state-expired');
        showToast('10-minute QR code expired and vanished.');
      }
    }, 1000);
  }

  async function confirmPaymentWithBank() {
    const utr = ($('utrInput').value || '').trim();
    const shotInput = $('payScreenshotInput');
    const hasShot = shotInput.files && shotInput.files[0];

    if (!utr && !hasShot) {
      showToast('Please enter your 12-digit UTR / Reference ID or attach payment screenshot.');
      $('utrInput').focus();
      return;
    }

    let screenshotObj = null;
    if (hasShot) {
      try {
        screenshotObj = await processUploadedFile(shotInput.files[0]);
      } catch (err) {
        showToast(err.message);
        return;
      }
    }

    let finalStatus = 'UTR Submitted';
    let detailMessage = `UTR: ${utr || 'Screenshot attached'} • Amount: ₹${paymentState.amount || appConfig.payment.feeAmount} to ${appConfig.payment.mobile}. Counselor ${appConfig.counselorName} will confirm against bank SMS/passbook.`;

    const verifyApi = (appConfig.payment.bankVerifyApi || '').trim();
    if (verifyApi) {
      try {
        $('btn-confirm-payment').disabled = true;
        $('btn-confirm-payment').textContent = '⏳ Checking Bank / Gateway...';
        const resp = await fetch(verifyApi, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            ref: paymentState.ref,
            utr,
            amount: paymentState.amount || appConfig.payment.feeAmount,
            mobile: appConfig.payment.mobile
          })
        });
        const json = await resp.json();
        if (json && json.verified) {
          finalStatus = 'Verified';
          detailMessage = `Bank / Gateway Confirmed! UTR: ${utr} • ₹${paymentState.amount}`;
        } else {
          detailMessage = (json && json.message) || detailMessage;
        }
      } catch {
        showToast('Gateway API unreachable; recorded UTR for manual bank confirmation.');
      } finally {
        $('btn-confirm-payment').disabled = false;
        $('btn-confirm-payment').textContent = '✅ Verify & Complete Payment';
      }
    }

    paymentState = {
      status: finalStatus,
      utr,
      amount: paymentState.amount || appConfig.payment.feeAmount,
      ref: paymentState.ref,
      paidAt: new Date().toISOString(),
      screenshot: screenshotObj
    };

    // Vanish QR immediately after completion
    vanishQrAndReset();
    updateLivePaymentIndicators();
    $('pay-done-title').textContent = finalStatus === 'Verified'
      ? 'PAID — Auto-Verified & QR Vanished!'
      : 'Submitted for Manual Check — QR Vanished!';
    $('pay-done-details').textContent = detailMessage;
    showPaymentPane('pay-state-done');
    showToast(finalStatus === 'Verified' ? 'Payment verified PAID and QR cleared!' : 'UTR saved for manual check and QR cleared!');
  }

  // ---------- Confetti Celebration ----------
  function launchConfetti() {
    const canvas = $('confetti-canvas');
    const ctx = canvas.getContext('2d');
    canvas.width = window.innerWidth;
    canvas.height = window.innerHeight;
    const colors = ['#ff5a36', '#ffb800', '#10b981', '#6366f1', '#ec4899'];
    const pieces = Array.from({ length: 110 }, () => ({
      x: Math.random() * canvas.width,
      y: -20 - Math.random() * 200,
      w: 7 + Math.random() * 6,
      h: 5 + Math.random() * 6,
      vx: (Math.random() - 0.5) * 4,
      vy: 3 + Math.random() * 4.5,
      rot: Math.random() * 360,
      vr: (Math.random() - 0.5) * 10,
      color: colors[Math.floor(Math.random() * colors.length)]
    }));

    let frame = 0;
    function tick() {
      frame++;
      ctx.clearRect(0, 0, canvas.width, canvas.height);
      pieces.forEach((p) => {
        p.x += p.vx;
        p.y += p.vy;
        p.rot += p.vr;
        ctx.save();
        ctx.translate(p.x, p.y);
        ctx.rotate((p.rot * Math.PI) / 180);
        ctx.fillStyle = p.color;
        ctx.fillRect(-p.w / 2, -p.h / 2, p.w, p.h);
        ctx.restore();
      });
      if (frame < 130) requestAnimationFrame(tick);
      else ctx.clearRect(0, 0, canvas.width, canvas.height);
    }
    requestAnimationFrame(tick);
  }

  // ---------- Form Submission ----------
  const CORE_FIELD_LABELS = {
    studentName: 'Student Full Name',
    fatherName: "Father's Name",
    motherName: "Mother's Name",
    studentContact: 'Student Contact',
    fatherContact: "Father's Contact",
    age: 'Age',
    gender: 'Gender',
    address: 'Address'
  };

  function validateRequiredFields() {
    let firstInvalid = null;
    const missingNames = [];
    document.querySelectorAll('.field-invalid').forEach((el) => el.classList.remove('field-invalid'));

    CORE_REQUIRED_IDS.forEach((id) => {
      const el = $(id);
      if (!el || !String(el.value || '').trim()) {
        missingNames.push(CORE_FIELD_LABELS[id] || id);
        if (el) {
          el.classList.add('field-invalid');
          if (!firstInvalid) firstInvalid = el;
        }
      }
    });

    (appConfig.customFields || []).forEach((cf) => {
      if (!cf.required) return;
      const el = $(`cf_${cf.id}`);
      const hasVal = cf.type === 'file' ? Boolean(customFileValues[cf.id]) : Boolean(el && String(el.value || '').trim());
      if (!hasVal && el) {
        missingNames.push(cf.label);
        el.classList.add('field-invalid');
        if (!firstInvalid) firstInvalid = el;
      }
    });

    if (firstInvalid) {
      $('submit-readiness-msg').textContent = `Please fill required field(s): ${missingNames.join(', ')}`;
      $('submit-readiness-msg').style.color = '#fca5a5';
      firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'center' });
      firstInvalid.focus();
      showToast(`Missing: ${missingNames[0]}`);
      return false;
    }
    $('submit-readiness-msg').style.color = '';
    return true;
  }

  async function syncToCloudWebhook(record) {
    const url = (appConfig.webhookUrl || '').trim();
    if (!url) return false;
    const litePayload = cloneDeep(record);
    if (litePayload.documents) {
      Object.keys(litePayload.documents).forEach((k) => {
        litePayload.documents[k] = litePayload.documents[k].map((f) => ({
          name: f.name,
          type: f.type,
          size: f.size,
          uploadedAt: f.uploadedAt || '',
          textContent: (f.textContent || '').slice(0, 1500)
        }));
      });
    }
    delete litePayload.selfie;
    delete litePayload.signature;
    delete litePayload.studentPasscode;
    if (litePayload.payment) delete litePayload.payment.screenshot;
    return postToCloud({ action: 'submit', record: litePayload });
  }

  function normalizeUsername(u) {
    return String(u || '').trim().toLowerCase().replace(/[^a-z0-9._-]/g, '');
  }

  function buildPassHTML(rec) {
    const docNames = Object.keys(rec.documents || {}).map((k) => {
      const def = (appConfig.docDefs || []).find((d) => d.key === k);
      return def ? def.label : k;
    });
    const payInfo = getPaymentBadgeInfo(rec.payment);
    return `
      <div class="pass-pay-banner ${payInfo.bannerClass}">
        <span>Registration Fee Status:</span>
        <span class="pay-status-pill ${payInfo.pillClass}">${payInfo.isPaid ? '✓ PAID' : payInfo.isPending ? '⏳ PENDING VERIFY' : '✕ UNPAID'}</span>
        <span>${escapeHtml(payInfo.sublabel)}</span>
      </div>
      <div class="pass-grid">
        <div class="pass-kv">
          <div><strong>Username:</strong> <code>${escapeHtml(rec.username || '-')}</code></div>
          <div><strong>Student Name:</strong> ${escapeHtml(rec.studentName)}</div>
          <div><strong>Father's Name:</strong> ${escapeHtml(rec.fatherName)}</div>
          <div><strong>Mother's Name:</strong> ${escapeHtml(rec.motherName)}</div>
          <div><strong>Student Contact:</strong> ${escapeHtml(rec.studentContact)}</div>
          <div><strong>Father's Contact:</strong> ${escapeHtml(rec.fatherContact)}</div>
          <div><strong>Age / Gender:</strong> ${escapeHtml(rec.age)} yrs / ${escapeHtml(rec.gender)}</div>
          <div><strong>Course:</strong> ${escapeHtml(rec.course || 'To be decided with counselor')}</div>
          <div><strong>Payment:</strong> <span class="pay-status-pill ${payInfo.pillClass}">${payInfo.label}</span></div>
          <div style="grid-column:1/-1"><strong>Address:</strong> ${escapeHtml(rec.address)}</div>
          <div style="grid-column:1/-1"><strong>Uploaded Documents (${docNames.length}):</strong> ${docNames.length ? escapeHtml(docNames.join(', ')) : 'None attached yet (Optional)'}</div>
          ${rec.documentTextNotes ? `<div style="grid-column:1/-1"><strong>Document / PDF Text Notes:</strong> ${escapeHtml(rec.documentTextNotes)}</div>` : ''}
        </div>
        <div class="pass-photo-col">
          ${rec.selfie ? `<img src="${rec.selfie}" alt="Student Selfie" />` : '<div style="width:140px;height:140px;border-radius:14px;background:#f3f4f6;display:grid;place-items:center;font-size:0.8rem;color:#6b7280">No Selfie</div>'}
          ${rec.signature ? `<img class="pass-sign-img" src="${rec.signature}" alt="Student Signature" />` : ''}
        </div>
      </div>
    `;
  }

  async function handleFormSubmit(e) {
    if (e && e.preventDefault) e.preventDefault();
    if (!validateRequiredFields()) return;

    const submitBtn = $('btn-submit-form');
    const origBtnText = submitBtn ? submitBtn.textContent : '';
    if (submitBtn) {
      submitBtn.disabled = true;
      submitBtn.textContent = '⏳ Submitting...';
    }

    try {
      const regId = `AKHM-${new Date().getFullYear()}-${String(Math.floor(1000 + Math.random() * 9000))}`;
      const rawUsername = normalizeUsername($('studentUsername').value);
      const studentNameTrim = $('studentName').value.trim();
      const autoBase = normalizeUsername(studentNameTrim.split(/\s+/)[0] || 'student') || 'student';
      const chosenUsername = rawUsername || `${autoBase}${regId.slice(-4)}`;
      const existingAll = await dbGetAllSubmissions();
      if (rawUsername && existingAll.some((x) => normalizeUsername(x.username) === chosenUsername)) {
        showToast(`Username "${chosenUsername}" is already taken! Choose another or use My Form / Pay Later.`);
        $('studentUsername').classList.add('field-invalid');
        $('studentUsername').focus();
        return;
      }

      const customValues = {};
      (appConfig.customFields || []).forEach((cf) => {
        if (cf.type === 'file') {
          if (customFileValues[cf.id]) customValues[cf.label] = customFileValues[cf.id];
        } else {
          const el = $(`cf_${cf.id}`);
          if (el && el.value) customValues[cf.label] = el.value;
        }
      });

      const record = {
        regId,
        username: chosenUsername,
        studentPasscode: $('studentPasscode').value.trim(),
        createdAt: new Date().toISOString(),
        studentName: studentNameTrim,
        fatherName: $('fatherName').value.trim(),
        motherName: $('motherName').value.trim(),
        studentContact: $('studentContact').value.trim(),
        fatherContact: $('fatherContact').value.trim(),
        age: $('age').value.trim(),
        gender: $('gender').value,
        address: $('address').value.trim(),
        course: $('course').value,
        email: $('email').value.trim(),
        dob: $('dob').value,
        category: $('category').value,
        tenthPercent: $('tenthPercent').value.trim(),
        twelfthPercent: $('twelfthPercent').value.trim(),
        aadhaarNumber: $('aadhaarNumber').value.trim(),
        janaadhaarNumber: $('janaadhaarNumber').value.trim(),
        bankAccountNote: $('bankAccountNote').value.trim(),
        documentTextNotes: $('documentTextNotes').value.trim(),
        customValues,
        documents: cloneDeep(uploadedDocs),
        selfie: selfieDataUrl,
        signature: hasDrawnSignature ? signatureDataUrl : '',
        payment: cloneDeep(paymentState),
        counselorRemark: ''
      };

      await dbPutSubmission(record);
      syncToCloudWebhook(record);

      // Show celebratory pass
      $('pass-college-title').textContent = appConfig.collegeName;
      $('pass-counselor').textContent = appConfig.counselorName;
      $('pass-phone').textContent = appConfig.counselorPhone;
      $('pass-reg-id').textContent = regId;
      $('pass-body-content').innerHTML = buildPassHTML(record);

      const waDigits = (appConfig.counselorPhone || '+919460825584').replace(/[^0-9]/g, '');
      const waText = [
        `Hello ${appConfig.counselorName}! New Registration at ${appConfig.collegeName}:`,
        `Reg ID: ${regId} | Username: ${chosenUsername}`,
        `Student: ${record.studentName} (${record.age} yrs, ${record.gender})`,
        `Father: ${record.fatherName} | Mother: ${record.motherName}`,
        `Student Ph: ${record.studentContact} | Father Ph: ${record.fatherContact}`,
        `Course: ${record.course || 'Undecided'}`,
        `Payment: ${record.payment.status}${record.payment.utr ? ' | UTR: ' + record.payment.utr : ''}`
      ].join('\n');
      $('btn-wa-share-pass').href = `https://wa.me/${waDigits}?text=${encodeURIComponent(waText)}`;

      $('registration-form').classList.add('hidden');
      $('registration-success-card').classList.remove('hidden');
      $('registration-success-card').scrollIntoView({ behavior: 'smooth', block: 'start' });

      launchConfetti();
      showToast(`Registered! Username: ${chosenUsername}`);
      if (adminUnlocked) refreshAdminSubmissions();
    } catch (err) {
      showToast(`Submission error: ${err && err.message ? err.message : 'Please try again'}`);
    } finally {
      if (submitBtn) {
        submitBtn.disabled = false;
        submitBtn.textContent = origBtnText || '🎉 Submit Registration';
      }
    }
  }

  function resetWholeForm() {
    $('registration-form').reset();
    uploadedDocs = {};
    customFileValues = {};
    selfieDataUrl = '';
    stopCamera();
    updateSelfieUI();
    clearSignaturePad();
    vanishQrAndReset();
    paymentState = { status: 'Unpaid', utr: '', amount: 0, ref: '', paidAt: '', screenshot: null };
    updateLivePaymentIndicators();
    showPaymentPane('pay-state-idle');
    renderDocumentCards();
    updateRequiredProgress();
  }

  // ---------- Admin Panel Logic ----------
  function populateAdminEditorFields() {
    $('cfg-collegeName').value = appConfig.collegeName;
    $('cfg-admissionBadge').value = appConfig.admissionBadge;
    $('cfg-bannerText').value = appConfig.bannerText;
    $('cfg-tagline').value = appConfig.tagline;
    $('cfg-counselorName').value = appConfig.counselorName;
    $('cfg-counselorPhone').value = appConfig.counselorPhone;
    $('cfg-counselorNote').value = appConfig.counselorNote;
    $('cfg-theme').value = appConfig.theme || 'coral-pop';
    $('cfg-courses').value = (appConfig.courses || []).join('\n');
    $('cfg-highlights').value = (appConfig.highlights || []).join(', ');

    const togglesWrap = $('cfg-doc-toggles');
    togglesWrap.innerHTML = '';
    (appConfig.docDefs || []).forEach((doc, idx) => {
      const row = document.createElement('div');
      row.className = 'doc-toggle-item';
      row.innerHTML = `
        <span>${escapeHtml(doc.icon)} ${escapeHtml(doc.label)}</span>
        <label class="checkbox-row">
          <input type="checkbox" data-doc-idx="${idx}" ${doc.enabled !== false ? 'checked' : ''} />
          <span>Show</span>
        </label>
      `;
      togglesWrap.appendChild(row);
    });

    // Payment config
    $('cfg-upiId').value = appConfig.payment.upiId || '';
    $('cfg-payeeName').value = appConfig.payment.payeeName || '';
    $('cfg-payMobile').value = appConfig.payment.mobile || '';
    $('cfg-feeAmount').value = appConfig.payment.feeAmount || 2500;
    $('cfg-qrMinutes').value = appConfig.payment.qrMinutes || 10;
    $('cfg-bankVerifyApi').value = appConfig.payment.bankVerifyApi || '';
    $('cfg-showPayment').checked = appConfig.payment.showPayment !== false;

    // Cloud sync
    $('cfg-webhookUrl').value = appConfig.webhookUrl || '';
    $('apps-script-template').value = APPS_SCRIPT_TEMPLATE;

    renderAdminCustomFieldsList();
  }

  function renderAdminCustomFieldsList() {
    const list = $('admin-custom-fields-list');
    list.innerHTML = '';
    if (!appConfig.customFields.length) {
      list.innerHTML = '<p class="muted-text">No custom fields added yet. Add any extra field on the left!</p>';
      return;
    }
    appConfig.customFields.forEach((cf, idx) => {
      const item = document.createElement('div');
      item.className = 'cf-item';
      item.innerHTML = `
        <div>
          <strong>${escapeHtml(cf.label)}</strong>
          <div class="muted-text">${escapeHtml(cf.type)} • ${cf.required ? 'Required' : 'Optional'}</div>
        </div>
        <button type="button" class="btn btn-danger-outline btn-sm" data-del-cf="${idx}">Delete</button>
      `;
      item.querySelector('[data-del-cf]').addEventListener('click', () => {
        appConfig.customFields.splice(idx, 1);
        saveConfig(appConfig);
        applySiteConfig();
        renderAdminCustomFieldsList();
        showToast('Custom field removed.');
      });
      list.appendChild(item);
    });
  }

  async function refreshAdminSubmissions() {
    submissionsCache = await dbGetAllSubmissions();
    $('admin-sub-count').textContent = String(submissionsCache.length);

    const paidCount = submissionsCache.filter((s) => s.payment && s.payment.status === 'Verified').length;
    const pendingCount = submissionsCache.filter((s) => s.payment && s.payment.status === 'UTR Submitted').length;
    const unpaidCount = submissionsCache.length - paidCount - pendingCount;

    $('admin-stats-row').innerHTML = `
      <div class="stat-card"><span>Total Students</span><strong>${submissionsCache.length}</strong></div>
      <div class="stat-card"><span>Paid (Green)</span><strong style="color:#4ade80">${paidCount}</strong></div>
      <div class="stat-card"><span>Manual Check (Amber)</span><strong style="color:#fbbf24">${pendingCount}</strong></div>
      <div class="stat-card"><span>Unpaid (Red)</span><strong style="color:#f87171">${unpaidCount}</strong></div>
    `;

    renderSubmissionsTable();
  }

  function attachTwoTapConfirm(btn, confirmLabel, onConfirm) {
    if (!btn) return;
    const originalText = btn.textContent;
    let timer = null;
    btn.addEventListener('click', async () => {
      if (btn.dataset.armed !== '1') {
        btn.dataset.armed = '1';
        btn.textContent = confirmLabel;
        timer = setTimeout(() => {
          btn.dataset.armed = '0';
          btn.textContent = originalText;
        }, 4000);
        return;
      }
      clearTimeout(timer);
      btn.dataset.armed = '0';
      btn.textContent = originalText;
      await onConfirm();
    });
  }

  async function setSubmissionPaymentStatus(rec, status, remark, extraPay) {
    rec.payment = rec.payment || {};
    rec.payment.status = status;
    if (extraPay) {
      if (extraPay.amount !== undefined) rec.payment.amount = Number(extraPay.amount) || 0;
      if (extraPay.utr !== undefined) rec.payment.utr = extraPay.utr;
    }
    if (typeof remark === 'string') rec.counselorRemark = remark;
    await dbPutSubmission(rec);
    postToCloud({
      action: 'updatePayment',
      regId: rec.regId,
      status: rec.payment.status,
      utr: rec.payment.utr || '',
      amount: rec.payment.amount ?? appConfig.payment.feeAmount,
      remark: rec.counselorRemark || ''
    });
    const label = getPaymentBadgeInfo(rec.payment).label;
    showToast(`${rec.regId} updated to ${label}!`);
    refreshAdminSubmissions();
  }

  function renderSubmissionsTable() {
    const q = ($('admin-search').value || '').trim().toLowerCase();
    const payFilter = $('admin-filter-pay').value;
    const tbody = $('admin-submissions-tbody');
    tbody.innerHTML = '';

    const filtered = submissionsCache.filter((s) => {
      const pStatus = (s.payment && s.payment.status) || 'Unpaid';
      if (payFilter !== 'all' && pStatus !== payFilter) return false;
      if (!q) return true;
      const hay = [
        s.regId, s.studentName, s.fatherName, s.motherName,
        s.studentContact, s.fatherContact, s.course,
        s.payment && s.payment.utr
      ].join(' ').toLowerCase();
      return hay.includes(q);
    });

    if (!filtered.length) {
      tbody.innerHTML = '<tr><td colspan="6" style="text-align:center;color:#94a3b8;padding:24px;">No registrations found.</td></tr>';
      return;
    }

    filtered.forEach((s) => {
      const tr = document.createElement('tr');
      const docCount = Object.keys(s.documents || {}).length;
      const payInfo = getPaymentBadgeInfo(s.payment);
      const verifyBtnHtml = payInfo.isPaid
        ? ''
        : `<button type="button" class="btn btn-success btn-sm" data-verify-id="${escapeHtml(s.regId)}" title="2-tap fail-safe: click twice to mark PAID">✓ Paid</button>`;
      const unpaidBtnHtml = (payInfo.isPaid || payInfo.isPending)
        ? `<button type="button" class="btn btn-danger-outline btn-sm" data-unpaid-id="${escapeHtml(s.regId)}" title="2-tap fail-safe: revert to UNPAID">✕ Unpaid</button>`
        : '';
      tr.innerHTML = `
        <td><strong>${escapeHtml(s.regId)}</strong><br><span class="muted-text">${escapeHtml((s.createdAt || '').slice(0, 10))}</span></td>
        <td><strong>${escapeHtml(s.studentName)}</strong> (${escapeHtml(s.age)}/${escapeHtml(s.gender)})<br><span class="muted-text">F: ${escapeHtml(s.fatherName)} • M: ${escapeHtml(s.motherName)}</span></td>
        <td>S: ${escapeHtml(s.studentContact)}<br>F: ${escapeHtml(s.fatherContact)}</td>
        <td>${escapeHtml(s.course || 'Undecided')}<br><span class="muted-text">${docCount} doc(s)${s.selfie ? ' • Selfie' : ''}${s.signature ? ' • Sign' : ''}</span></td>
        <td><span class="badge-status ${payInfo.adminBadgeClass}">${escapeHtml(payInfo.label)}</span><br><span class="muted-text">${escapeHtml(payInfo.sublabel)}</span></td>
        <td style="display:flex;gap:6px;flex-wrap:wrap;">
          ${verifyBtnHtml}
          ${unpaidBtnHtml}
          <button type="button" class="btn btn-primary btn-sm" data-view-id="${escapeHtml(s.regId)}">View</button>
          <button type="button" class="btn btn-danger-outline btn-sm" data-del-id="${escapeHtml(s.regId)}">Del</button>
        </td>
      `;
      attachTwoTapConfirm(tr.querySelector('[data-verify-id]'), '⚠️ Confirm Paid?', () => setSubmissionPaymentStatus(s, 'Verified'));
      attachTwoTapConfirm(tr.querySelector('[data-unpaid-id]'), '⚠️ Confirm Unpaid?', () => setSubmissionPaymentStatus(s, 'Unpaid'));
      attachTwoTapConfirm(tr.querySelector('[data-del-id]'), '⚠️ Confirm Del?', async () => {
        await dbDeleteSubmission(s.regId);
        postToCloud({ action: 'delete', regId: s.regId });
        showToast(`Deleted ${s.regId}`);
        refreshAdminSubmissions();
      });
      tr.querySelector('[data-view-id]').addEventListener('click', () => openDossierModal(s.regId));
      tbody.appendChild(tr);
    });
  }

  function openDossierModal(regId) {
    const rec = submissionsCache.find((x) => x.regId === regId);
    if (!rec) return;
    currentDossierId = regId;
    $('dossier-title').textContent = `Student Dossier • ${rec.regId}`;

    let docsHtml = '';
    Object.entries(rec.documents || {}).forEach(([key, arr]) => {
      const def = (appConfig.docDefs || []).find((d) => d.key === key);
      const label = def ? def.label : key;
      (arr || []).forEach((file, idx) => {
        const preview = file.type && file.type.startsWith('image/') && file.dataUrl
          ? `<img src="${file.dataUrl}" alt="${escapeHtml(label)}" />`
          : file.dataUrl
            ? `<div style="margin-top:8px"><a href="${file.dataUrl}" download="${escapeHtml(file.name)}">📄 Download ${escapeHtml(file.name)}</a></div>`
            : `<div class="muted-text" style="margin-top:6px;">📄 ${escapeHtml(file.name || 'File metadata synced')}</div>`;
        const textBlock = file.textContent
          ? `<div class="portal-doc-text-preview" style="margin-top:6px;">${escapeHtml(file.textContent)}</div>`
          : '';
        docsHtml += `<div class="dossier-doc-box"><strong>${escapeHtml(label)}${arr.length > 1 ? ` #${idx + 1}` : ''}</strong>${preview}${textBlock}</div>`;
      });
    });
    if (rec.payment && rec.payment.screenshot) {
      docsHtml += `<div class="dossier-doc-box"><strong>Payment Screenshot</strong><img src="${rec.payment.screenshot.dataUrl}" alt="Payment Screenshot" /></div>`;
    }

    const customHtml = Object.entries(rec.customValues || {}).map(([k, v]) => {
      if (v && typeof v === 'object' && v.dataUrl) {
        return `<div><strong>${escapeHtml(k)}:</strong> <a href="${v.dataUrl}" download="${escapeHtml(v.name)}">${escapeHtml(v.name)}</a></div>`;
      }
      return `<div><strong>${escapeHtml(k)}:</strong> ${escapeHtml(v)}</div>`;
    }).join('');

    $('dossier-body').innerHTML = `
      ${buildPassHTML(rec)}
      <div class="pass-kv">
        <div><strong>Email:</strong> ${escapeHtml(rec.email || '-')}</div>
        <div><strong>DOB:</strong> ${escapeHtml(rec.dob || '-')}</div>
        <div><strong>Category:</strong> ${escapeHtml(rec.category || '-')}</div>
        <div><strong>10th Details:</strong> ${escapeHtml(rec.tenthPercent || '-')}</div>
        <div><strong>12th Details:</strong> ${escapeHtml(rec.twelfthPercent || '-')}</div>
        <div><strong>Aadhaar No:</strong> ${escapeHtml(rec.aadhaarNumber || '-')}</div>
        <div><strong>Jan Aadhaar No:</strong> ${escapeHtml(rec.janaadhaarNumber || '-')}</div>
        <div><strong>Bank Note:</strong> ${escapeHtml(rec.bankAccountNote || '-')}</div>
        ${customHtml}
      </div>
      <div class="grid-3">
        <div class="field-group">
          <label for="dossier-pay-status">Payment Status</label>
          <select id="dossier-pay-status">
            <option value="Unpaid" ${(!rec.payment || rec.payment.status === 'Unpaid') ? 'selected' : ''}>UNPAID (Red)</option>
            <option value="UTR Submitted" ${(rec.payment && rec.payment.status === 'UTR Submitted') ? 'selected' : ''}>PENDING VERIFY (Amber)</option>
            <option value="Verified" ${(rec.payment && rec.payment.status === 'Verified') ? 'selected' : ''}>PAID (Green)</option>
          </select>
        </div>
        <div class="field-group">
          <label for="dossier-pay-amount">Fee Amount (₹)</label>
          <input type="number" id="dossier-pay-amount" min="0" value="${escapeHtml((rec.payment && rec.payment.amount) || appConfig.payment.feeAmount)}" />
        </div>
        <div class="field-group">
          <label for="dossier-pay-utr">UTR / Reference ID</label>
          <input type="text" id="dossier-pay-utr" value="${escapeHtml((rec.payment && rec.payment.utr) || '')}" placeholder="UTR or Cash / Receipt" />
        </div>
      </div>
      <div class="field-group">
        <label for="dossier-remark-input">Counselor Remark / Verification Note</label>
        <input type="text" id="dossier-remark-input" value="${escapeHtml(rec.counselorRemark || '')}" placeholder="e.g. Docs verified by Chetna Mam" />
      </div>
      <div>
        <h4>Uploaded Documents &amp; Proofs</h4>
        <div class="dossier-docs-grid">${docsHtml || '<p class="muted-text">No documents uploaded.</p>'}</div>
      </div>
    `;

    $('dossier-foot').innerHTML = `
      <button type="button" class="btn btn-success btn-sm" id="btn-dossier-verify-pay">✅ Mark PAID</button>
      <button type="button" class="btn btn-outline btn-sm" id="btn-dossier-unpaid-pay" style="border-color:#ef4444;color:#b91c1c;">✕ Mark UNPAID</button>
      <button type="button" class="btn btn-primary btn-sm" id="btn-dossier-save-remark">💾 Save Fee &amp; Remark</button>
      <button type="button" class="btn btn-outline btn-sm" id="btn-dossier-close">Close</button>
    `;

    const readDossierPay = () => ({
      amount: $('dossier-pay-amount').value,
      utr: $('dossier-pay-utr').value.trim()
    });

    attachTwoTapConfirm($('btn-dossier-verify-pay'), '⚠️ Click Again to Confirm PAID', async () => {
      await setSubmissionPaymentStatus(rec, 'Verified', $('dossier-remark-input').value.trim(), readDossierPay());
      $('dossier-modal').classList.add('hidden');
    });

    attachTwoTapConfirm($('btn-dossier-unpaid-pay'), '⚠️ Click Again to Confirm UNPAID', async () => {
      await setSubmissionPaymentStatus(rec, 'Unpaid', $('dossier-remark-input').value.trim(), readDossierPay());
      $('dossier-modal').classList.add('hidden');
    });

    $('btn-dossier-save-remark').addEventListener('click', async () => {
      const nextStatus = $('dossier-pay-status').value;
      await setSubmissionPaymentStatus(rec, nextStatus, $('dossier-remark-input').value.trim(), readDossierPay());
      $('dossier-modal').classList.add('hidden');
    });

    $('btn-dossier-close').addEventListener('click', () => $('dossier-modal').classList.add('hidden'));
    $('dossier-modal').classList.remove('hidden');
  }

  function csvCell(val) {
    const s = String(val ?? '').replace(/"/g, '""');
    return `"${s}"`;
  }

  function exportSubmissionsCSV() {
    const headers = [
      'RegID', 'Username', 'CreatedAt', 'StudentName', 'FatherName', 'MotherName',
      'StudentContact', 'FatherContact', 'Age', 'Gender', 'Address',
      'Course', 'Email', 'DOB', 'Category', '10th', '12th',
      'AadhaarNo', 'JanAadhaarNo', 'PaymentStatus', 'UTR', 'Amount', 'DocsCount', 'DocTextNotes', 'Remark'
    ];
    const rows = submissionsCache.map((s) => [
      s.regId, s.username, s.createdAt, s.studentName, s.fatherName, s.motherName,
      s.studentContact, s.fatherContact, s.age, s.gender, s.address,
      s.course, s.email, s.dob, s.category, s.tenthPercent, s.twelfthPercent,
      s.aadhaarNumber, s.janaadhaarNumber,
      s.payment && s.payment.status, s.payment && s.payment.utr, s.payment && s.payment.amount,
      Object.keys(s.documents || {}).length, s.documentTextNotes, s.counselorRemark
    ].map(csvCell).join(','));
    const csv = [headers.join(','), ...rows].join('\n');
    downloadTextFile(csv, `akhm-registrations-${new Date().toISOString().slice(0, 10)}.csv`, 'text/csv');
  }

  function downloadTextFile(text, filename, mime) {
    const blob = new Blob([text], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  // ---------- Returning Student Portal (Private by Username) ----------
  let portalQrTimerHandle = null;
  let activePortalRecord = null;

  function stopPortalQrTimer() {
    if (portalQrTimerHandle) {
      clearInterval(portalQrTimerHandle);
      portalQrTimerHandle = null;
    }
  }

  function openStudentPortal() {
    const sec = $('student-portal-section');
    sec.classList.remove('hidden');
    $('registration-form').classList.add('hidden');
    $('registration-success-card').classList.add('hidden');
    $('portal-lookup-error').classList.add('hidden');
    document.querySelectorAll('.nav-pill').forEach((p) => p.classList.remove('active'));
    if ($('nav-student-portal')) $('nav-student-portal').classList.add('active');
    const topY = Math.max(0, sec.getBoundingClientRect().top + window.scrollY - 76);
    window.scrollTo({ top: topY, behavior: 'smooth' });
    setTimeout(() => {
      try {
        $('portal-username-input').focus({ preventScroll: true });
      } catch {
        // Ignore on older browsers
      }
    }, 50);
  }

  function closeStudentPortal() {
    stopPortalQrTimer();
    activePortalRecord = null;
    $('student-portal-section').classList.add('hidden');
    $('portal-dashboard').classList.add('hidden');
    $('portal-dashboard').innerHTML = '';
    $('registration-form').classList.remove('hidden');
    document.querySelectorAll('.nav-pill').forEach((p) => p.classList.remove('active'));
    const firstPill = document.querySelector('.nav-pill');
    if (firstPill) firstPill.classList.add('active');
  }

  async function lookupStudentByUsername() {
    const uname = normalizeUsername($('portal-username-input').value);
    const pass = ($('portal-passcode-input').value || '').trim();
    const errEl = $('portal-lookup-error');
    errEl.classList.add('hidden');

    if (!uname) {
      errEl.textContent = 'Please enter your username.';
      errEl.classList.remove('hidden');
      return;
    }

    let match = null;
    const localSubs = await dbGetAllSubmissions();
    match = localSubs.find((s) => normalizeUsername(s.username) === uname) || null;

    if (appConfig.webhookUrl) {
      try {
        const sep = appConfig.webhookUrl.includes('?') ? '&' : '?';
        const resp = await fetch(`${appConfig.webhookUrl}${sep}username=${encodeURIComponent(uname)}`);
        if (resp.ok) {
          const data = await resp.json();
          if (data && Array.isArray(data.submissions) && data.submissions.length) {
            const remote = data.submissions.find((s) => normalizeUsername(s.username) === uname);
            if (remote) {
              match = Object.assign({}, match || {}, remote);
              if (match.regId) await dbPutSubmission(match);
            }
          }
        }
      } catch {
        // Offline / local fallback
      }
    }

    if (!match) {
      errEl.textContent = 'No registration found with that username.';
      errEl.classList.remove('hidden');
      $('portal-dashboard').classList.add('hidden');
      return;
    }

    if (match.studentPasscode && match.studentPasscode !== pass) {
      errEl.textContent = 'Incorrect passcode for this username.';
      errEl.classList.remove('hidden');
      $('portal-dashboard').classList.add('hidden');
      return;
    }

    activePortalRecord = match;
    renderStudentPortalDashboard(match);
  }

  function renderStudentPortalDashboard(rec) {
    stopPortalQrTimer();
    const dash = $('portal-dashboard');
    dash.classList.remove('hidden');
    const payInfo = getPaymentBadgeInfo(rec.payment);
    const feeAmt = (rec.payment && rec.payment.amount) || appConfig.payment.feeAmount || 2500;

    const payLaterBlock = !payInfo.isPaid ? `
      <div class="portal-pay-box" id="portal-pay-box">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;">
          <div>
            <h3 style="margin:0;">💳 Pay Registration Fee Later (₹${escapeHtml(feeAmt)})</h3>
            <p class="muted-text" style="color:var(--ink-muted);">Pay to <strong>${escapeHtml(appConfig.payment.mobile)}</strong> (${escapeHtml(appConfig.payment.upiId)}) via 10-minute UPI QR.</p>
          </div>
          <button type="button" class="btn btn-primary btn-sm" id="btn-portal-gen-qr">⚡ Generate 10-Min Pay QR</button>
        </div>
        <div id="portal-qr-area" class="hidden" style="margin-top:14px;">
          <div class="pay-active">
            <div class="qr-card-panel">
              <div class="qr-timer-bar"><span class="live-dot"></span><span>Expires in: <strong id="portal-qr-countdown">10:00</strong></span></div>
              <div class="qr-svg-wrap" id="portal-qr-svg-wrap"></div>
              <p class="qr-scan-caption">Amount: <strong>₹${escapeHtml(feeAmt)}</strong></p>
              <a id="portal-upi-link" href="#" class="btn btn-secondary btn-sm">📱 Open UPI App</a>
            </div>
            <div class="pay-confirm-panel">
              <h4>Submit UTR / Screenshot After Paying</h4>
              <div class="field-group">
                <label for="portal-utr-input">12-Digit UTR / Transaction Reference</label>
                <input type="text" id="portal-utr-input" placeholder="e.g. 612345678901" />
              </div>
              <div class="field-group">
                <label for="portal-pay-shot">Payment Screenshot (Optional)</label>
                <input type="file" id="portal-pay-shot" accept="image/*" />
              </div>
              <button type="button" class="btn btn-success btn-sm" id="btn-portal-confirm-pay">✅ Submit Payment Details</button>
            </div>
          </div>
        </div>
      </div>
    ` : '';

    const docChecklistHtml = (appConfig.docDefs || []).filter((d) => d.enabled !== false).map((def) => {
      const files = (rec.documents && rec.documents[def.key]) || [];
      const uploaded = files.length > 0;
      const filesHtml = files.map((f) => {
        const txtHtml = f.textContent ? `<div class="portal-doc-text-preview">${escapeHtml(f.textContent)}</div>` : '';
        const dlHtml = f.dataUrl
          ? `<a href="${f.dataUrl}" download="${escapeHtml(f.name)}" style="font-size:0.78rem;">📄 ${escapeHtml(f.name)}</a>`
          : `<span style="font-size:0.78rem;">📄 ${escapeHtml(f.name || 'Attached')}</span>`;
        return `<div>${dlHtml}${txtHtml}</div>`;
      }).join('');
      return `
        <div class="portal-doc-item ${uploaded ? 'is-uploaded' : 'is-missing'}">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;">
            <strong>${escapeHtml(def.icon)} ${escapeHtml(def.label)}</strong>
            <span class="badge-status ${uploaded ? 'badge-paid' : 'badge-unpaid'}">${uploaded ? 'UPLOADED' : 'NOT UPLOADED'}</span>
          </div>
          ${filesHtml}
          <label class="btn btn-outline btn-sm file-btn" style="margin-top:auto;">
            ${uploaded ? '🔄 Replace / Add' : '📤 Upload Now'}
            <input type="file" accept="image/*,application/pdf,.txt" ${def.multiple ? 'multiple' : ''} data-portal-doc="${escapeHtml(def.key)}" hidden />
          </label>
        </div>
      `;
    }).join('');

    dash.innerHTML = `
      <div class="portal-summary-bar">
        <div>
          <span class="opt">Username: <code>${escapeHtml(rec.username)}</code> • Reg ID: <strong>${escapeHtml(rec.regId)}</strong></span>
          <h3 style="margin:4px 0 0;">Welcome, ${escapeHtml(rec.studentName)}!</h3>
        </div>
        <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
          <span class="pay-status-pill ${payInfo.pillClass}">${payInfo.isPaid ? '✓ PAID' : payInfo.isPending ? '⏳ PENDING VERIFY' : '✕ UNPAID'}</span>
          <button type="button" class="btn btn-outline btn-sm" id="btn-portal-logout">Log Out</button>
        </div>
      </div>

      ${payLaterBlock}

      <div class="mt-md">
        ${buildPassHTML(rec)}
      </div>

      <div class="mt-md">
        <h3>📂 Your Document Status (Uploaded vs Not Uploaded)</h3>
        <div class="portal-checklist-grid">
          ${docChecklistHtml}
          <div class="portal-doc-item ${rec.selfie ? 'is-uploaded' : 'is-missing'}">
            <div style="display:flex;justify-content:space-between;align-items:center;">
              <strong>🤳 Student Selfie</strong>
              <span class="badge-status ${rec.selfie ? 'badge-paid' : 'badge-unpaid'}">${rec.selfie ? 'UPLOADED' : 'NOT UPLOADED'}</span>
            </div>
            <label class="btn btn-outline btn-sm file-btn" style="margin-top:auto;">
              ${rec.selfie ? '🔄 Replace Selfie' : '📤 Upload Selfie'}
              <input type="file" accept="image/*" id="portal-selfie-upload" hidden />
            </label>
          </div>
          <div class="portal-doc-item ${rec.signature ? 'is-uploaded' : 'is-missing'}">
            <div style="display:flex;justify-content:space-between;align-items:center;">
              <strong>✍️ Signature</strong>
              <span class="badge-status ${rec.signature ? 'badge-paid' : 'badge-unpaid'}">${rec.signature ? 'UPLOADED' : 'NOT UPLOADED'}</span>
            </div>
            <label class="btn btn-outline btn-sm file-btn" style="margin-top:auto;">
              ${rec.signature ? '🔄 Replace Sign' : '📤 Upload Sign'}
              <input type="file" accept="image/*" id="portal-sign-upload" hidden />
            </label>
          </div>
        </div>
      </div>

      <div class="field-group mt-md">
        <label for="portal-doc-text-notes">📝 Your Saved Document / PDF Text Details</label>
        <textarea id="portal-doc-text-notes" rows="3" placeholder="Add or update any certificate details or PDF text...">${escapeHtml(rec.documentTextNotes || '')}</textarea>
        <div style="margin-top:8px;">
          <button type="button" class="btn btn-primary btn-sm" id="btn-portal-save-notes">💾 Save Document Text Notes</button>
        </div>
      </div>
    `;

    $('btn-portal-logout').addEventListener('click', () => {
      stopPortalQrTimer();
      activePortalRecord = null;
      dash.classList.add('hidden');
      dash.innerHTML = '';
      $('portal-username-input').value = '';
      $('portal-passcode-input').value = '';
    });

    if ($('btn-portal-gen-qr')) {
      $('btn-portal-gen-qr').addEventListener('click', () => {
        const cfg = appConfig.payment;
        const ref = `AKHM${Date.now().toString().slice(-6)}`;
        const upiUri = `upi://pay?pa=${encodeURIComponent(cfg.upiId)}&pn=${encodeURIComponent((cfg.payeeName || 'AK College').slice(0, 32))}&am=${encodeURIComponent(String(feeAmt))}&cu=INR&tn=${encodeURIComponent(ref + ' ' + rec.username)}`;
        $('portal-qr-svg-wrap').innerHTML = window.SimpleQR.toSVG(upiUri, { size: 200, margin: 4 });
        $('portal-upi-link').href = upiUri;
        $('portal-qr-area').classList.remove('hidden');

        let secs = Math.max(1, Number(cfg.qrMinutes || 10)) * 60;
        $('portal-qr-countdown').textContent = formatMMSS(secs);
        stopPortalQrTimer();
        portalQrTimerHandle = setInterval(() => {
          secs--;
          const cd = $('portal-qr-countdown');
          if (cd) cd.textContent = formatMMSS(Math.max(0, secs));
          if (secs <= 0) {
            stopPortalQrTimer();
            const wrap = $('portal-qr-svg-wrap');
            if (wrap) wrap.innerHTML = '<p class="muted-text">QR expired &amp; vanished. Click Generate again.</p>';
          }
        }, 1000);
      });
    }

    if ($('btn-portal-confirm-pay')) {
      $('btn-portal-confirm-pay').addEventListener('click', async () => {
        const utr = ($('portal-utr-input').value || '').trim();
        const shotEl = $('portal-pay-shot');
        const hasShot = shotEl && shotEl.files && shotEl.files[0];
        if (!utr && !hasShot) {
          showToast('Enter UTR number or attach payment screenshot.');
          return;
        }
        let shot = null;
        if (hasShot) shot = await processUploadedFile(shotEl.files[0]);
        rec.payment = {
          status: 'UTR Submitted',
          utr,
          amount: Number(feeAmt),
          ref: rec.regId,
          paidAt: new Date().toISOString(),
          screenshot: shot
        };
        stopPortalQrTimer();
        await dbPutSubmission(rec);
        syncToCloudWebhook(rec);
        showToast('Payment submitted! Status updated to PENDING VERIFY.');
        renderStudentPortalDashboard(rec);
      });
    }

    dash.querySelectorAll('[data-portal-doc]').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const key = inp.dataset.portalDoc;
        const files = Array.from(e.target.files || []);
        if (!files.length) return;
        const def = (appConfig.docDefs || []).find((d) => d.key === key);
        const maxFiles = (def && def.maxFiles) || 1;
        try {
          const processed = [];
          for (const f of files.slice(0, maxFiles)) processed.push(await processUploadedFile(f));
          rec.documents = rec.documents || {};
          rec.documents[key] = processed;
          await dbPutSubmission(rec);
          syncToCloudWebhook(rec);
          showToast(`${def ? def.label : key} updated!`);
          renderStudentPortalDashboard(rec);
        } catch (err) {
          showToast(err.message);
        }
      });
    });

    if ($('portal-selfie-upload')) {
      $('portal-selfie-upload').addEventListener('change', async (e) => {
        const f = e.target.files && e.target.files[0];
        if (!f) return;
        const res = await processUploadedFile(f);
        rec.selfie = res.dataUrl;
        await dbPutSubmission(rec);
        showToast('Selfie updated!');
        renderStudentPortalDashboard(rec);
      });
    }

    if ($('portal-sign-upload')) {
      $('portal-sign-upload').addEventListener('change', async (e) => {
        const f = e.target.files && e.target.files[0];
        if (!f) return;
        const res = await processUploadedFile(f);
        rec.signature = res.dataUrl;
        await dbPutSubmission(rec);
        showToast('Signature updated!');
        renderStudentPortalDashboard(rec);
      });
    }

    $('btn-portal-save-notes').addEventListener('click', async () => {
      rec.documentTextNotes = $('portal-doc-text-notes').value.trim();
      await dbPutSubmission(rec);
      syncToCloudWebhook(rec);
      showToast('Document / PDF text notes saved!');
      renderStudentPortalDashboard(rec);
    });
  }

  // ---------- Event Binding ----------
  function bindEvents() {
    CORE_REQUIRED_IDS.forEach((id) => {
      const el = $(id);
      if (el) {
        el.addEventListener('input', () => {
          el.classList.remove('field-invalid');
          updateRequiredProgress();
        });
        el.addEventListener('change', updateRequiredProgress);
      }
    });

    // Selfie buttons
    $('btn-start-camera').addEventListener('click', startCamera);
    $('btn-retake-selfie').addEventListener('click', () => {
      selfieDataUrl = '';
      startCamera();
    });
    $('btn-snap-selfie').addEventListener('click', captureSelfieSnap);
    $('btn-clear-selfie').addEventListener('click', () => {
      selfieDataUrl = '';
      stopCamera();
      updateSelfieUI();
    });
    $('selfie-file-input').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      try {
        const res = await processUploadedFile(f);
        selfieDataUrl = res.dataUrl;
        stopCamera();
        updateSelfieUI();
        showToast('Selfie photo uploaded!');
      } catch (err) {
        showToast(err.message);
      }
    });

    // Payment buttons
    $('btn-generate-qr').addEventListener('click', generatePaymentQR);
    $('btn-regen-qr').addEventListener('click', generatePaymentQR);
    $('btn-reset-payment').addEventListener('click', () => {
      paymentState = { status: 'Unpaid', utr: '', amount: 0, ref: '', paidAt: '', screenshot: null };
      updateLivePaymentIndicators();
      generatePaymentQR();
    });
    $('btn-cancel-qr').addEventListener('click', () => {
      vanishQrAndReset();
      showPaymentPane('pay-state-idle');
    });
    $('btn-confirm-payment').addEventListener('click', confirmPaymentWithBank);

    // Returning Student Portal buttons
    $('btn-open-student-portal').addEventListener('click', openStudentPortal);
    $('nav-student-portal').addEventListener('click', (e) => {
      e.preventDefault();
      openStudentPortal();
    });
    $('btn-close-student-portal').addEventListener('click', closeStudentPortal);
    $('btn-portal-lookup').addEventListener('click', lookupStudentByUsername);
    $('portal-username-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') lookupStudentByUsername();
    });
    $('portal-passcode-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') lookupStudentByUsername();
    });

    // Form submit / reset / pass
    $('registration-form').addEventListener('submit', handleFormSubmit);
    $('btn-reset-form').addEventListener('click', () => {
      resetWholeForm();
      showToast('Form cleared.');
    });
    $('btn-print-pass').addEventListener('click', () => window.print());
    $('btn-new-registration').addEventListener('click', () => {
      resetWholeForm();
      $('registration-success-card').classList.add('hidden');
      $('registration-form').classList.remove('hidden');
      window.scrollTo({ top: 0, behavior: 'smooth' });
    });

    // Admin Lock / Unlock
    $('btn-toggle-admin-lock').addEventListener('click', () => {
      if (adminUnlocked) {
        $('admin-dashboard').scrollIntoView({ behavior: 'smooth' });
        return;
      }
      $('admin-lock-box').classList.toggle('hidden');
      $('admin-pin-input').focus();
    });

    const attemptUnlock = async () => {
      const btn = $('btn-unlock-admin');
      const pin = $('admin-pin-input').value;
      if (appConfig.webhookUrl) {
        btn.disabled = true;
        btn.textContent = 'Syncing...';
        await syncFromCloud();
        btn.disabled = false;
        btn.textContent = 'Unlock Panel';
      }
      if (pin === appConfig.adminPin) {
        adminUnlocked = true;
        $('admin-pin-error').classList.add('hidden');
        $('admin-lock-box').classList.add('hidden');
        $('admin-dashboard').classList.remove('hidden');
        $('admin-pin-input').value = '';
        populateAdminEditorFields();
        refreshAdminSubmissions();
        showToast('Admin Panel Unlocked!');
      } else {
        $('admin-pin-error').classList.remove('hidden');
      }
    };

    $('btn-unlock-admin').addEventListener('click', attemptUnlock);
    $('admin-pin-input').addEventListener('keydown', (e) => {
      if (e.key === 'Enter') attemptUnlock();
    });

    $('btn-lock-admin').addEventListener('click', () => {
      adminUnlocked = false;
      $('admin-dashboard').classList.add('hidden');
      showToast('Admin Panel Locked.');
    });

    // Admin Tabs
    document.querySelectorAll('.admin-tab').forEach((tab) => {
      tab.addEventListener('click', () => {
        document.querySelectorAll('.admin-tab').forEach((t) => t.classList.remove('active'));
        document.querySelectorAll('.admin-tab-pane').forEach((p) => p.classList.remove('active'));
        tab.classList.add('active');
        $(`tab-${tab.dataset.tab}`).classList.add('active');
      });
    });

    // Submissions search/filter/export/sample
    $('admin-search').addEventListener('input', renderSubmissionsTable);
    $('admin-filter-pay').addEventListener('change', renderSubmissionsTable);
    $('btn-export-csv').addEventListener('click', exportSubmissionsCSV);
    $('btn-export-json').addEventListener('click', () => {
      downloadTextFile(JSON.stringify(submissionsCache, null, 2), `akhm-backup-${new Date().toISOString().slice(0, 10)}.json`, 'application/json');
    });

    $('import-json-input').addEventListener('change', async (e) => {
      const f = e.target.files && e.target.files[0];
      if (!f) return;
      try {
        const arr = JSON.parse(await f.text());
        if (!Array.isArray(arr)) throw new Error('Invalid JSON backup');
        for (const item of arr) {
          if (item && item.regId) await dbPutSubmission(item);
        }
        showToast(`Imported ${arr.length} record(s)!`);
        refreshAdminSubmissions();
      } catch (err) {
        showToast(err.message);
      }
    });

    $('btn-add-demo-student').addEventListener('click', async () => {
      const sample = {
        regId: `AKHM-2026-${String(Math.floor(1000 + Math.random() * 9000))}`,
        createdAt: new Date().toISOString(),
        studentName: 'Riya Verma',
        fatherName: 'Manoj Verma',
        motherName: 'Kavita Verma',
        studentContact: '9876543210',
        fatherContact: '9829012345',
        age: '18',
        gender: 'Female',
        address: '42 Malviya Nagar, Jaipur, Rajasthan',
        course: appConfig.courses[0] || 'BHM Hotel Management',
        email: 'riya.verma@example.com',
        documents: {},
        selfie: '',
        signature: '',
        payment: { status: 'UTR Submitted', utr: '614298761234', amount: appConfig.payment.feeAmount, ref: 'SAMPLE' },
        counselorRemark: 'Sample entry for testing'
      };
      await dbPutSubmission(sample);
      refreshAdminSubmissions();
      showToast('Sample student added!');
    });

    // Save Site Editor
    $('btn-save-site-cfg').addEventListener('click', () => {
      appConfig.collegeName = $('cfg-collegeName').value.trim() || DEFAULT_CONFIG.collegeName;
      appConfig.admissionBadge = $('cfg-admissionBadge').value.trim() || DEFAULT_CONFIG.admissionBadge;
      appConfig.bannerText = $('cfg-bannerText').value.trim();
      appConfig.tagline = $('cfg-tagline').value.trim();
      appConfig.counselorName = $('cfg-counselorName').value.trim() || 'Chetna Mam';
      appConfig.counselorPhone = $('cfg-counselorPhone').value.trim() || '+919460825584';
      appConfig.counselorNote = $('cfg-counselorNote').value.trim();
      appConfig.theme = $('cfg-theme').value;
      appConfig.courses = $('cfg-courses').value.split('\n').map((x) => x.trim()).filter(Boolean);
      appConfig.highlights = $('cfg-highlights').value.split(',').map((x) => x.trim()).filter(Boolean);

      document.querySelectorAll('[data-doc-idx]').forEach((chk) => {
        const idx = Number(chk.dataset.docIdx);
        if (appConfig.docDefs[idx]) appConfig.docDefs[idx].enabled = chk.checked;
      });

      saveConfig(appConfig);
      applySiteConfig();
      showToast('Site changes saved & applied live!');
    });

    // Custom fields builder
    $('new-cf-type').addEventListener('change', (e) => {
      $('new-cf-options-wrap').classList.toggle('hidden', e.target.value !== 'select');
    });

    $('btn-add-custom-field').addEventListener('click', () => {
      const label = $('new-cf-label').value.trim();
      if (!label) {
        showToast('Enter a field label first.');
        return;
      }
      const type = $('new-cf-type').value;
      const required = $('new-cf-required').value === 'true';
      const options = $('new-cf-options').value.split(',').map((s) => s.trim()).filter(Boolean);
      appConfig.customFields.push({
        id: `cf_${Date.now()}`,
        label,
        type,
        required,
        options
      });
      saveConfig(appConfig);
      applySiteConfig();
      renderAdminCustomFieldsList();
      $('new-cf-label').value = '';
      $('new-cf-options').value = '';
      showToast(`Added "${label}" to form!`);
    });

    // Payment Settings Save
    $('btn-save-pay-cfg').addEventListener('click', () => {
      appConfig.payment.upiId = $('cfg-upiId').value.trim() || '9460825584@upi';
      appConfig.payment.payeeName = $('cfg-payeeName').value.trim() || DEFAULT_CONFIG.payment.payeeName;
      appConfig.payment.mobile = $('cfg-payMobile').value.trim() || '+919460825584';
      appConfig.payment.feeAmount = Math.max(1, Number($('cfg-feeAmount').value || 2500));
      appConfig.payment.qrMinutes = Math.max(1, Math.min(60, Number($('cfg-qrMinutes').value || 10)));
      appConfig.payment.bankVerifyApi = $('cfg-bankVerifyApi').value.trim();
      appConfig.payment.showPayment = $('cfg-showPayment').checked;

      saveConfig(appConfig);
      applySiteConfig();
      showToast('Payment & QR settings saved!');
    });

    // Cloud Sync Save & Test
    $('btn-save-webhook').addEventListener('click', async () => {
      appConfig.webhookUrl = $('cfg-webhookUrl').value.trim();
      saveConfig(appConfig, true);
      showToast('Cloud Sync URL saved!');
      if (appConfig.webhookUrl) {
        const ok = await syncFromCloud();
        if (ok) showToast('Synced latest config & students from cloud!');
      }
    });

    $('btn-copy-sync-link').addEventListener('click', async () => {
      const url = $('cfg-webhookUrl').value.trim() || appConfig.webhookUrl;
      if (!url) {
        showToast('Paste and save your Cloud Sync URL first.');
        return;
      }
      const shareUrl = `${window.location.origin}${window.location.pathname}?sync=${encodeURIComponent(url)}`;
      try {
        await navigator.clipboard.writeText(shareUrl);
        showToast('Shareable Sync Link copied! Open on any phone to auto-sync.');
      } catch {
        $('webhook-test-result').textContent = `Shareable Link: ${shareUrl}`;
      }
    });

    $('btn-test-webhook').addEventListener('click', async () => {
      const url = $('cfg-webhookUrl').value.trim();
      if (!url) {
        $('webhook-test-result').textContent = 'Please paste a Webhook / Apps Script URL first.';
        return;
      }
      try {
        await fetch(url, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'text/plain' },
          body: JSON.stringify({
            regId: 'TEST-PING',
            studentName: 'Test Connection',
            createdAt: new Date().toISOString()
          })
        });
        $('webhook-test-result').textContent = '✅ Ping sent! Check your Google Sheet / endpoint to verify arrival.';
      } catch (err) {
        $('webhook-test-result').textContent = `❌ Error: ${err.message}`;
      }
    });

    $('btn-copy-apps-script').addEventListener('click', async () => {
      try {
        await navigator.clipboard.writeText(APPS_SCRIPT_TEMPLATE);
        showToast('Apps Script copied to clipboard!');
      } catch {
        $('apps-script-template').select();
        document.execCommand('copy');
        showToast('Apps Script selected & copied!');
      }
    });

    // Security & Reset
    $('btn-change-pin').addEventListener('click', () => {
      const np = $('cfg-new-pin').value.trim();
      if (np.length < 4) {
        showToast('PIN must be at least 4 characters.');
        return;
      }
      appConfig.adminPin = np;
      saveConfig(appConfig);
      $('cfg-new-pin').value = '';
      if (appConfig.webhookUrl) {
        showToast('Admin PIN updated on this device & pushed to Cloud Sync!');
      } else {
        showToast('PIN saved on THIS device only. Connect Cloud Sync (Tab 5) so it updates all devices!');
      }
    });

    $('btn-export-config').addEventListener('click', () => {
      downloadTextFile(JSON.stringify(appConfig, null, 2), 'akhm-site-config.json', 'application/json');
    });

    $('btn-reset-defaults').addEventListener('click', () => {
      saveConfig(cloneDeep(DEFAULT_CONFIG));
      applySiteConfig();
      populateAdminEditorFields();
      showToast('Site settings reset to defaults.');
    });

    $('btn-close-dossier').addEventListener('click', () => $('dossier-modal').classList.add('hidden'));
    $('dossier-modal').addEventListener('click', (e) => {
      if (e.target === $('dossier-modal')) $('dossier-modal').classList.add('hidden');
    });
  }

  // ---------- Init ----------
  document.addEventListener('DOMContentLoaded', () => {
    const params = new URLSearchParams(window.location.search);
    const syncParam = params.get('sync');
    if (syncParam && syncParam.startsWith('http')) {
      appConfig.webhookUrl = syncParam;
      saveConfig(appConfig, false);
    }
    applySiteConfig();
    updateLivePaymentIndicators();
    initSignaturePad();
    bindEvents();
    if (appConfig.webhookUrl) syncFromCloud();
  });
})();
