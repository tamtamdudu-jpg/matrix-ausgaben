(function () {
  const RECENT_LABELS_KEY = 'matrix_ausgaben_recent_labels_v1';

  // State
  let isMinus = false;
  let parsedAmount = null;
  let isSending = false;
  const sessionEntries = [];

  // DOM refs
  const statusDot = document.getElementById('statusDot');
  const statusText = document.getElementById('statusText');
  const currentMonthBadge = document.getElementById('currentMonthBadge');
  const footerFilePath = document.getElementById('footerFilePath');

  const pillStep1 = document.getElementById('pillStep1');
  const pillStep2 = document.getElementById('pillStep2');
  const pillStep3 = document.getElementById('pillStep3');

  const alertBox = document.getElementById('alertBox');
  const alertTitle = document.getElementById('alertTitle');
  const alertMsg = document.getElementById('alertMsg');

  const step1Panel = document.getElementById('step1Panel');
  const step2Panel = document.getElementById('step2Panel');
  const sendingPanel = document.getElementById('sendingPanel');
  const successPanel = document.getElementById('successPanel');

  const euroMotif = document.getElementById('euroMotif');
  const btnSignPlus = document.getElementById('btnSignPlus');
  const btnSignMinus = document.getElementById('btnSignMinus');
  const amountWrap = document.getElementById('amountWrap');
  const amountMinusPrefix = document.getElementById('amountMinusPrefix');
  const amountInput = document.getElementById('amountInput');
  const toStep2Btn = document.getElementById('toStep2Btn');

  const previewAmountText = document.getElementById('previewAmountText');
  const backToStep1Btn = document.getElementById('backToStep1Btn');
  const labelInput = document.getElementById('labelInput');
  const recentChips = document.getElementById('recentChips');
  const sendToExcelBtn = document.getElementById('sendToExcelBtn');
  const sendingStatusMsg = document.getElementById('sendingStatusMsg');

  const doneAmount = document.getElementById('doneAmount');
  const doneLabel = document.getElementById('doneLabel');
  const doneCells = document.getElementById('doneCells');
  const nextEntryBtn = document.getElementById('nextEntryBtn');

  const remainingMonthLabel = document.getElementById('remainingMonthLabel');
  const remainingMeta = document.getElementById('remainingMeta');
  const remainingValue = document.getElementById('remainingValue');
  const refreshRemainingBtn = document.getElementById('refreshRemainingBtn');

  const sessionLog = document.getElementById('sessionLog');
  const sessionLogItems = document.getElementById('sessionLogItems');

  // Settings Modal refs
  const settingsModal = document.getElementById('settingsModal');
  const openSettingsBtn = document.getElementById('openSettingsBtn');
  const closeSettingsBtn = document.getElementById('closeSettingsBtn');
  const cfgAppKey = document.getElementById('cfgAppKey');
  const cfgFilePath = document.getElementById('cfgFilePath');
  const cfgRedirectUri = document.getElementById('cfgRedirectUri');
  const copyRedirectBtn = document.getElementById('copyRedirectBtn');
  const saveAndConnectBtn = document.getElementById('saveAndConnectBtn');
  const saveOnlyBtn = document.getElementById('saveOnlyBtn');
  const disconnectBtn = document.getElementById('disconnectBtn');

  function formatEuro(num) {
    const absStr = Math.abs(num).toLocaleString('de-DE', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
    return num < 0 ? `− ${absStr} €` : `${absStr} €`;
  }

  function showAlert(title, message, isSetupWarn = false) {
    alertTitle.textContent = title;
    alertMsg.textContent = message;
    alertBox.classList.toggle('setup-warn', isSetupWarn);
    alertBox.classList.add('visible');
  }

  function hideAlert() {
    alertBox.classList.remove('visible');
  }

  function updateMonthDisplay() {
    const now = new Date();
    const monthName = window.XlsxPatcher.GERMAN_MONTHS[now.getMonth()];
    currentMonthBadge.textContent = `${monthName} ${now.getFullYear()}`;
  }

  function updateConnectionUI() {
    const cfg = window.DropboxClient.loadConfig();
    const connected = window.DropboxClient.isConnected();

    footerFilePath.textContent = window.DropboxClient.normalizePath(cfg.filePath);
    statusDot.classList.toggle('connected', connected);
    statusText.textContent = connected ? 'Dropbox verbunden' : 'Nicht verbunden';

    if (!connected && !alertBox.classList.contains('visible')) {
      showAlert(
        'Einrichtung erforderlich',
        'Tippe oben rechts auf das Zahnrad, um deinen Dropbox App Key einzutragen und dein Konto einmalig zu verbinden.',
        true
      );
    }
  }

  function setStep(step) {
    [step1Panel, step2Panel, sendingPanel, successPanel].forEach((p) => p.classList.remove('active'));
    [pillStep1, pillStep2, pillStep3].forEach((p) => p.classList.remove('active', 'done'));

    if (step === 1) {
      step1Panel.classList.add('active');
      pillStep1.classList.add('active');
      setTimeout(() => amountInput.focus(), 60);
    } else if (step === 2) {
      step2Panel.classList.add('active');
      pillStep1.classList.add('done');
      pillStep2.classList.add('active');
      setTimeout(() => labelInput.focus(), 60);
    } else if (step === 'sending') {
      sendingPanel.classList.add('active');
      pillStep1.classList.add('done');
      pillStep2.classList.add('done');
      pillStep3.classList.add('active');
    } else if (step === 'success') {
      successPanel.classList.add('active');
      pillStep1.classList.add('done');
      pillStep2.classList.add('done');
      pillStep3.classList.add('active');
    }
  }

  function setMinusMode(flag) {
    isMinus = flag;
    btnSignPlus.classList.toggle('active-plus', !flag);
    btnSignMinus.classList.toggle('active-minus', flag);
    euroMotif.classList.toggle('minus-mode', flag);
    amountWrap.classList.toggle('minus-focus', flag);
    amountMinusPrefix.classList.toggle('visible', flag);
    validateAmount();
  }

  function parseGermanAmount(raw) {
    let s = String(raw || '').trim();
    if (!s) return null;

    // Detect typed minus sign and flip toggle automatically
    if (s.includes('-')) {
      s = s.replace(/-/g, '');
      amountInput.value = s;
      if (!isMinus) setMinusMode(true);
    }

    s = s.replace(/€|\s/g, '');
    // Handle both 1.234,56 and 12,50 and 12.50
    if (s.includes(',') && s.includes('.')) {
      s = s.replace(/\./g, '').replace(',', '.');
    } else if (s.includes(',')) {
      s = s.replace(',', '.');
    }

    if (!/^\d+(\.\d{0,2})?$/.test(s)) return null;
    const val = parseFloat(s);
    if (!Number.isFinite(val) || val <= 0) return null;
    return isMinus ? -val : val;
  }

  function validateAmount() {
    parsedAmount = parseGermanAmount(amountInput.value);
    toStep2Btn.disabled = parsedAmount === null;
  }

  function validateLabel() {
    const text = labelInput.value.trim();
    sendToExcelBtn.disabled = !text || isSending;
  }

  function loadRecentLabels() {
    try {
      const arr = JSON.parse(localStorage.getItem(RECENT_LABELS_KEY) || '[]');
      return Array.isArray(arr) ? arr.slice(0, 6) : [];
    } catch {
      return [];
    }
  }

  function saveRecentLabel(label) {
    const clean = label.trim();
    if (!clean) return;
    const existing = loadRecentLabels().filter((x) => x.toLowerCase() !== clean.toLowerCase());
    existing.unshift(clean);
    localStorage.setItem(RECENT_LABELS_KEY, JSON.stringify(existing.slice(0, 6)));
  }

  function renderRecentChips() {
    const items = loadRecentLabels();
    recentChips.innerHTML = '';
    items.forEach((lbl) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'quick-chip';
      btn.textContent = lbl;
      btn.addEventListener('click', () => {
        labelInput.value = lbl;
        validateLabel();
        labelInput.focus();
      });
      recentChips.appendChild(btn);
    });
  }

  function renderSessionLog() {
    if (sessionEntries.length === 0) {
      sessionLog.classList.remove('visible');
      return;
    }
    sessionLog.classList.add('visible');
    sessionLogItems.innerHTML = '';
    sessionEntries.forEach((item) => {
      const row = document.createElement('div');
      row.className = 'session-item';

      const left = document.createElement('div');
      const title = document.createElement('div');
      title.textContent = item.label;
      const meta = document.createElement('div');
      meta.className = 'session-item-meta';
      meta.textContent = `${item.monthLabel} · Zeile ${item.row} (${item.kostenRef}/${item.bezRef})`;
      left.appendChild(title);
      left.appendChild(meta);

      const val = document.createElement('div');
      val.className = 'session-item-val' + (item.amount < 0 ? ' is-minus' : '');
      val.textContent = formatEuro(item.amount);

      row.appendChild(left);
      row.appendChild(val);
      sessionLogItems.appendChild(row);
    });
  }

  // Step 1 -> Step 2
  function goToStep2() {
    validateAmount();
    if (parsedAmount === null) return;
    hideAlert();
    previewAmountText.textContent = formatEuro(parsedAmount);
    previewAmountText.classList.toggle('is-minus', parsedAmount < 0);
    renderRecentChips();
    validateLabel();
    setStep(2);
  }

  function renderRemainingResult(monthLabel, rem) {
    if (remainingMonthLabel && monthLabel) {
      remainingMonthLabel.textContent = monthLabel;
    }
    if (!rem || !rem.found || typeof rem.value !== 'number') {
      remainingValue.textContent = 'Nicht verfügbar';
      remainingValue.className = 'remaining-value is-muted';
      remainingMeta.textContent = (rem && rem.reason) ? rem.reason : 'Kein Wert unter „Übrig“ gefunden.';
      return;
    }

    remainingValue.textContent = formatEuro(rem.value);
    remainingValue.className = 'remaining-value' + (rem.value < 0 ? ' is-minus' : '');
    const cellInfo = rem.cellRef ? `Zelle ${rem.cellRef}` : `Zeile ${rem.row}`;
    remainingMeta.textContent = rem.hasFormula
      ? `${cellInfo} · Hinweis: Formelwert wird ggf. erst nach Öffnen in Excel aktualisiert`
      : `Aktueller Stand (${cellInfo})`;
  }

  async function refreshRemainingFromExcel(silent = false) {
    const now = new Date();
    const fallbackMonth = `${window.XlsxPatcher.GERMAN_MONTHS[now.getMonth()]} ${now.getFullYear()}`;
    remainingMonthLabel.textContent = fallbackMonth;

    if (!window.DropboxClient.isConnected() || !navigator.onLine) {
      remainingValue.textContent = '—';
      remainingValue.className = 'remaining-value is-muted';
      remainingMeta.textContent = !window.DropboxClient.isConnected()
        ? 'Mit Dropbox verbinden, um „Übrig“ anzuzeigen.'
        : 'Offline – Wert aktuell nicht abrufbar.';
      return;
    }

    refreshRemainingBtn.classList.add('spinning');
    remainingMeta.textContent = 'Lade „Übrig“ aus Excel…';

    try {
      const cfg = window.DropboxClient.loadConfig();
      const targetPath = window.DropboxClient.normalizePath(cfg.filePath);
      const { buffer } = await window.DropboxClient.downloadFile(targetPath);
      const res = await window.XlsxPatcher.readCurrentMonthRemaining(buffer, now);
      renderRemainingResult(res.monthLabel, res.remaining);
    } catch (err) {
      remainingValue.textContent = '—';
      remainingValue.className = 'remaining-value is-muted';
      remainingMeta.textContent = err && err.message ? err.message : 'Konnte „Übrig“ nicht laden.';
      if (!silent) {
        showAlert('„Übrig“ konnte nicht geladen werden', err.message);
      }
    } finally {
      refreshRemainingBtn.classList.remove('spinning');
    }
  }

  // Step 2 -> Send to Excel
  async function handleSendToExcel() {
    if (isSending) return;
    const label = labelInput.value.trim();
    if (parsedAmount === null || !label) return;

    if (!window.DropboxClient.isConnected()) {
      showAlert(
        'Nicht mit Dropbox verbunden',
        'Bitte verbinde zuerst dein Dropbox-Konto über das Zahnrad oben rechts. Deine Eingabe bleibt erhalten.'
      );
      return;
    }

    if (!navigator.onLine) {
      showAlert(
        'Keine Internetverbindung',
        'Du bist aktuell offline. Die Ausgabe wurde NICHT übertragen. Bitte verbinde dich mit dem Internet und versuche es erneut.'
      );
      return;
    }

    isSending = true;
    hideAlert();
    setStep('sending');

    try {
      const cfg = window.DropboxClient.loadConfig();
      const targetPath = window.DropboxClient.normalizePath(cfg.filePath);

      sendingStatusMsg.textContent = '1/3 · Lade aktuelle Excel aus Dropbox…';
      const { buffer, rev } = await window.DropboxClient.downloadFile(targetPath);

      sendingStatusMsg.textContent = '2/3 · Prüfe aktuellen Monat & freie Zeile…';
      const { buffer: updatedBuffer, info } = await window.XlsxPatcher.appendExpense(
        buffer,
        parsedAmount,
        label,
        new Date()
      );

      sendingStatusMsg.textContent = '3/3 · Speichere sicher zurück in Dropbox…';
      await window.DropboxClient.uploadFileWithRev(targetPath, updatedBuffer, rev);

      // Success!
      saveRecentLabel(info.label);
      sessionEntries.unshift(info);
      renderSessionLog();

      doneAmount.textContent = formatEuro(info.amount);
      doneLabel.textContent = info.label;
      doneCells.textContent = `${info.monthLabel} · ${info.kostenRef} / ${info.bezRef}`;
      if (info.remaining) {
        renderRemainingResult(info.monthLabel, info.remaining);
      }

      setStep('success');
    } catch (err) {
      // Keep user's input intact and return to Step 2 with clear error message!
      setStep(2);
      showAlert(
        'Übertragung fehlgeschlagen – nicht gespeichert!',
        err && err.message ? err.message : 'Unbekannter Fehler beim Übertragen an Excel.'
      );
    } finally {
      isSending = false;
      validateLabel();
    }
  }

  function resetForNextEntry() {
    hideAlert();
    amountInput.value = '';
    labelInput.value = '';
    parsedAmount = null;
    setMinusMode(false);
    validateAmount();
    validateLabel();
    setStep(1);
  }

  // Settings modal handlers
  function openSettings() {
    const cfg = window.DropboxClient.loadConfig();
    cfgAppKey.value = cfg.appKey || '';
    cfgFilePath.value = cfg.filePath || '/0. Matrix 4.5_TEST.xlsx';
    cfgRedirectUri.value = window.DropboxClient.getRedirectUri();
    disconnectBtn.style.display = window.DropboxClient.isConnected() ? 'block' : 'none';
    settingsModal.classList.add('open');
  }

  function closeSettings() {
    settingsModal.classList.remove('open');
  }

  // Event listeners
  btnSignPlus.addEventListener('click', () => setMinusMode(false));
  btnSignMinus.addEventListener('click', () => setMinusMode(true));

  amountInput.addEventListener('input', validateAmount);
  amountInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !toStep2Btn.disabled) {
      e.preventDefault();
      goToStep2();
    }
  });

  toStep2Btn.addEventListener('click', goToStep2);

  backToStep1Btn.addEventListener('click', () => {
    hideAlert();
    setStep(1);
  });

  labelInput.addEventListener('input', validateLabel);
  labelInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && !sendToExcelBtn.disabled) {
      e.preventDefault();
      handleSendToExcel();
    }
  });

  sendToExcelBtn.addEventListener('click', handleSendToExcel);
  nextEntryBtn.addEventListener('click', resetForNextEntry);
  refreshRemainingBtn.addEventListener('click', () => refreshRemainingFromExcel(false));

  openSettingsBtn.addEventListener('click', openSettings);
  closeSettingsBtn.addEventListener('click', closeSettings);
  settingsModal.addEventListener('click', (e) => {
    if (e.target === settingsModal) closeSettings();
  });

  copyRedirectBtn.addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(cfgRedirectUri.value);
      copyRedirectBtn.textContent = 'Kopiert!';
      setTimeout(() => (copyRedirectBtn.textContent = 'Kopieren'), 1500);
    } catch {
      cfgRedirectUri.select();
      document.execCommand('copy');
      copyRedirectBtn.textContent = 'Kopiert!';
      setTimeout(() => (copyRedirectBtn.textContent = 'Kopieren'), 1500);
    }
  });

  saveOnlyBtn.addEventListener('click', () => {
    window.DropboxClient.saveConfig({
      appKey: cfgAppKey.value.trim(),
      filePath: window.DropboxClient.normalizePath(cfgFilePath.value)
    });
    updateConnectionUI();
    closeSettings();
  });

  saveAndConnectBtn.addEventListener('click', async () => {
    const key = cfgAppKey.value.trim();
    const path = window.DropboxClient.normalizePath(cfgFilePath.value);
    window.DropboxClient.saveConfig({ appKey: key, filePath: path });
    try {
      await window.DropboxClient.startOAuthLogin(key);
    } catch (err) {
      closeSettings();
      showAlert('Verbindung nicht möglich', err.message);
    }
  });

  disconnectBtn.addEventListener('click', () => {
    window.DropboxClient.clearAuth();
    updateConnectionUI();
    closeSettings();
  });

  // Init
  async function init() {
    updateMonthDisplay();
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('./sw.js').catch(() => {});
    }

    try {
      const res = await window.DropboxClient.handleOAuthCallbackIfPresent();
      if (res.handled) {
        hideAlert();
      }
    } catch (err) {
      showAlert('Dropbox-Anmeldung fehlgeschlagen', err.message);
    }

    updateConnectionUI();
    renderRecentChips();
    refreshRemainingFromExcel(true);
    setStep(1);
  }

  init();
})();
