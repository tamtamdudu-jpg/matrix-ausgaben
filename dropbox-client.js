/**
 * Direct Browser-to-Dropbox API Client (OAuth 2.0 PKCE, no backend server)
 * - Works with free Dropbox accounts
 * - Uses offline refresh tokens (login once, stay signed in)
 * - Uses optimistic locking (rev) so concurrent edits are never overwritten
 */
window.DropboxClient = (function () {
  const STORAGE_KEY = 'matrix_ausgaben_dbx_v1';
  const PKCE_VERIFIER_KEY = 'matrix_ausgaben_pkce_verifier';
  const PKCE_STATE_KEY = 'matrix_ausgaben_pkce_state';

  const DEFAULT_CONFIG = {
    appKey: '',
    filePath: '/0. Matrix 4.5_TEST.xlsx',
    accessToken: '',
    refreshToken: '',
    expiresAt: 0
  };

  function loadConfig() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return { ...DEFAULT_CONFIG };
      return { ...DEFAULT_CONFIG, ...JSON.parse(raw) };
    } catch {
      return { ...DEFAULT_CONFIG };
    }
  }

  function saveConfig(partial) {
    const current = loadConfig();
    const next = { ...current, ...partial };
    localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    return next;
  }

  function clearAuth() {
    saveConfig({ accessToken: '', refreshToken: '', expiresAt: 0 });
  }

  function getRedirectUri() {
    // Canonical clean URL without query params or hash
    const url = new URL(window.location.href);
    url.search = '';
    url.hash = '';
    url.pathname = url.pathname.replace(/\/index\.html$/i, '/');
    return url.toString();
  }

  function normalizePath(path) {
    let p = String(path || '').trim();
    if (!p) return '/0. Matrix 4.5.xlsx';
    if (!p.startsWith('/')) p = '/' + p;
    if (!p.toLowerCase().endsWith('.xlsx')) p += '.xlsx';
    return p;
  }

  // Dropbox requires HTTP header JSON to be ASCII-only (\uXXXX escaped)
  function dropboxHeaderJson(obj) {
    return JSON.stringify(obj).replace(/[\u007f-\uffff]/g, (c) =>
      '\\u' + ('0000' + c.charCodeAt(0).toString(16)).slice(-4)
    );
  }

  function base64UrlEncode(bytes) {
    let bin = '';
    for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
    return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }

  function randomString(len) {
    const arr = new Uint8Array(len);
    crypto.getRandomValues(arr);
    return base64UrlEncode(arr);
  }

  async function sha256Base64Url(str) {
    const data = new TextEncoder().encode(str);
    const hash = await crypto.subtle.digest('SHA-256', data);
    return base64UrlEncode(new Uint8Array(hash));
  }

  async function startOAuthLogin(appKey) {
    const cleanKey = String(appKey || '').trim();
    if (!cleanKey) {
      throw new Error('Bitte trage zuerst deinen Dropbox App Key ein.');
    }
    saveConfig({ appKey: cleanKey });

    const verifier = randomString(48);
    const challenge = await sha256Base64Url(verifier);
    const state = randomString(24);

    // Use localStorage (not sessionStorage) so Android PWA <-> Chrome Custom Tab shares it reliably
    localStorage.setItem(PKCE_VERIFIER_KEY, verifier);
    localStorage.setItem(PKCE_STATE_KEY, state);

    const params = new URLSearchParams({
      client_id: cleanKey,
      response_type: 'code',
      token_access_type: 'offline',
      code_challenge: challenge,
      code_challenge_method: 'S256',
      redirect_uri: getRedirectUri(),
      state: state
    });

    window.location.href = `https://www.dropbox.com/oauth2/authorize?${params.toString()}`;
  }

  async function handleOAuthCallbackIfPresent() {
    const params = new URLSearchParams(window.location.search);
    const error = params.get('error');
    const errorDesc = params.get('error_description');
    const code = params.get('code');
    const state = params.get('state');

    if (!code && !error) return { handled: false };

    // Clean URL immediately so reloads don't reuse an expired code
    window.history.replaceState({}, document.title, getRedirectUri());

    if (error) {
      throw new Error(`Dropbox-Anmeldung abgebrochen oder fehlgeschlagen: ${errorDesc || error}`);
    }

    const expectedState = localStorage.getItem(PKCE_STATE_KEY);
    const verifier = localStorage.getItem(PKCE_VERIFIER_KEY);
    localStorage.removeItem(PKCE_STATE_KEY);
    localStorage.removeItem(PKCE_VERIFIER_KEY);

    if (!verifier || !expectedState || state !== expectedState) {
      throw new Error('Sicherheitsprüfung (OAuth State) fehlgeschlagen. Bitte starte die Dropbox-Verbindung erneut.');
    }

    const cfg = loadConfig();
    if (!cfg.appKey) {
      throw new Error('Dropbox App Key fehlt. Bitte in den Einstellungen eintragen.');
    }

    const body = new URLSearchParams({
      code,
      grant_type: 'authorization_code',
      client_id: cfg.appKey,
      code_verifier: verifier,
      redirect_uri: getRedirectUri()
    });

    const res = await fetch('https://api.dropboxapi.com/oauth2/token', {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body
    });

    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.access_token) {
      throw new Error(`Token-Abruf fehlgeschlagen: ${data.error_description || data.error || res.status}`);
    }

    const expiresInMs = (data.expires_in || 14400) * 1000;
    saveConfig({
      accessToken: data.access_token,
      refreshToken: data.refresh_token || cfg.refreshToken,
      expiresAt: Date.now() + expiresInMs - 60000
    });

    return { handled: true };
  }

  async function ensureValidAccessToken() {
    const cfg = loadConfig();
    if (!cfg.appKey) {
      throw new Error('Dropbox ist noch nicht eingerichtet. Tippe oben rechts auf das Zahnrad.');
    }
    if (!cfg.refreshToken && !cfg.accessToken) {
      throw new Error('Nicht mit Dropbox verbunden. Tippe oben rechts auf das Zahnrad und verbinde dein Konto.');
    }

    if (cfg.accessToken && Date.now() < cfg.expiresAt) {
      return cfg.accessToken;
    }

    if (!cfg.refreshToken) {
      clearAuth();
      throw new Error('Deine Dropbox-Sitzung ist abgelaufen. Bitte verbinde dich in den Einstellungen neu.');
    }

    const body = new URLSearchParams({
      grant_type: 'refresh_token',
      refresh_token: cfg.refreshToken,
      client_id: cfg.appKey
    });

    let res;
    try {
      res = await fetch('https://api.dropboxapi.com/oauth2/token', {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body
      });
    } catch {
      throw new Error('Keine Internetverbindung zu Dropbox. Bitte prüfe dein Netz und versuche es erneut.');
    }

    const data = await res.json().catch(() => ({}));
    if (!res.ok || !data.access_token) {
      if (res.status === 400 || res.status === 401) {
        clearAuth();
        throw new Error('Dropbox-Verbindung abgelaufen oder widerrufen. Bitte in den Einstellungen neu verbinden.');
      }
      throw new Error(`Dropbox-Anmeldung konnte nicht erneuert werden (${data.error_description || res.status}).`);
    }

    const expiresInMs = (data.expires_in || 14400) * 1000;
    saveConfig({
      accessToken: data.access_token,
      expiresAt: Date.now() + expiresInMs - 60000
    });
    return data.access_token;
  }

  async function downloadFile(path) {
    const token = await ensureValidAccessToken();
    const normPath = normalizePath(path);

    let res;
    try {
      res = await fetch('https://content.dropboxapi.com/2/files/download', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Dropbox-API-Arg': dropboxHeaderJson({ path: normPath })
        }
      });
    } catch {
      throw new Error('Netzwerkfehler beim Laden der Excel-Datei aus Dropbox. Bitte Internetverbindung prüfen.');
    }

    if (!res.ok) {
      const errText = await res.text().catch(() => '');
      if (res.status === 409 && errText.includes('not_found')) {
        throw new Error(`Die Datei „${normPath}“ wurde in deiner Dropbox nicht gefunden. Prüfe den Dateinamen in den Einstellungen.`);
      }
      if (res.status === 401) {
        clearAuth();
        throw new Error('Dropbox-Zugriff abgelaufen. Bitte in den Einstellungen neu verbinden.');
      }
      if (res.status === 403 || errText.includes('missing_scope')) {
        throw new Error('Fehlende Dropbox-Berechtigung: Bitte prüfe in der Dropbox App Console, ob files.content.read und files.content.write aktiviert sind.');
      }
      throw new Error(`Fehler beim Laden aus Dropbox (Status ${res.status}): ${errText.slice(0, 160)}`);
    }

    const metaHeader = res.headers.get('dropbox-api-result');
    let meta = {};
    try {
      meta = JSON.parse(metaHeader || '{}');
    } catch {
      meta = {};
    }

    if (!meta.rev) {
      throw new Error('Dropbox hat keine Versionsnummer (rev) geliefert. Abbruch aus Sicherheitsgründen.');
    }

    const buffer = await res.arrayBuffer();
    return { buffer, rev: meta.rev, meta };
  }

  async function uploadFileWithRev(path, arrayBuffer, expectedRev) {
    const token = await ensureValidAccessToken();
    const normPath = normalizePath(path);

    const apiArg = {
      path: normPath,
      mode: { '.tag': 'update', update: expectedRev },
      autorename: false,
      mute: false
    };

    let res;
    try {
      res = await fetch('https://content.dropboxapi.com/2/files/upload', {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/octet-stream',
          'Dropbox-API-Arg': dropboxHeaderJson(apiArg)
        },
        body: arrayBuffer
      });
    } catch {
      throw new Error('Netzwerkfehler beim Hochladen nach Dropbox. Die Ausgabe wurde NICHT gespeichert – bitte erneut versuchen.');
    }

    if (!res.ok) {
      const errText = await res.text().catch(() => '');
      if (res.status === 409 && errText.includes('conflict')) {
        throw new Error(
          'Versionskonflikt: Die Excel-Datei wurde gerade anderweitig (z. B. am PC oder in der Excel-App) geändert. Deine Eingabe bleibt stehen – tippe einfach auf „Erneut versuchen“, dann wird die neueste Version geladen.'
        );
      }
      if (res.status === 401) {
        clearAuth();
        throw new Error('Dropbox-Zugriff abgelaufen. Bitte in den Einstellungen neu verbinden.');
      }
      if (res.status === 403 || errText.includes('missing_scope')) {
        throw new Error('Fehlende Schreibberechtigung in Dropbox (files.content.write). Bitte in der Dropbox App Console prüfen.');
      }
      throw new Error(`Speichern in Dropbox fehlgeschlagen (Status ${res.status}): ${errText.slice(0, 180)}`);
    }

    return await res.json();
  }

  function isConnected() {
    const cfg = loadConfig();
    return Boolean(cfg.appKey && (cfg.refreshToken || (cfg.accessToken && Date.now() < cfg.expiresAt)));
  }

  return {
    loadConfig,
    saveConfig,
    clearAuth,
    normalizePath,
    getRedirectUri,
    startOAuthLogin,
    handleOAuthCallbackIfPresent,
    downloadFile,
    uploadFileWithRev,
    isConnected
  };
})();
