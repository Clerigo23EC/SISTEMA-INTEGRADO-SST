/**
 * SONGA SST - Microsoft 365 / OneDrive / SharePoint Bridge (MSAL.js v2 + Graph API)
 * Corre en el contenedor PWA (GitHub Pages) fuera del iframe de Google Apps Script
 * para habilitar Login Corporativo @songa.com, explorador OneDrive/SharePoint,
 * carga de evidencias (>4MB con Upload Session) y sincronizacion/respaldos Excel.
 */
(function () {
  'use strict';

  const MS_CONFIG = {
    clientId: '9391bc5e-2f27-4719-b23b-4ed6caa0c135',
    tenantId: '66da7f0b-de58-4409-a835-d65095166ae0',
    redirectUri: 'https://clerigo23ec.github.io/SISTEMA-INTEGRADO-SST/',
    allowedDomain: 'songa.com',
    defaultRootFolder: 'SONGA_SST_REPOSITORIO',
    defaultSubfolders: [
      '01_EVIDENCIAS_SST',
      '02_NORMATIVAS_SST',
      '03_CONTRATISTAS_DOCUMENTOS',
      '04_RESPALDOS_EXCEL',
      '05_MATRICES_IPER_Y_REPORTES'
    ],
    scopesPrimary: ['User.Read', 'Files.ReadWrite', 'Sites.Read.All'],
    scopesFallback: ['User.Read', 'Files.ReadWrite']
  };

  const CHANNEL = 'SONGA_MS_BRIDGE';
  const GAS_ORIGIN_REGEX = /^https:\/\/([a-z0-9-]+\.)?(googleusercontent\.com|script\.google\.com)$/i;
  const SIMPLE_UPLOAD_LIMIT = 3.8 * 1024 * 1024; // 3.8 MB (< 4 MB limite Graph simple PUT)
  const CHUNK_SIZE = 320 * 1024 * 10; // 3.2 MB (multiplo exacto de 320 KiB requerido por Graph)

  let msalInstance = null;
  let msalInitError = null;
  let activeScopes = MS_CONFIG.scopesPrimary.slice();
  let redirectLoginCompleted = false;
  let redirectAuthResult = null;

  function isStandaloneIOS() {
    const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent);
    const isStandalone = window.matchMedia('(display-mode: standalone)').matches || window.navigator.standalone === true;
    return isIOS && isStandalone;
  }

  function getMsalConfig() {
    const effectiveRedirect = window.location.origin.includes('github.io')
      ? MS_CONFIG.redirectUri
      : (window.location.origin + window.location.pathname);

    return {
      auth: {
        clientId: MS_CONFIG.clientId,
        authority: 'https://login.microsoftonline.com/' + MS_CONFIG.tenantId,
        redirectUri: effectiveRedirect,
        navigateToLoginRequestUrl: false
      },
      cache: {
        cacheLocation: 'localStorage',
        storeAuthStateInCookie: true
      }
    };
  }

  async function initMsal() {
    if (msalInstance) return msalInstance;
    if (typeof window.msal === 'undefined' || !window.msal.PublicClientApplication) {
      throw new Error('La librería Microsoft MSAL no pudo cargarse. Verifica tu conexión a internet.');
    }

    msalInstance = new window.msal.PublicClientApplication(getMsalConfig());

    try {
      const response = await msalInstance.handleRedirectPromise();
      if (response && response.account) {
        msalInstance.setActiveAccount(response.account);
        redirectLoginCompleted = true;
        redirectAuthResult = response;
        try {
          sessionStorage.setItem('songa_ms_redirect_pending', '1');
        } catch (e) {}
      } else {
        const accounts = msalInstance.getAllAccounts();
        if (accounts && accounts.length > 0 && !msalInstance.getActiveAccount()) {
          msalInstance.setActiveAccount(accounts[0]);
        }
      }
    } catch (err) {
      console.warn('[SONGA MS Bridge] Error en handleRedirectPromise:', err);
      msalInitError = err && err.message ? err.message : String(err);
    }

    return msalInstance;
  }

  function getActiveAccount() {
    if (!msalInstance) return null;
    let acc = msalInstance.getActiveAccount();
    if (!acc) {
      const all = msalInstance.getAllAccounts();
      if (all && all.length > 0) {
        acc = all[0];
        msalInstance.setActiveAccount(acc);
      }
    }
    return acc || null;
  }

  function formatAccountSummary(account) {
    if (!account) return null;
    return {
      homeAccountId: account.homeAccountId || '',
      username: account.username || '',
      name: account.name || '',
      tenantId: account.tenantId || ''
    };
  }

  async function acquireGraphToken(interactiveIfNeeded) {
    const app = await initMsal();
    const account = getActiveAccount();

    if (account) {
      try {
        const res = await app.acquireTokenSilent({
          scopes: activeScopes,
          account: account
        });
        return res;
      } catch (silentErr) {
        // Reintentar con scopes base si Sites.Read.All fallara por politica
        if (activeScopes.length > 2) {
          try {
            const resFb = await app.acquireTokenSilent({
              scopes: MS_CONFIG.scopesFallback,
              account: account
            });
            activeScopes = MS_CONFIG.scopesFallback.slice();
            return resFb;
          } catch (e2) {}
        }
        if (!interactiveIfNeeded) {
          throw silentErr;
        }
      }
    }

    if (!interactiveIfNeeded) {
      throw new Error('No hay una sesión Microsoft activa. Haz clic en "Conectar OneDrive" o inicia sesión con Microsoft.');
    }

    return await performInteractiveLogin({ preferRedirect: isStandaloneIOS() });
  }

  async function performInteractiveLogin(options) {
    const app = await initMsal();
    const opts = options || {};
    const req = {
      scopes: activeScopes,
      prompt: opts.forcePrompt ? 'select_account' : 'select_account'
    };

    if (opts.preferRedirect) {
      try {
        sessionStorage.setItem('songa_ms_redirect_mode', opts.mode || 'login');
      } catch (e) {}
      await app.loginRedirect(req);
      return { redirecting: true };
    }

    try {
      const res = await app.loginPopup(req);
      if (res && res.account) {
        app.setActiveAccount(res.account);
      }
      return res;
    } catch (popupErr) {
      const code = (popupErr && (popupErr.errorCode || popupErr.name || '')).toString();
      // Si el navegador bloquea ventanas emergentes (frecuente en móviles/PWA), usar Redirect automáticamente
      if (/popup_window_error|empty_window_error|monitor_window_timeout|interaction_in_progress/i.test(code)) {
        try {
          sessionStorage.setItem('songa_ms_redirect_mode', opts.mode || 'login');
        } catch (e) {}
        await app.loginRedirect(req);
        return { redirecting: true };
      }
      // Fallback si el tenant restringe Sites.Read.All
      if (/consent_required|AADSTS65001|invalid_scope/i.test(code + ' ' + (popupErr.message || '')) && activeScopes.length > 2) {
        activeScopes = MS_CONFIG.scopesFallback.slice();
        const resFb = await app.loginPopup({
          scopes: activeScopes,
          prompt: 'select_account'
        });
        if (resFb && resFb.account) {
          app.setActiveAccount(resFb.account);
        }
        return resFb;
      }
      throw popupErr;
    }
  }

  async function graphFetch(url, options, interactive) {
    const tokenRes = await acquireGraphToken(!!interactive);
    if (tokenRes && tokenRes.redirecting) {
      return { __redirecting: true };
    }
    const headers = Object.assign({}, (options && options.headers) || {}, {
      Authorization: 'Bearer ' + tokenRes.accessToken
    });
    const fetchOpts = Object.assign({}, options || {}, { headers: headers });
    const fullUrl = url.startsWith('https://') ? url : ('https://graph.microsoft.com/v1.0' + url);
    const resp = await fetch(fullUrl, fetchOpts);
    return resp;
  }

  async function graphJson(url, options, interactive) {
    const resp = await graphFetch(url, options, interactive);
    if (resp && resp.__redirecting) return resp;

    const text = await resp.text();
    let parsed = null;
    try {
      parsed = text ? JSON.parse(text) : {};
    } catch (e) {
      parsed = { raw: text };
    }

    if (!resp.ok) {
      const msg = (parsed && parsed.error && parsed.error.message)
        ? parsed.error.message
        : ('Error Microsoft Graph HTTP ' + resp.status);
      const err = new Error(msg);
      err.status = resp.status;
      err.code = parsed && parsed.error ? parsed.error.code : '';
      throw err;
    }
    return parsed;
  }

  function encodeGraphPath(pathStr) {
    const clean = (pathStr || '').replace(/^\/+|\/+$/g, '').trim();
    if (!clean) return '';
    return clean.split('/').filter(Boolean).map(encodeURIComponent).join('/');
  }

  function base64ToUint8Array(base64) {
    const clean = (base64 || '').includes(',') ? base64.split(',').pop() : (base64 || '');
    const binary = atob(clean);
    const len = binary.length;
    const bytes = new Uint8Array(len);
    for (let i = 0; i < len; i++) {
      bytes[i] = binary.charCodeAt(i);
    }
    return bytes;
  }

  function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    const chunkSize = 0x8000;
    let binary = '';
    for (let i = 0; i < bytes.length; i += chunkSize) {
      const sub = bytes.subarray(i, Math.min(i + chunkSize, bytes.length));
      binary += String.fromCharCode.apply(null, sub);
    }
    return btoa(binary);
  }

  function mapDriveItem(item, driveIdOverride) {
    const remote = item.remoteItem || null;
    const effective = remote || item;
    const parentRef = effective.parentReference || item.parentReference || {};
    return {
      id: effective.id || item.id,
      driveId: driveIdOverride || parentRef.driveId || '',
      name: item.name || effective.name || '',
      isFolder: !!(effective.folder || item.folder),
      childCount: (effective.folder && effective.folder.childCount) || (item.folder && item.folder.childCount) || 0,
      size: effective.size || item.size || 0,
      mimeType: (effective.file && effective.file.mimeType) || (item.file && item.file.mimeType) || '',
      webUrl: effective.webUrl || item.webUrl || '',
      lastModifiedDateTime: effective.lastModifiedDateTime || item.lastModifiedDateTime || '',
      lastModifiedBy: (effective.lastModifiedBy && effective.lastModifiedBy.user && effective.lastModifiedBy.user.displayName)
        || (item.lastModifiedBy && item.lastModifiedBy.user && item.lastModifiedBy.user.displayName)
        || '',
      parentPath: parentRef.path || '',
      isSharedRemote: !!remote
    };
  }

  async function ensureSingleFolder(parentPath, folderName) {
    const encodedParent = encodeGraphPath(parentPath);
    const endpoint = encodedParent
      ? ('/me/drive/root:/' + encodedParent + ':/children')
      : '/me/drive/root/children';

    try {
      return await graphJson(endpoint, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          name: folderName,
          folder: {},
          '@microsoft.graph.conflictBehavior': 'fail'
        })
      }, false);
    } catch (err) {
      if (err.status === 409 || /nameAlreadyExists/i.test(err.code || err.message || '')) {
        const fullPath = encodedParent ? (encodedParent + '/' + encodeURIComponent(folderName)) : encodeURIComponent(folderName);
        return await graphJson('/me/drive/root:/' + fullPath, { method: 'GET' }, false);
      }
      throw err;
    }
  }

  async function ensureFolderPath(fullPath) {
    const parts = (fullPath || '').replace(/^\/+|\/+$/g, '').split('/').filter(Boolean);
    let current = '';
    let lastItem = null;
    for (let i = 0; i < parts.length; i++) {
      lastItem = await ensureSingleFolder(current, parts[i]);
      current = current ? (current + '/' + parts[i]) : parts[i];
    }
    return lastItem;
  }

  async function handleCommand(action, payload) {
    const p = payload || {};

    switch (action) {
      case 'MS_PING':
      case 'MS_GET_STATUS': {
        await initMsal();
        const account = getActiveAccount();
        let redirectPending = false;
        let redirectMode = '';
        try {
          redirectPending = sessionStorage.getItem('songa_ms_redirect_pending') === '1' || redirectLoginCompleted;
          redirectMode = sessionStorage.getItem('songa_ms_redirect_mode') || '';
        } catch (e) {}

        let accessToken = '';
        if (account && (p.includeToken || redirectPending)) {
          try {
            const tokRes = redirectAuthResult && redirectAuthResult.accessToken
              ? redirectAuthResult
              : await acquireGraphToken(false);
            accessToken = tokRes && tokRes.accessToken ? tokRes.accessToken : '';
          } catch (e) {}
        }

        if (redirectPending && p.consumeRedirect) {
          redirectLoginCompleted = false;
          redirectAuthResult = null;
          try {
            sessionStorage.removeItem('songa_ms_redirect_pending');
            sessionStorage.removeItem('songa_ms_redirect_mode');
          } catch (e) {}
        }

        return {
          bridgeReady: true,
          connected: !!account,
          account: formatAccountSummary(account),
          accessToken: accessToken,
          redirectPending: redirectPending,
          redirectMode: redirectMode,
          scopes: activeScopes,
          defaultRootFolder: MS_CONFIG.defaultRootFolder,
          initError: msalInitError || ''
        };
      }

      case 'MS_LOGIN': {
        const res = await performInteractiveLogin({
          forcePrompt: !!p.forcePrompt,
          preferRedirect: !!p.preferRedirect || isStandaloneIOS(),
          mode: p.mode || 'login'
        });
        if (res && res.redirecting) {
          return { redirecting: true };
        }
        let tokenRes = res;
        if (!tokenRes || !tokenRes.accessToken) {
          tokenRes = await acquireGraphToken(false);
        }
        const profile = await graphJson('/me?$select=id,displayName,mail,userPrincipalName,jobTitle,department', { method: 'GET' }, false);
        const email = (profile.mail || profile.userPrincipalName || '').toLowerCase();
        if (MS_CONFIG.allowedDomain && !email.endsWith('@' + MS_CONFIG.allowedDomain)) {
          throw new Error('Solo se permiten cuentas corporativas @' + MS_CONFIG.allowedDomain + '. Cuenta detectada: ' + email);
        }
        return {
          connected: true,
          accessToken: tokenRes.accessToken,
          account: formatAccountSummary(getActiveAccount()),
          profile: profile
        };
      }

      case 'MS_LOGOUT': {
        const app = await initMsal();
        const account = getActiveAccount();
        redirectLoginCompleted = false;
        redirectAuthResult = null;
        try {
          sessionStorage.removeItem('songa_ms_redirect_pending');
          sessionStorage.removeItem('songa_ms_redirect_mode');
        } catch (e) {}
        if (account) {
          // Limpiar cache local sin forzar cierre de sesión global de Office365 del usuario salvo que lo pida
          if (p.globalSignOut) {
            await app.logoutPopup({ account: account });
          } else {
            try {
              Object.keys(localStorage).forEach((k) => {
                if (k.includes(MS_CONFIG.clientId) || k.startsWith('msal.')) {
                  localStorage.removeItem(k);
                }
              });
              app.setActiveAccount(null);
            } catch (e) {}
          }
        }
        return { disconnected: true };
      }

      case 'MS_GET_TOKEN': {
        const tokRes = await acquireGraphToken(!!p.interactive);
        if (tokRes && tokRes.redirecting) return { redirecting: true };
        return {
          accessToken: tokRes.accessToken,
          expiresOn: tokRes.expiresOn ? tokRes.expiresOn.toISOString() : '',
          account: formatAccountSummary(getActiveAccount())
        };
      }

      case 'MS_ENSURE_FOLDERS': {
        const rootName = p.rootFolder || MS_CONFIG.defaultRootFolder;
        const rootItem = await ensureSingleFolder('', rootName);
        const created = [];
        for (let i = 0; i < MS_CONFIG.defaultSubfolders.length; i++) {
          const sub = MS_CONFIG.defaultSubfolders[i];
          const item = await ensureSingleFolder(rootName, sub);
          created.push({ name: sub, id: item.id, webUrl: item.webUrl || '' });
        }
        return {
          rootFolder: rootName,
          rootId: rootItem.id,
          rootWebUrl: rootItem.webUrl || '',
          subfolders: created
        };
      }

      case 'MS_LIST_FOLDER': {
        const mode = p.mode || 'onedrive';
        const top = p.top || 100;

        if (mode === 'shared') {
          const data = await graphJson('/me/drive/sharedWithMe?$top=' + top, { method: 'GET' }, false);
          const items = (data.value || []).map((it) => mapDriveItem(it));
          return { mode: 'shared', items: items };
        }

        if (mode === 'sites') {
          if (!p.siteId) {
            const q = encodeURIComponent(p.query || '*');
            const data = await graphJson('/sites?search=' + q + '&$top=50', { method: 'GET' }, false);
            const sites = (data.value || []).map((s) => ({
              id: s.id,
              name: s.displayName || s.name || s.webUrl,
              webUrl: s.webUrl || '',
              description: s.description || ''
            }));
            return { mode: 'sites', level: 'sites', sites: sites };
          }

          if (!p.driveId) {
            const data = await graphJson('/sites/' + encodeURIComponent(p.siteId) + '/drives', { method: 'GET' }, false);
            const drives = (data.value || []).map((d) => ({
              id: d.id,
              name: d.name || 'Documentos',
              webUrl: d.webUrl || '',
              driveType: d.driveType || ''
            }));
            return { mode: 'sites', level: 'drives', siteId: p.siteId, drives: drives };
          }

          const urlDrive = p.itemId
            ? ('/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.itemId) + '/children?$top=' + top)
            : ('/drives/' + encodeURIComponent(p.driveId) + '/root/children?$top=' + top);
          const data = await graphJson(urlDrive, { method: 'GET' }, false);
          const items = (data.value || []).map((it) => mapDriveItem(it, p.driveId));
          return { mode: 'sites', level: 'items', siteId: p.siteId, driveId: p.driveId, itemId: p.itemId || '', items: items };
        }

        // Modo 'onedrive' (o carpeta dentro de drive remoto compartido)
        let endpoint = '';
        if (p.driveId && p.itemId) {
          endpoint = '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.itemId) + '/children?$top=' + top;
        } else if (p.itemId) {
          endpoint = '/me/drive/items/' + encodeURIComponent(p.itemId) + '/children?$top=' + top;
        } else if (p.path) {
          const enc = encodeGraphPath(p.path);
          endpoint = enc
            ? ('/me/drive/root:/' + enc + ':/children?$top=' + top)
            : ('/me/drive/root/children?$top=' + top);
        } else {
          endpoint = '/me/drive/root/children?$top=' + top;
        }

        try {
          const data = await graphJson(endpoint, { method: 'GET' }, false);
          const items = (data.value || []).map((it) => mapDriveItem(it, p.driveId || ''));
          return { mode: 'onedrive', path: p.path || '', itemId: p.itemId || '', driveId: p.driveId || '', items: items };
        } catch (err) {
          if (err.status === 404 && p.autoCreateIfMissing && p.path) {
            await ensureFolderPath(p.path);
            const data2 = await graphJson(endpoint, { method: 'GET' }, false);
            const items2 = (data2.value || []).map((it) => mapDriveItem(it, p.driveId || ''));
            return { mode: 'onedrive', path: p.path || '', items: items2, createdNow: true };
          }
          throw err;
        }
      }

      case 'MS_SEARCH_FILES': {
        const q = (p.query || '').trim().replace(/'/g, "''");
        if (!q) return { items: [] };
        const endpoint = p.driveId
          ? ('/drives/' + encodeURIComponent(p.driveId) + "/root/search(q='" + encodeURIComponent(q) + "')?$top=50")
          : ("/me/drive/root/search(q='" + encodeURIComponent(q) + "')?$top=50");
        const data = await graphJson(endpoint, { method: 'GET' }, false);
        const items = (data.value || []).map((it) => mapDriveItem(it, p.driveId || ''));
        return { query: p.query, items: items };
      }

      case 'MS_CREATE_FOLDER': {
        const name = (p.folderName || '').trim().replace(/[<>:"/\\|?*]/g, '_');
        if (!name) throw new Error('Nombre de carpeta inválido.');
        let endpoint = '';
        if (p.driveId && p.parentItemId) {
          endpoint = '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.parentItemId) + '/children';
        } else if (p.parentItemId) {
          endpoint = '/me/drive/items/' + encodeURIComponent(p.parentItemId) + '/children';
        } else if (p.parentPath) {
          await ensureFolderPath(p.parentPath);
          endpoint = '/me/drive/root:/' + encodeGraphPath(p.parentPath) + ':/children';
        } else {
          endpoint = '/me/drive/root/children';
        }
        const created = await graphJson(endpoint, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            name: name,
            folder: {},
            '@microsoft.graph.conflictBehavior': 'rename'
          })
        }, false);
        return { item: mapDriveItem(created, p.driveId || '') };
      }

      case 'MS_UPLOAD_FILE': {
        const rawName = (p.fileName || 'archivo_sst').trim();
        const safeName = rawName.replace(/[<>:"/\\|?*]/g, '_');
        const bytes = base64ToUint8Array(p.base64 || '');
        if (!bytes || bytes.length === 0) {
          throw new Error('El archivo está vacío.');
        }

        const folderPath = (p.folderPath || '').replace(/^\/+|\/+$/g, '');
        if (folderPath && !p.driveId && !p.parentItemId) {
          await ensureFolderPath(folderPath);
        }

        const conflict = p.conflictBehavior || 'rename';
        let simpleUrl = '';
        let sessionUrl = '';

        if (p.driveId && p.parentItemId) {
          simpleUrl = '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.parentItemId) + ':/' + encodeURIComponent(safeName) + ':/content';
          sessionUrl = '/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.parentItemId) + ':/' + encodeURIComponent(safeName) + ':/createUploadSession';
        } else if (p.parentItemId) {
          simpleUrl = '/me/drive/items/' + encodeURIComponent(p.parentItemId) + ':/' + encodeURIComponent(safeName) + ':/content';
          sessionUrl = '/me/drive/items/' + encodeURIComponent(p.parentItemId) + ':/' + encodeURIComponent(safeName) + ':/createUploadSession';
        } else {
          const fullRel = folderPath ? (folderPath + '/' + safeName) : safeName;
          const encFull = encodeGraphPath(fullRel);
          simpleUrl = '/me/drive/root:/' + encFull + ':/content';
          sessionUrl = '/me/drive/root:/' + encFull + ':/createUploadSession';
        }

        // Subida directa para archivos <= 3.8 MB
        if (bytes.length <= SIMPLE_UPLOAD_LIMIT) {
          const uploaded = await graphJson(simpleUrl + '?@microsoft.graph.conflictBehavior=' + encodeURIComponent(conflict), {
            method: 'PUT',
            headers: { 'Content-Type': p.mimeType || 'application/octet-stream' },
            body: bytes
          }, false);
          return { item: mapDriveItem(uploaded, p.driveId || ''), chunked: false };
        }

        // Subida por fragmentos (Upload Session) para archivos grandes (> 3.8 MB)
        const session = await graphJson(sessionUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            item: {
              '@microsoft.graph.conflictBehavior': conflict,
              name: safeName
            }
          })
        }, false);

        if (!session || !session.uploadUrl) {
          throw new Error('No se pudo iniciar la sesión de carga en OneDrive.');
        }

        let start = 0;
        let finalItem = null;
        while (start < bytes.length) {
          const end = Math.min(start + CHUNK_SIZE, bytes.length);
          const chunk = bytes.subarray(start, end);
          const chunkResp = await fetch(session.uploadUrl, {
            method: 'PUT',
            headers: {
              'Content-Length': String(chunk.length),
              'Content-Range': 'bytes ' + start + '-' + (end - 1) + '/' + bytes.length
            },
            body: chunk
          });
          if (!chunkResp.ok && chunkResp.status !== 202) {
            const errTxt = await chunkResp.text();
            throw new Error('Error subiendo fragmento (' + chunkResp.status + '): ' + errTxt.slice(0, 200));
          }
          if (chunkResp.status === 200 || chunkResp.status === 201) {
            finalItem = await chunkResp.json();
          }
          start = end;
        }

        if (!finalItem) {
          throw new Error('La carga finalizó sin confirmación del archivo en OneDrive.');
        }
        return { item: mapDriveItem(finalItem, p.driveId || ''), chunked: true };
      }

      case 'MS_DOWNLOAD_FILE_BASE64': {
        if (!p.itemId) throw new Error('Falta itemId para descargar.');
        const baseEndpoint = p.driveId
          ? ('/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.itemId))
          : ('/me/drive/items/' + encodeURIComponent(p.itemId));

        const meta = await graphJson(baseEndpoint, { method: 'GET' }, false);
        const maxBytes = p.maxBytes || (25 * 1024 * 1024);
        if (meta.size && meta.size > maxBytes) {
          throw new Error('El archivo excede el límite permitido para descarga directa (' + Math.round(maxBytes / 1048576) + ' MB).');
        }

        const resp = await graphFetch(baseEndpoint + '/content', { method: 'GET' }, false);
        if (!resp.ok) {
          throw new Error('No se pudo descargar el archivo desde OneDrive (HTTP ' + resp.status + ').');
        }
        const buf = await resp.arrayBuffer();
        return {
          name: meta.name || 'archivo',
          size: buf.byteLength,
          mimeType: (meta.file && meta.file.mimeType) || resp.headers.get('content-type') || 'application/octet-stream',
          webUrl: meta.webUrl || '',
          base64: arrayBufferToBase64(buf)
        };
      }

      case 'MS_CREATE_ORG_LINK': {
        if (!p.itemId) throw new Error('Falta itemId.');
        const baseEndpoint = p.driveId
          ? ('/drives/' + encodeURIComponent(p.driveId) + '/items/' + encodeURIComponent(p.itemId))
          : ('/me/drive/items/' + encodeURIComponent(p.itemId));
        try {
          const linkRes = await graphJson(baseEndpoint + '/createLink', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ type: 'view', scope: 'organization' })
          }, false);
          return { webUrl: (linkRes.link && linkRes.link.webUrl) || '' };
        } catch (err) {
          const meta = await graphJson(baseEndpoint, { method: 'GET' }, false);
          return { webUrl: meta.webUrl || '', fallback: true };
        }
      }

      default:
        throw new Error('Acción no reconocida en el puente Microsoft: ' + action);
    }
  }

  window.addEventListener('message', async function (event) {
    if (!event || !event.data || event.data.channel !== CHANNEL) return;
    if (event.data.type !== 'REQUEST') return;
    if (!GAS_ORIGIN_REGEX.test(event.origin || '')) {
      console.warn('[SONGA MS Bridge] Origen no autorizado bloqueado:', event.origin);
      return;
    }

    const reqId = event.data.reqId;
    const action = event.data.action;
    const payload = event.data.payload;

    try {
      const data = await handleCommand(action, payload);
      event.source.postMessage({
        channel: CHANNEL,
        type: 'RESPONSE',
        reqId: reqId,
        ok: true,
        data: data
      }, event.origin);
    } catch (err) {
      event.source.postMessage({
        channel: CHANNEL,
        type: 'RESPONSE',
        reqId: reqId,
        ok: false,
        error: err && err.message ? err.message : String(err)
      }, event.origin);
    }
  });

  // Inicializar MSAL tan pronto cargue la página para capturar retornos de Redirect
  window.addEventListener('load', function () {
    initMsal().catch(function (err) {
      console.warn('[SONGA MS Bridge] Inicio diferido:', err && err.message);
    });
  });

  window.SONGA_MS_BRIDGE_CONFIG = MS_CONFIG;
})();
