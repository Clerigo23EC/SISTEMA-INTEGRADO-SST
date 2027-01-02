/**
 * SONGA SST - Asistente de Voz Táctico (Capa PWA + Puente bidireccional Apps Script)
 * - Voz natural priorizando español ecuatoriano (es-EC) y Latinoamérica (Natural / Neural).
 * - Nombre personalizable (por defecto "Centinela") sin deletreo de siglas.
 * - Control por voz de módulos reales de SISTEMA-INTEGRADO-SST vía postMessage (SONGA_VOICE_BRIDGE).
 */
(function () {
  'use strict';

  const VOICE_CHANNEL = 'SONGA_VOICE_BRIDGE';
  const GAS_ORIGIN_REGEX = /^https:\/\/([a-z0-9-]+\.)?(googleusercontent\.com|script\.google\.com)$/i;
  const STORAGE_KEY = 'songa_sst_voice_cfg_v1';

  const SpeechRecognitionAPI = window.SpeechRecognition || window.webkitSpeechRecognition;

  // -------------------------------------------------------------------------
  // Configuración persistente por equipo
  // -------------------------------------------------------------------------
  function loadConfig() {
    const defaults = {
      name: 'Centinela',
      recLang: 'es-EC',
      voiceName: '',
      rate: 1.0,
      pitch: 1.0,
      sfx: true,
      muted: false
    };
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
      return Object.assign(defaults, saved);
    } catch (_e) {
      return defaults;
    }
  }

  function saveConfig(cfg) {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(cfg));
    } catch (_e) {}
  }

  const cfg = loadConfig();

  const state = {
    open: false,
    settingsOpen: false,
    hudMode: 'standard', // 'standard' | 'alert'
    coreState: 'standby', // 'standby' | 'wake' | 'listening' | 'processing' | 'speaking'
    sentinelActive: false,
    awaitingFollowUp: false,
    followUpTimer: null,
    speechPulse: 0,
    audioLevel: 0,
    testingMic: false,
    bridgeReady: false,
    bridgeOrigin: '',
    hallazgos: [],
    history: []
  };

  // -------------------------------------------------------------------------
  // Base rápida SST Ecuador (funciona al instante incluso sin puente Apps Script)
  // -------------------------------------------------------------------------
  const MODULOS_MAP = [
    {
      id: 'epp',
      etiqueta: 'Inventario y Entregas de EPP',
      regex: /(epp|inventario|entregas|casco|guantes|botas|proteccion personal|bodega)/
    },
    {
      id: 'acc',
      etiqueta: 'Accidentabilidad e Indicadores',
      regex: /(accidentabilidad|indicadores|estadistica|frecuencia|gravedad|accidentes|tablero|dashboard)/
    },
    {
      id: 'hallazgos_cond',
      etiqueta: 'Hallazgos y Condiciones Inseguras',
      regex: /(ver hallazgos|lista de hallazgos|condiciones inseguras|modulo de hallazgos)/
    },
    {
      id: 'norm',
      etiqueta: 'Repositorio de Normativas',
      regex: /(abre normativas|modulo de normativas|repositorio de normativas|ver normativas)/
    },
    {
      id: 'cont',
      etiqueta: 'Control de Contratistas',
      regex: /(contratista|contratistas|proveedores|terceros|subcontratista)/
    },
    {
      id: 'iper',
      etiqueta: 'Matriz de Riesgos Iper',
      regex: /(abre iper|abre la matriz|modulo iper|matriz de riesgos|ver iper)/
    },
    {
      id: 'onedrive',
      etiqueta: 'OneDrive y SharePoint Corporativo',
      regex: /(onedrive|sharepoint|archivos corporativos|respaldos|nube|repositorio microsoft)/
    },
    {
      id: 'razonador_ia',
      etiqueta: 'Razonador Inteligente SST',
      regex: /(razonador|informe ampliatorio|investigacion con ia|abrir ia)/
    },
    {
      id: 'ext',
      etiqueta: 'Módulo Externo',
      regex: /(modulo externo|externo)/
    }
  ];

  const CHECKLISTS = {
    alturas: {
      titulo: 'Trabajo en Alturas (mayor a 1.80 metros)',
      items: [
        'Permiso de trabajo en alturas aprobado en el sitio.',
        'Arnés de cuerpo completo y línea de vida con absorbedor sin daños.',
        'Punto de anclaje certificado sobre el nivel del hombro.',
        'Área inferior delimitada contra caída de objetos.',
        'Personal apto médicamente y plan de rescate listo.'
      ],
      voz: 'Para trabajo en alturas verifica permiso vigente, arnés y línea de vida en buen estado, anclaje certificado, delimitación inferior y plan de rescate.'
    },
    confinados: {
      titulo: 'Espacios Confinados',
      items: [
        'Medición de atmósfera previa y continua: oxígeno entre 19.5 y 23.5 por ciento.',
        'Ventilación forzada y bloqueo de líneas de entrada.',
        'Vigía permanente en el exterior con comunicación directa.',
        'Trípode y equipo de rescate disponibles en boca de acceso.'
      ],
      voz: 'Espacio confinado es tarea crítica. Antes de entrar exige medición de oxígeno entre 19.5 y 23.5 por ciento, ventilación forzada, bloqueo de líneas, vigía exterior y equipo de rescate.'
    },
    caliente: {
      titulo: 'Trabajo en Caliente',
      items: [
        'Retirar o proteger combustibles en un radio de 11 metros.',
        'Extintor vigente y presurizado a menos de 5 metros.',
        'Careta, guantes de cuero, mandil y polainas completos.',
        'Vigilancia posterior contra incendios durante al menos 30 minutos.'
      ],
      voz: 'En trabajo en caliente retira combustibles a 11 metros, ubica un extintor vigente cerca, exige careta y protección de cuero, y mantén vigilancia al finalizar.'
    },
    electrico: {
      titulo: 'Riesgo Eléctrico y Bloqueo',
      items: [
        'Corte visible de todas las fuentes de energía.',
        'Bloqueo con candado personal y tarjeta de identificación.',
        'Verificación de ausencia de tensión con equipo calibrado.',
        'Puesta a tierra y señalización con protección dieléctrica.'
      ],
      voz: 'Aplica las cinco reglas de oro: corte visible, bloqueo con candado y tarjeta personal, verificación de ausencia de tensión, puesta a tierra y señalización con equipo dieléctrico.'
    },
    contratistas: {
      titulo: 'Requisitos de Ingreso de Contratistas',
      items: [
        'Planilla del IESS al día de todo el personal.',
        'Inducción de seguridad vigente y matriz de riesgos de la tarea.',
        'Certificados de competencia para trabajos de alto riesgo.',
        'Dotación completa de equipos de protección personal y permiso diario.'
      ],
      voz: 'Antes de autorizar el ingreso de contratistas valida planilla del IESS al día, inducción de planta vigente, matriz de riesgos específica, certificaciones y equipos de protección completos.'
    }
  };

  // -------------------------------------------------------------------------
  // Utilidades de texto y normalización para voz natural ecuatoriana
  // -------------------------------------------------------------------------
  function normalizeText(str) {
    return String(str || '')
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .trim();
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  /**
   * Limpia siglas y símbolos para que la síntesis de voz suene fluida,
   * profesional y nunca deletree el nombre ni acrónimos con puntos.
   */
  function prepararTextoVoz(texto) {
    return String(texto || '')
      .replace(/[*#_`~]/g, '')
      .replace(/\bJ\.A\.R\.V\.I\.S\.?/gi, cfg.name || 'Centinela')
      .replace(/\bD\.E\.?\s*255\b/gi, 'Decreto Ejecutivo 255')
      .replace(/\bC\.D\.?\s*513\b/gi, 'Resolución 513 del IESS')
      .replace(/\bMDT-2024-196\b/gi, 'Acuerdo Ministerial 196 del Ministerio del Trabajo')
      .replace(/\bFSI-003\b/gi, 'formato de matriz Iper')
      .replace(/\bIPER\b/g, 'matriz Iper')
      .replace(/\bSST\b/g, 'Seguridad y Salud en el Trabajo')
      .replace(/\bEPP\b/g, 'equipos de protección personal')
      .replace(/\bLOTO\b/g, 'bloqueo y etiquetado')
      .replace(/\bACR\b/g, 'análisis de causa raíz')
      .replace(/\bO2\b/g, 'oxígeno')
      .replace(/(\d+)\s*[x×]\s*(\d+)/gi, '$1 por $2')
      .replace(/%/g, ' por ciento')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function saludoSegunHoraEcuador() {
    let hora = new Date().getHours();
    try {
      const h = new Intl.DateTimeFormat('es-EC', {
        timeZone: 'America/Guayaquil',
        hour: 'numeric',
        hour12: false
      }).format(new Date());
      hora = Number(h);
    } catch (_e) {}
    if (hora < 12) return 'Buenos días';
    if (hora < 19) return 'Buenas tardes';
    return 'Buenas noches';
  }

  // -------------------------------------------------------------------------
  // Puente bidireccional postMessage con Google Apps Script (#appFrame)
  // -------------------------------------------------------------------------
  let bridgeSeq = 0;
  const bridgePending = {};

  function getAppFrameWindow() {
    const frame = document.getElementById('appFrame');
    return frame && frame.contentWindow ? frame.contentWindow : null;
  }

  window.addEventListener('message', function (event) {
    if (!event || !event.data || event.data.channel !== VOICE_CHANNEL) return;
    if (!GAS_ORIGIN_REGEX.test(event.origin || '')) return;

    if (event.data.type === 'READY') {
      state.bridgeReady = true;
      state.bridgeOrigin = event.origin;
      updateBridgeSubtitle();
      return;
    }

    if (event.data.type === 'RESPONSE') {
      const entry = bridgePending[event.data.reqId];
      if (!entry) return;
      clearTimeout(entry.timer);
      delete bridgePending[event.data.reqId];
      if (event.data.ok) entry.resolve(event.data.data);
      else entry.reject(new Error(event.data.error || 'Error en el aplicativo SST.'));
    }
  });

  function sendToAppsScript(action, payload, timeoutMs) {
    return new Promise(function (resolve, reject) {
      const win = getAppFrameWindow();
      if (!win) {
        reject(new Error('Contenedor del aplicativo no disponible.'));
        return;
      }
      const reqId = 'sva_' + (++bridgeSeq) + '_' + Date.now();
      const timer = setTimeout(function () {
        delete bridgePending[reqId];
        reject(new Error('El módulo puente de Apps Script aún no responde.'));
      }, timeoutMs || 3500);

      bridgePending[reqId] = { resolve: resolve, reject: reject, timer: timer };
      try {
        win.postMessage({
          channel: VOICE_CHANNEL,
          type: 'COMMAND',
          reqId: reqId,
          action: action,
          payload: payload || {}
        }, state.bridgeOrigin || '*');
      } catch (err) {
        clearTimeout(timer);
        delete bridgePending[reqId];
        reject(err);
      }
    });
  }

  // Ping inicial suave para detectar si Apps Script ya tiene JS_AsistenteVoz instalado
  function probeBridge() {
    sendToAppsScript('PING', {}, 1800)
      .then(function () {
        state.bridgeReady = true;
        updateBridgeSubtitle();
      })
      .catch(function () {});
  }

  // -------------------------------------------------------------------------
  // Efectos de sonido sutiles (Web Audio API)
  // -------------------------------------------------------------------------
  let audioCtx = null;

  function ensureAudioCtx() {
    const Ctx = window.AudioContext || window.webkitAudioContext;
    if (!Ctx) return null;
    if (!audioCtx) audioCtx = new Ctx();
    if (audioCtx.state === 'suspended') audioCtx.resume().catch(function () {});
    return audioCtx;
  }

  function playTone(type) {
    if (!cfg.sfx) return;
    const ctx = ensureAudioCtx();
    if (!ctx) return;
    const now = ctx.currentTime;
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.connect(gain);
    gain.connect(ctx.destination);

    if (type === 'wake') {
      osc.type = 'sine';
      osc.frequency.setValueAtTime(540, now);
      osc.frequency.exponentialRampToValueAtTime(920, now + 0.12);
      gain.gain.setValueAtTime(0.001, now);
      gain.gain.exponentialRampToValueAtTime(0.08, now + 0.025);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.19);
      osc.start(now);
      osc.stop(now + 0.2);
    } else if (type === 'confirm') {
      osc.type = 'triangle';
      osc.frequency.setValueAtTime(680, now);
      osc.frequency.setValueAtTime(860, now + 0.07);
      gain.gain.setValueAtTime(0.06, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.16);
      osc.start(now);
      osc.stop(now + 0.17);
    } else if (type === 'alert') {
      osc.type = 'sawtooth';
      osc.frequency.setValueAtTime(420, now);
      osc.frequency.linearRampToValueAtTime(310, now + 0.2);
      gain.gain.setValueAtTime(0.055, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.24);
      osc.start(now);
      osc.stop(now + 0.25);
    }
  }

  // -------------------------------------------------------------------------
  // Construcción del DOM flotante
  // -------------------------------------------------------------------------
  const root = document.createElement('div');
  root.className = 'sva-root';
  root.innerHTML = `
    <div class="sva-fab-dock">
      <button type="button" id="svaFabPill" class="sva-fab-pill" title="Abrir panel del asistente SST">
        <span id="svaFabDot" class="sva-dot"></span>
        <span id="svaFabLabel"></span>
      </button>
      <button type="button" id="svaFabMic" class="sva-fab-mic" title="Hablar ahora (Alt+J)" aria-label="Hablar ahora">🎙</button>
      <button type="button" id="svaOrbBtn" class="sva-orb-btn" title="Abrir Asistente de Voz SST" aria-label="Abrir Asistente de Voz SST">
        <canvas id="svaOrbCanvas" width="104" height="104"></canvas>
      </button>
    </div>

    <aside id="svaDrawer" class="sva-drawer" aria-label="Asistente de Voz SST">
      <div class="sva-header">
        <div class="sva-title-wrap">
          <div class="sva-title">
            <span id="svaTitleName"></span>
            <span class="sva-tag">SST ECUADOR</span>
          </div>
          <div id="svaSubtitle" class="sva-sub">Asistente de voz integrado · Español Ecuador</div>
        </div>
        <div class="sva-head-actions">
          <button type="button" id="svaBtnMute" class="sva-icon-btn" title="Silenciar o activar voz">🔊</button>
          <button type="button" id="svaBtnSettings" class="sva-icon-btn" title="Voz, acento y nombre">⚙</button>
          <button type="button" id="svaBtnClose" class="sva-icon-btn" title="Minimizar">✕</button>
        </div>
      </div>

      <div id="svaMainView" style="display:flex;flex-direction:column;flex:1;min-height:0;">
        <div class="sva-stage">
          <div class="sva-reactor-row">
            <div id="svaReactorTap" class="sva-reactor-box" role="button" tabindex="0" title="Toca para hablar">
              <canvas id="svaMainCanvas" width="164" height="164"></canvas>
            </div>
            <div class="sva-stage-info">
              <div id="svaStateLine" class="sva-state-line">EN LÍNEA · LISTO PARA ESCUCHAR</div>
              <div id="svaTranscript" class="sva-transcript">Pulsa "Hablar" o di tu consulta SST.</div>
            </div>
          </div>

          <div class="sva-diag-row">
            <span id="svaDiagText" class="sva-diag-text">Motor de voz listo</span>
            <div id="svaMeter" class="sva-meter" hidden><div id="svaMeterFill" class="sva-meter-fill"></div></div>
            <button type="button" id="svaBtnTestMic" class="sva-icon-btn" style="padding:3px 7px;font-size:0.68rem;">🩺 Probar Mic</button>
          </div>

          <div class="sva-controls">
            <button type="button" id="svaBtnTalk" class="sva-btn primary">🎙 Hablar (Alt+J)</button>
            <button type="button" id="svaBtnSentinel" class="sva-btn">🛡 Escucha Continua</button>
            <button type="button" id="svaBtnStop" class="sva-btn" style="flex:0 0 auto;min-width:68px;">⏹ Parar</button>
          </div>
        </div>

        <div class="sva-quick-bar">
          <button type="button" class="sva-chip" data-sva-cmd="Abre contratistas">Contratistas</button>
          <button type="button" class="sva-chip" data-sva-cmd="Abre matriz IPER">IPER</button>
          <button type="button" class="sva-chip" data-sva-cmd="Abre normativas">Normativas</button>
          <button type="button" class="sva-chip" data-sva-cmd="Abre inventario EPP">EPP</button>
          <button type="button" class="sva-chip" data-sva-cmd="Abre accidentabilidad">Accidentabilidad</button>
          <button type="button" class="sva-chip" data-sva-cmd="Abre OneDrive">OneDrive</button>
          <button type="button" class="sva-chip" data-sva-cmd="Evalúa riesgo probabilidad 4 severidad 5">Calc. IPER</button>
          <button type="button" class="sva-chip danger" data-sva-cmd="Protocolo de emergencia">Emergencia</button>
        </div>

        <div id="svaFeed" class="sva-feed" aria-live="polite"></div>

        <form id="svaForm" class="sva-form">
          <input id="svaInput" type="text" autocomplete="off" placeholder="Escribe o dicta un comando SST..." />
          <button type="submit">Enviar</button>
        </form>
      </div>

      <div id="svaSettingsView" class="sva-settings">
        <div class="sva-field">
          <label for="svaInpName">Nombre del asistente y palabra de activación</label>
          <input id="svaInpName" type="text" placeholder="Ej. Centinela, Sofía, Mateo, Songa" />
          <small>Usa un nombre normal (sin puntos ni siglas) para que se pronuncie fluido y natural.</small>
        </div>

        <div class="sva-field">
          <label for="svaSelVoice">Voz y acento (prioridad Español Ecuador)</label>
          <select id="svaSelVoice"></select>
          <small>Consejo: en <strong>Microsoft Edge</strong> están disponibles las voces neuronales de Ecuador <strong>Andrea (es-EC)</strong> y <strong>Luis (es-EC)</strong>.</small>
          <button type="button" id="svaBtnPreviewVoice" class="sva-btn" style="margin-top:4px;">🔊 Probar esta voz</button>
        </div>

        <div class="sva-field">
          <label for="svaSelLang">Idioma de escucha del micrófono</label>
          <select id="svaSelLang">
            <option value="es-EC">Español Ecuador (es-EC)</option>
            <option value="es-MX">Español Latinoamérica (es-MX)</option>
            <option value="es-CO">Español Colombia (es-CO)</option>
            <option value="es-ES">Español general (es-ES)</option>
          </select>
        </div>

        <div class="sva-field">
          <label for="svaRngRate">Velocidad de habla: <strong id="svaLblRate">1.00x</strong></label>
          <input id="svaRngRate" type="range" min="0.85" max="1.25" step="0.05" />
        </div>

        <label class="sva-toggle">
          <span>Efectos de sonido discretos al activar</span>
          <input id="svaChkSfx" type="checkbox" />
        </label>

        <div style="display:flex;gap:8px;margin-top:6px;">
          <button type="button" id="svaBtnSaveCfg" class="sva-btn primary">Guardar cambios</button>
          <button type="button" id="svaBtnCancelCfg" class="sva-btn">Volver</button>
        </div>
      </div>
    </aside>
  `;

  document.body.appendChild(root);

  const ui = {
    fabPill: document.getElementById('svaFabPill'),
    fabDot: document.getElementById('svaFabDot'),
    fabLabel: document.getElementById('svaFabLabel'),
    fabMic: document.getElementById('svaFabMic'),
    orbBtn: document.getElementById('svaOrbBtn'),
    orbCanvas: document.getElementById('svaOrbCanvas'),
    mainCanvas: document.getElementById('svaMainCanvas'),
    drawer: document.getElementById('svaDrawer'),
    titleName: document.getElementById('svaTitleName'),
    subtitle: document.getElementById('svaSubtitle'),
    btnMute: document.getElementById('svaBtnMute'),
    btnSettings: document.getElementById('svaBtnSettings'),
    btnClose: document.getElementById('svaBtnClose'),
    mainView: document.getElementById('svaMainView'),
    settingsView: document.getElementById('svaSettingsView'),
    reactorTap: document.getElementById('svaReactorTap'),
    stateLine: document.getElementById('svaStateLine'),
    transcript: document.getElementById('svaTranscript'),
    diagText: document.getElementById('svaDiagText'),
    meter: document.getElementById('svaMeter'),
    meterFill: document.getElementById('svaMeterFill'),
    btnTestMic: document.getElementById('svaBtnTestMic'),
    btnTalk: document.getElementById('svaBtnTalk'),
    btnSentinel: document.getElementById('svaBtnSentinel'),
    btnStop: document.getElementById('svaBtnStop'),
    feed: document.getElementById('svaFeed'),
    form: document.getElementById('svaForm'),
    input: document.getElementById('svaInput'),
    inpName: document.getElementById('svaInpName'),
    selVoice: document.getElementById('svaSelVoice'),
    selLang: document.getElementById('svaSelLang'),
    rngRate: document.getElementById('svaRngRate'),
    lblRate: document.getElementById('svaLblRate'),
    chkSfx: document.getElementById('svaChkSfx'),
    btnPreviewVoice: document.getElementById('svaBtnPreviewVoice'),
    btnSaveCfg: document.getElementById('svaBtnSaveCfg'),
    btnCancelCfg: document.getElementById('svaBtnCancelCfg')
  };

  function updateNameLabels() {
    const cleanName = cfg.name || 'Centinela';
    ui.titleName.textContent = cleanName;
    ui.fabLabel.textContent = state.sentinelActive
      ? `${cleanName} escuchando`
      : `${cleanName} · Voz SST`;
    ui.btnSentinel.textContent = state.sentinelActive
      ? `🟢 Activo ("${cleanName}")`
      : `🛡 Escucha ("${cleanName}")`;
    ui.btnSentinel.classList.toggle('sentinel-on', state.sentinelActive);
    ui.btnMute.textContent = cfg.muted ? '🔇' : '🔊';
  }

  function updateBridgeSubtitle() {
    const voiceObj = getSelectedVoice();
    const voiceTag = voiceObj ? `${voiceObj.name.split(' ').slice(0, 2).join(' ')} (${voiceObj.lang})` : 'Español EC';
    ui.subtitle.textContent = state.bridgeReady
      ? `Conectado a SONGA SST · ${voiceTag}`
      : `Modo integrado · ${voiceTag}`;
  }

  function setDiag(msg, cls) {
    ui.diagText.textContent = msg;
    ui.diagText.className = 'sva-diag-text' + (cls ? ' ' + cls : '');
  }

  function setHudMode(mode) {
    state.hudMode = mode === 'alert' ? 'alert' : 'standard';
    root.classList.toggle('sva-alert', state.hudMode === 'alert');
    syncStatusDots();
  }

  function setCoreState(next, detail) {
    state.coreState = next;
    const map = {
      standby: 'EN LÍNEA · LISTO PARA ESCUCHAR',
      wake: `ESCUCHA CONTINUA · DI "${(cfg.name || 'CENTINELA').toUpperCase()}"`,
      listening: 'ESCUCHANDO TU INSTRUCCIÓN...',
      processing: 'PROCESANDO CONSULTA SST...',
      speaking: `${(cfg.name || 'CENTINELA').toUpperCase()} RESPONDIENDO...`
    };
    ui.stateLine.textContent = detail || map[next] || 'EN LÍNEA';
    ui.fabMic.classList.toggle('active', next === 'listening' || next === 'wake');
    syncStatusDots();
  }

  function syncStatusDots() {
    if (state.hudMode === 'alert') {
      ui.fabDot.className = 'sva-dot alert';
    } else if (state.coreState === 'listening' || state.coreState === 'wake' || state.coreState === 'speaking') {
      ui.fabDot.className = 'sva-dot listening';
    } else {
      ui.fabDot.className = 'sva-dot';
    }
  }

  // -------------------------------------------------------------------------
  // Selección inteligente de voz en Español Ecuatoriano / LatAm Natural
  // -------------------------------------------------------------------------
  function scoreSpanishVoice(v) {
    const lang = (v.lang || '').toLowerCase();
    const name = (v.name || '').toLowerCase();
    if (!lang.startsWith('es')) return -1;

    let score = 10;
    const isNatural = /(natural|online|neural|google|wavenet|andrea|luis|salome|gonzalo|camila|dalia|jorge|alonso)/.test(name);
    if (isNatural) score += 60;

    // Prioridad 1: Ecuador (es-EC)
    if (lang === 'es-ec') score += 120;
    // Prioridad 2: Región Andina cercana (Colombia / Perú)
    else if (lang === 'es-co' || lang === 'es-pe') score += 85;
    // Prioridad 3: Latinoamérica general / EE.UU. / México
    else if (lang === 'es-419' || lang === 'es-us' || lang === 'es-mx') score += 65;
    // Prioridad 4: Otros países LatAm
    else if (lang !== 'es-es') score += 45;
    // Prioridad 5: España
    else score += 20;

    // Penalizar voces robóticas antiguas de escritorio
    if (/(helena|pablo|laura|sabina|raul)/.test(name) && !isNatural) score -= 18;
    return score;
  }

  function getRankedSpanishVoices() {
    if (!('speechSynthesis' in window)) return [];
    const all = window.speechSynthesis.getVoices() || [];
    const spanish = all.filter(function (v) { return /^es/i.test(v.lang); });
    const list = spanish.length ? spanish : all;
    return list.slice().sort(function (a, b) {
      return scoreSpanishVoice(b) - scoreSpanishVoice(a);
    });
  }

  function getSelectedVoice() {
    const ranked = getRankedSpanishVoices();
    if (!ranked.length) return null;
    if (cfg.voiceName) {
      const exact = ranked.find(function (v) { return v.name === cfg.voiceName; });
      if (exact) return exact;
    }
    return ranked[0];
  }

  function populateVoicesUI() {
    const ranked = getRankedSpanishVoices();
    ui.selVoice.innerHTML = '';
    if (!ranked.length) {
      const opt = document.createElement('option');
      opt.value = '';
      opt.textContent = 'Voz predeterminada en español';
      ui.selVoice.appendChild(opt);
      return;
    }

    ranked.forEach(function (v, idx) {
      const opt = document.createElement('option');
      opt.value = v.name;
      const isEc = /^es-ec$/i.test(v.lang);
      const tag = isEc ? '★ Ecuador · ' : (idx === 0 ? '★ Recomendada · ' : '');
      opt.textContent = `${tag}${v.name} (${v.lang})`;
      ui.selVoice.appendChild(opt);
    });

    const chosen = getSelectedVoice();
    if (chosen) {
      if (!cfg.voiceName) cfg.voiceName = chosen.name;
      ui.selVoice.value = chosen.name;
    }
    updateBridgeSubtitle();
  }

  function stopSpeaking() {
    if ('speechSynthesis' in window) window.speechSynthesis.cancel();
    if (state.coreState === 'speaking') {
      setCoreState(state.sentinelActive ? 'wake' : 'standby');
      if (state.sentinelActive) {
        setTimeout(function () { startRecognitionFresh(true); }, 250);
      }
    }
  }

  function speakNatural(rawText, onDone) {
    const text = prepararTextoVoz(rawText);
    if (cfg.muted || !('speechSynthesis' in window) || !text) {
      if (onDone) onDone();
      return;
    }

    pausedForSpeech = true;
    abortRecognitionNow();
    window.speechSynthesis.cancel();

    const utter = new SpeechSynthesisUtterance(text);
    const chosen = getSelectedVoice();
    if (chosen) {
      utter.voice = chosen;
      utter.lang = chosen.lang;
    } else {
      utter.lang = 'es-EC';
    }
    utter.rate = cfg.rate || 1.0;
    utter.pitch = cfg.pitch || 1.0;

    let done = false;
    function finish() {
      if (done) return;
      done = true;
      pausedForSpeech = false;
      setCoreState(state.sentinelActive ? 'wake' : 'standby');
      if (onDone) onDone();
      if (state.sentinelActive && !state.awaitingFollowUp) {
        setTimeout(function () { startRecognitionFresh(true); }, 320);
      }
    }

    utter.onstart = function () { setCoreState('speaking'); };
    utter.onend = finish;
    utter.onerror = finish;
    window.speechSynthesis.speak(utter);
  }

  // -------------------------------------------------------------------------
  // Motor de Reconocimiento de Voz (Sin conflicto de getUserMedia)
  // -------------------------------------------------------------------------
  let recognition = null;
  let recSessionId = 0;
  let oneShotMode = false;
  let pausedForSpeech = false;
  let restartTimer = null;

  function buildWakeRegex() {
    const base = normalizeText(cfg.name || 'centinela').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const aliases = [base];
    if (base === 'jarvis') aliases.push('yarvis', 'harvis', 'jarbis', 'garvis', 'javis');
    if (base === 'centinela') aliases.push('sentinela', 'centinelas');
    return new RegExp(`(?:^|\\b)(?:oye\\s+|hola\\s+|hey\\s+|ok\\s+)?(?:${aliases.join('|')})(?:\\b|[,:.!?])\\s*(.*)`, 'i');
  }

  function abortRecognitionNow() {
    clearTimeout(restartTimer);
    recSessionId += 1;
    if (recognition) {
      const old = recognition;
      recognition = null;
      old.onstart = null;
      old.onaudiostart = null;
      old.onspeechstart = null;
      old.onresult = null;
      old.onerror = null;
      old.onend = null;
      try { old.abort(); } catch (_e) {}
    }
  }

  function startRecognitionFresh(continuousSentinel) {
    if (!SpeechRecognitionAPI) {
      setDiag('Usa Chrome o Microsoft Edge para comandos de voz.', 'err');
      return;
    }

    abortRecognitionNow();
    pausedForSpeech = false;
    const mySession = ++recSessionId;
    const rec = new SpeechRecognitionAPI();
    recognition = rec;

    rec.lang = cfg.recLang || 'es-EC';
    rec.continuous = Boolean(continuousSentinel);
    rec.interimResults = true;
    rec.maxAlternatives = 3;

    let gotText = false;

    rec.onstart = function () {
      if (mySession !== recSessionId) return;
      if (oneShotMode || state.awaitingFollowUp) {
        setCoreState('listening');
        setDiag(`Escuchando (${rec.lang}) · Habla ahora`, 'ok');
      } else if (state.sentinelActive) {
        setCoreState('wake');
        setDiag(`Escucha continua (${rec.lang}) · Di "${cfg.name}"`, 'ok');
      }
    };

    rec.onspeechstart = function () {
      if (mySession !== recSessionId) return;
      state.speechPulse = 1;
      setDiag('Voz detectada · Procesando...', 'ok');
    };

    rec.onresult = function (event) {
      if (mySession !== recSessionId) return;
      state.speechPulse = 1;

      let interim = '';
      let finalChunk = '';
      for (let i = event.resultIndex; i < event.results.length; i++) {
        const t = event.results[i][0].transcript;
        if (event.results[i].isFinal) finalChunk += t + ' ';
        else interim += t;
      }

      if (interim.trim()) {
        ui.transcript.textContent = `🎙 "${interim.trim()}"`;
      }

      const finalText = finalChunk.trim();
      if (!finalText) return;

      gotText = true;
      ui.transcript.textContent = `✓ "${finalText}"`;

      if (oneShotMode || state.awaitingFollowUp) {
        clearTimeout(state.followUpTimer);
        state.awaitingFollowUp = false;
        oneShotMode = false;
        abortRecognitionNow();
        handleCommand(finalText);
        return;
      }

      if (state.sentinelActive) {
        const norm = normalizeText(finalText);
        const match = norm.match(buildWakeRegex());
        if (match) {
          playTone('wake');
          const after = (match[1] || '').trim();
          if (after.length >= 3) {
            const cleanCmd = finalText.replace(buildWakeRegex(), '$1').trim() || after;
            abortRecognitionNow();
            handleCommand(cleanCmd);
          } else {
            state.awaitingFollowUp = true;
            setCoreState('listening', 'Te escucho...');
            speakNatural('Dime, ¿en qué te apoyo?', function () {
              startRecognitionFresh(false);
              clearTimeout(state.followUpTimer);
              state.followUpTimer = setTimeout(function () {
                if (state.awaitingFollowUp) {
                  state.awaitingFollowUp = false;
                  setCoreState('wake');
                  if (state.sentinelActive) startRecognitionFresh(true);
                }
              }, 9000);
            });
          }
        } else {
          setDiag(`Escuché "${finalText.slice(0, 26)}" · Di "${cfg.name}" primero`, 'warn');
        }
      }
    };

    rec.onerror = function (ev) {
      if (mySession !== recSessionId) return;
      const code = ev && ev.error ? ev.error : 'unknown';

      if (code === 'language-not-supported' && cfg.recLang === 'es-EC') {
        cfg.recLang = 'es-MX';
        saveConfig(cfg);
        ui.selLang.value = 'es-MX';
        setDiag('Cambiando escucha automáticamente a es-MX...', 'warn');
        setTimeout(function () { startRecognitionFresh(continuousSentinel); }, 250);
        return;
      }

      if (code === 'not-allowed' || code === 'service-not-allowed') {
        state.sentinelActive = false;
        oneShotMode = false;
        updateNameLabels();
        setCoreState('standby');
        setDiag('Permiso de micrófono bloqueado en el navegador.', 'err');
      } else if (code === 'audio-capture') {
        state.sentinelActive = false;
        oneShotMode = false;
        updateNameLabels();
        setCoreState('standby');
        setDiag('Micrófono ocupado o no detectado. Usa 🩺 Probar Mic.', 'err');
      } else if (code === 'network') {
        state.sentinelActive = false;
        oneShotMode = false;
        updateNameLabels();
        setCoreState('standby');
        setDiag('Servicio de dictado bloqueado por red o navegador.', 'err');
      } else if (code === 'no-speech' && oneShotMode) {
        setDiag('No se escuchó voz. Prueba acercarte o pulsar 🩺 Probar Mic.', 'warn');
      }
    };

    rec.onend = function () {
      if (mySession !== recSessionId) return;
      recognition = null;
      if (pausedForSpeech || state.testingMic) return;

      if (state.sentinelActive && !oneShotMode && !state.awaitingFollowUp) {
        restartTimer = setTimeout(function () {
          if (state.sentinelActive && !pausedForSpeech && !state.testingMic) {
            startRecognitionFresh(true);
          }
        }, 350);
      } else if (oneShotMode || state.awaitingFollowUp) {
        oneShotMode = false;
        state.awaitingFollowUp = false;
        if (!gotText) {
          setCoreState(state.sentinelActive ? 'wake' : 'standby');
        }
        if (state.sentinelActive) {
          restartTimer = setTimeout(function () { startRecognitionFresh(true); }, 350);
        }
      }
    };

    try {
      rec.start();
    } catch (err) {
      setDiag('Error iniciando micrófono: ' + (err.message || err.name), 'err');
    }
  }

  function triggerTalkNow() {
    if (!SpeechRecognitionAPI) {
      openDrawer(true);
      setDiag('Este navegador no soporta dictado; usa Chrome o Edge.', 'err');
      ui.input.focus();
      return;
    }
    stopSpeaking();
    playTone('wake');
    oneShotMode = true;
    state.awaitingFollowUp = false;
    ui.transcript.textContent = '🎙 Escuchando... habla ahora';
    startRecognitionFresh(false);
  }

  function toggleSentinel() {
    if (!SpeechRecognitionAPI) {
      setDiag('Usa Chrome o Edge para escucha continua.', 'err');
      return;
    }
    stopSpeaking();
    state.sentinelActive = !state.sentinelActive;
    updateNameLabels();
    if (state.sentinelActive) {
      oneShotMode = false;
      state.awaitingFollowUp = false;
      playTone('wake');
      startRecognitionFresh(true);
    } else {
      oneShotMode = false;
      state.awaitingFollowUp = false;
      abortRecognitionNow();
      setCoreState('standby');
      setDiag('Escucha continua desactivada.', '');
    }
  }

  // Prueba independiente de micrófono (libera el stream al instante)
  async function runMicTest() {
    if (state.testingMic) return;
    if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
      setDiag('Sin acceso a dispositivo de audio en este navegador.', 'err');
      return;
    }
    const wasSentinel = state.sentinelActive;
    state.sentinelActive = false;
    updateNameLabels();
    abortRecognitionNow();

    state.testingMic = true;
    ui.btnTestMic.disabled = true;
    ui.meter.hidden = false;
    ui.meterFill.style.width = '0%';
    setDiag('Habla 3 segundos para medir el micrófono...', 'warn');

    let stream = null;
    try {
      stream = await navigator.mediaDevices.getUserMedia({ audio: true });
      const ctx = ensureAudioCtx();
      const src = ctx.createMediaStreamSource(stream);
      const analyser = ctx.createAnalyser();
      analyser.fftSize = 256;
      src.connect(analyser);
      const data = new Uint8Array(analyser.fftSize);
      let peak = 0;
      const t0 = performance.now();

      await new Promise(function (resolve) {
        function tick() {
          analyser.getByteTimeDomainData(data);
          let maxDev = 0;
          for (let i = 0; i < data.length; i++) {
            const d = Math.abs(data[i] - 128) / 128;
            if (d > maxDev) maxDev = d;
          }
          if (maxDev > peak) peak = maxDev;
          ui.meterFill.style.width = Math.min(100, Math.round(maxDev * 260)) + '%';
          if (performance.now() - t0 < 3000) requestAnimationFrame(tick);
          else resolve();
        }
        requestAnimationFrame(tick);
      });

      src.disconnect();
      stream.getTracks().forEach(function (t) { t.stop(); });
      stream = null;

      setDiag(
        peak > 0.035
          ? 'Micrófono funcionando bien. Pulsa "Hablar".'
          : 'Sin señal de audio. Revisa volumen del micrófono.',
        peak > 0.035 ? 'ok' : 'err'
      );
    } catch (err) {
      setDiag('Error de micrófono: ' + (err.name || 'bloqueado'), 'err');
    } finally {
      if (stream) stream.getTracks().forEach(function (t) { t.stop(); });
      ui.meter.hidden = true;
      ui.btnTestMic.disabled = false;
      state.testingMic = false;
      if (wasSentinel) {
        state.sentinelActive = true;
        updateNameLabels();
        startRecognitionFresh(true);
      }
    }
  }

  // -------------------------------------------------------------------------
  // Motor de Comandos SST (Navegación real + Normativa EC + IPER + Gemini Bridge)
  // -------------------------------------------------------------------------
  function appendMessage(role, text, card) {
    const wrap = document.createElement('div');
    wrap.className = 'sva-msg ' + role;

    const meta = document.createElement('div');
    meta.className = 'sva-msg-meta';
    meta.textContent = role === 'user' ? 'Tú' : (cfg.name || 'Centinela');
    wrap.appendChild(meta);

    const bubble = document.createElement('div');
    bubble.className = 'sva-bubble';
    bubble.textContent = text;

    if (card && card.title) {
      const box = document.createElement('div');
      box.className = 'sva-card';
      box.innerHTML = `<div class="sva-card-title">${escapeHtml(card.title)}</div>` +
        (Array.isArray(card.items) && card.items.length
          ? `<ul>${card.items.map(function (it) { return `<li>${escapeHtml(it)}</li>`; }).join('')}</ul>`
          : '');
      bubble.appendChild(box);
    }

    wrap.appendChild(bubble);
    ui.feed.appendChild(wrap);
    ui.feed.scrollTop = ui.feed.scrollHeight;
  }

  function calcularIper(p, s) {
    const prob = Math.max(1, Math.min(5, Math.round(Number(p) || 3)));
    const sev = Math.max(1, Math.min(5, Math.round(Number(s) || 3)));
    const val = prob * sev;
    if (val > 16) return { prob, sev, val, nivel: 'INTOLERABLE', accion: 'Se debe detener la actividad de inmediato hasta implementar controles que reduzcan el riesgo.' };
    if (val > 8) return { prob, sev, val, nivel: 'IMPORTANTE', accion: 'No iniciar sin plan de mitigación aprobado y supervisión en sitio.' };
    if (val > 4) return { prob, sev, val, nivel: 'TOLERABLE', accion: 'Mantener señalización, controles administrativos y equipos de protección completos.' };
    return { prob, sev, val, nivel: 'TRIVIAL', accion: 'Mantener los controles actuales y monitoreo rutinario.' };
  }

  async function handleCommand(raw) {
    const text = String(raw || '').trim();
    if (!text) return;
    const norm = normalizeText(text);

    if (/^(silencio|callate|para de hablar|detente)$/.test(norm)) {
      stopSpeaking();
      return;
    }

    appendMessage('user', text);
    state.history.push({ role: 'user', text: text });
    setCoreState('processing');

    // 1. Emergencia / Modo estándar
    if (/(emergencia|alerta roja|accidente grave|protocolo de emergencia)/.test(norm)) {
      setHudMode('alert');
      playTone('alert');
      const reply = 'Protocolo de emergencia activado. Primero asegure el área y brinde primeros auxilios sin ponerse en riesgo. Active la brigada y el ECU 911 si hace falta, preserve evidencias para investigación y recuerde el plazo de 10 días laborables para el aviso al IESS.';
      appendMessage('assistant', reply, {
        title: 'Protocolo Inmediato (PAS · Resolución 513)',
        items: [
          '1. Proteger y cortar energías para evitar una segunda víctima.',
          '2. Alertar brigada, médico ocupacional y ECU 911.',
          '3. Preservar la escena y registro fotográfico (Decreto 255).',
          '4. Notificar aviso de accidente al IESS dentro de 10 días laborables.'
        ]
      });
      speakNatural(reply);
      return;
    }

    if (/(modo normal|modo estandar|desactivar alerta|cancelar alerta)/.test(norm)) {
      setHudMode('standard');
      playTone('confirm');
      const reply = 'Listo, volvimos al modo estándar.';
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }

    // 2. Navegación directa de módulos reales del aplicativo SONGA SST
    if (/(abre|abrir|ir a|muestrame|muestra|cambia a|entra a|ver el modulo|ver modulo)/.test(norm) || MODULOS_MAP.some(function (m) { return norm === m.id; })) {
      const target = MODULOS_MAP.find(function (m) { return m.regex.test(norm); });
      if (target) {
        try {
          await sendToAppsScript('NAVIGATE_MODULE', { module: target.id }, 2500);
          state.bridgeReady = true;
          updateBridgeSubtitle();
          playTone('confirm');
          const reply = `Listo, ya abrí ${target.etiqueta}.`;
          appendMessage('assistant', reply);
          speakNatural(reply);
          return;
        } catch (_err) {
          // Si todavía no se ha instalado el archivo puente en Apps Script, avisar limpiamente
          const reply = `Intenté abrir ${target.etiqueta}, pero falta pegar el módulo puente en Apps Script para controlar la navegación interna. Igual puedo ayudarte con normativas, cálculos Iper o checklists aquí mismo.`;
          appendMessage('assistant', reply);
          speakNatural(reply);
          return;
        }
      }
    }

    // 3. Evaluación IPER por voz
    if (/(iper|riesgo|probabilidad|severidad|calcula|evalua)/.test(norm)) {
      const pMatch = norm.match(/probabilidad\s*(?:de|:)?\s*(\d)/);
      const sMatch = norm.match(/(?:severidad|consecuencia|impacto)\s*(?:de|:)?\s*(\d)/);
      const pair = norm.match(/(\d)\s*(?:por|x|\*)\s*(\d)/);
      const nums = norm.match(/\b[1-5]\b/g);

      let p = pMatch ? Number(pMatch[1]) : (pair ? Number(pair[1]) : (nums && nums.length >= 2 ? Number(nums[0]) : null));
      let s = sMatch ? Number(sMatch[1]) : (pair ? Number(pair[2]) : (nums && nums.length >= 2 ? Number(nums[1]) : null));

      if (p !== null && s !== null) {
        const res = calcularIper(p, s);
        setHudMode(res.nivel === 'INTOLERABLE' ? 'alert' : 'standard');
        playTone(res.nivel === 'INTOLERABLE' ? 'alert' : 'confirm');
        const reply = `Probabilidad ${res.prob} por severidad ${res.sev} da ${res.val}, nivel ${res.nivel}. ${res.accion}`;
        appendMessage('assistant', reply, {
          title: `Matriz IPER · Valor ${res.val} (${res.nivel})`,
          items: [
            res.accion,
            'Jerarquía: Eliminación, Sustitución, Ingeniería, Administrativos y EPP.'
          ]
        });
        speakNatural(reply);
        return;
      }
    }

    // 4. Registro de hallazgo por voz
    if (/(registra|anota|reporta|dicta|hallazgo|condicion insegura|acto inseguro)/.test(norm)) {
      const desc = text.replace(/^(registra|anota|reporta|dicta)\s*/i, '').trim() || text;
      const hora = new Intl.DateTimeFormat('es-EC', { timeZone: 'America/Guayaquil', hour: '2-digit', minute: '2-digit' }).format(new Date());
      const item = {
        id: 'H-' + String(Date.now()).slice(-4),
        hora: hora,
        descripcion: desc
      };
      state.hallazgos.unshift(item);
      playTone('confirm');
      const reply = `Anotado con el código ${item.id}. Queda guardado en tu bitácora de esta sesión.`;
      appendMessage('assistant', reply, {
        title: `Hallazgo ${item.id} · ${hora}`,
        items: [desc]
      });
      speakNatural(reply);
      return;
    }

    // 5. Normativas Ecuador (respuestas directas, fluidas, sin rodeos)
    if (/(255|decreto ejecutivo)/.test(norm)) {
      const reply = 'El Decreto Ejecutivo 255 es el reglamento vigente de Seguridad y Salud en el Trabajo en Ecuador. Exige matriz de riesgos por puesto, investigación de accidentes, organismos paritarios y vigilancia de la salud.';
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }
    if (/(513|iess|aviso de accidente|ampliatorio|in itinere)/.test(norm)) {
      const reply = 'La Resolución 513 del IESS establece hasta 10 días laborables para notificar un accidente de trabajo. También regula los informes ampliatorios, los índices de frecuencia y gravedad, y la responsabilidad patronal.';
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }
    if (/(196|mdt|anexo 3|sut)/.test(norm)) {
      const reply = 'El Acuerdo Ministerial 196 regula el cumplimiento en la plataforma del Ministerio del Trabajo y la metodología del Anexo 3 para la matriz de riesgos con jerarquía de controles.';
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }
    if (/(584|andino)/.test(norm)) {
      const reply = 'La Decisión 584 garantiza el derecho del trabajador a detener una tarea ante riesgo grave e inminente, además de recibir capacitación y equipos de protección gratuitos.';
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }

    // 6. Checklists rápidos de alto riesgo y contratistas
    if (/(altura|arnes|andamio)/.test(norm)) {
      const c = CHECKLISTS.alturas;
      appendMessage('assistant', c.voz, { title: c.titulo, items: c.items });
      speakNatural(c.voz);
      return;
    }
    if (/(confinado|tanque|cisterna|oxigeno)/.test(norm)) {
      const c = CHECKLISTS.confinados;
      appendMessage('assistant', c.voz, { title: c.titulo, items: c.items });
      speakNatural(c.voz);
      return;
    }
    if (/(caliente|soldadura|esmeril)/.test(norm)) {
      const c = CHECKLISTS.caliente;
      appendMessage('assistant', c.voz, { title: c.titulo, items: c.items });
      speakNatural(c.voz);
      return;
    }
    if (/(electric|loto|bloqueo|reglas de oro)/.test(norm)) {
      const c = CHECKLISTS.electrico;
      appendMessage('assistant', c.voz, { title: c.titulo, items: c.items });
      speakNatural(c.voz);
      return;
    }
    if (/(contratista|proveedor|ingreso)/.test(norm)) {
      const c = CHECKLISTS.contratistas;
      appendMessage('assistant', c.voz, { title: c.titulo, items: c.items });
      speakNatural(c.voz);
      return;
    }

    // 7. Saludo corto, natural y profesional (SIN deletrear ni recitar menús largos)
    if (/^(hola|buenos dias|buenas tardes|buenas noches|estas ahi|que tal|saludos)/.test(norm)) {
      const reply = `${saludoSegunHoraEcuador()}, a las órdenes. ¿Qué revisamos hoy?`;
      appendMessage('assistant', reply);
      speakNatural(reply);
      return;
    }

    // 8. Consulta abierta -> intentar usar el Razonador Gemini existente en Apps Script
    try {
      const aiRes = await sendToAppsScript('ASK_GEMINI_SST', {
        message: text,
        assistantName: cfg.name || 'Centinela',
        history: state.history.slice(-6)
      }, 22000);
      if (aiRes && aiRes.reply) {
        state.bridgeReady = true;
        updateBridgeSubtitle();
        appendMessage('assistant', aiRes.reply);
        state.history.push({ role: 'assistant', text: aiRes.reply });
        speakNatural(aiRes.reply);
        return;
      }
    } catch (_bridgeErr) {
      // Fallback limpio si el puente Apps Script aún no está instalado
    }

    const fallback = 'Entendido. Puedes pedirme abrir un módulo del sistema, calcular un riesgo Iper, revisar requisitos de contratistas o consultar el Decreto 255 y la Resolución 513 del IESS.';
    appendMessage('assistant', fallback);
    speakNatural(fallback);
  }

  // -------------------------------------------------------------------------
  // Animación Arc Reactor (Orbe + Panel)
  // -------------------------------------------------------------------------
  const orbCtx = ui.orbCanvas.getContext('2d');
  const mainCtx = ui.mainCanvas.getContext('2d');
  let spin = 0;

  function drawCore(ctx, size) {
    const cx = size / 2;
    const cy = size / 2;
    const scale = size / 164;
    ctx.clearRect(0, 0, size, size);

    const isAlert = state.hudMode === 'alert';
    const primary = isAlert
      ? '#ff4d4f'
      : state.coreState === 'listening'
      ? '#38f9d7'
      : state.coreState === 'wake'
      ? '#10b981'
      : '#00e5ff';

    // Anillo exterior segmentado
    ctx.save();
    ctx.translate(cx, cy);
    ctx.rotate(spin);
    ctx.strokeStyle = primary;
    ctx.lineWidth = 3 * scale;
    for (let i = 0; i < 6; i++) {
      const a = (i * Math.PI) / 3 + 0.16;
      ctx.beginPath();
      ctx.arc(0, 0, 68 * scale, a, a + 0.72);
      ctx.stroke();
    }
    ctx.restore();

    // Barras armónicas
    const bars = 28;
    const baseR = 46 * scale;
    ctx.save();
    ctx.translate(cx, cy);
    for (let i = 0; i < bars; i++) {
      const th = (i / bars) * Math.PI * 2 - spin * 0.6;
      const len = (5 + state.audioLevel * (14 + Math.sin(i + spin * 7) * 6)) * scale;
      ctx.strokeStyle = primary;
      ctx.globalAlpha = 0.45 + state.audioLevel * 0.55;
      ctx.lineWidth = 2.4 * scale;
      ctx.beginPath();
      ctx.moveTo(Math.cos(th) * baseR, Math.sin(th) * baseR);
      ctx.lineTo(Math.cos(th) * (baseR + len), Math.sin(th) * (baseR + len));
      ctx.stroke();
    }
    ctx.restore();
    ctx.globalAlpha = 1;

    // Núcleo central
    ctx.beginPath();
    ctx.arc(cx, cy, (27 + state.audioLevel * 5) * scale, 0, Math.PI * 2);
    ctx.fillStyle = 'rgba(2, 16, 30, 0.9)';
    ctx.fill();
    ctx.lineWidth = 2.6 * scale;
    ctx.strokeStyle = primary;
    ctx.shadowColor = primary;
    ctx.shadowBlur = 12 * scale;
    ctx.stroke();
    ctx.shadowBlur = 0;
  }

  function animateLoop() {
    state.speechPulse *= 0.9;
    const target = state.coreState === 'speaking'
      ? 0.48 + Math.abs(Math.sin(spin * 6)) * 0.4
      : state.coreState === 'processing'
      ? 0.65
      : state.coreState === 'listening'
      ? 0.45 + state.speechPulse * 0.45
      : state.coreState === 'wake'
      ? 0.25 + state.speechPulse * 0.35
      : 0.14;
    state.audioLevel += (target - state.audioLevel) * 0.16;
    spin += state.coreState === 'processing' ? 0.05 : state.coreState === 'listening' || state.coreState === 'speaking' ? 0.028 : 0.01;

    drawCore(orbCtx, ui.orbCanvas.width);
    if (state.open) drawCore(mainCtx, ui.mainCanvas.width);
    requestAnimationFrame(animateLoop);
  }

  // -------------------------------------------------------------------------
  // Controles de apertura y ajustes
  // -------------------------------------------------------------------------
  function openDrawer(forceState) {
    state.open = typeof forceState === 'boolean' ? forceState : !state.open;
    ui.drawer.classList.toggle('open', state.open);
    if (state.open && !state.bridgeReady) probeBridge();
  }

  function toggleSettings(show) {
    state.settingsOpen = typeof show === 'boolean' ? show : !state.settingsOpen;
    ui.mainView.style.display = state.settingsOpen ? 'none' : 'flex';
    ui.settingsView.classList.toggle('open', state.settingsOpen);
    if (state.settingsOpen) {
      ui.inpName.value = cfg.name;
      ui.selLang.value = cfg.recLang;
      ui.rngRate.value = String(cfg.rate);
      ui.lblRate.textContent = Number(cfg.rate).toFixed(2) + 'x';
      ui.chkSfx.checked = cfg.sfx;
      populateVoicesUI();
    }
  }

  ui.orbBtn.addEventListener('click', function () { openDrawer(); });
  ui.fabPill.addEventListener('click', function () { openDrawer(true); });
  ui.fabMic.addEventListener('click', function () {
    openDrawer(true);
    triggerTalkNow();
  });
  ui.btnClose.addEventListener('click', function () { openDrawer(false); });
  ui.btnSettings.addEventListener('click', function () { toggleSettings(); });
  ui.btnCancelCfg.addEventListener('click', function () { toggleSettings(false); });

  ui.btnMute.addEventListener('click', function () {
    cfg.muted = !cfg.muted;
    saveConfig(cfg);
    if (cfg.muted) stopSpeaking();
    updateNameLabels();
  });

  ui.btnTalk.addEventListener('click', triggerTalkNow);
  ui.reactorTap.addEventListener('click', triggerTalkNow);
  ui.btnSentinel.addEventListener('click', toggleSentinel);
  ui.btnStop.addEventListener('click', stopSpeaking);
  ui.btnTestMic.addEventListener('click', runMicTest);

  ui.rngRate.addEventListener('input', function () {
    ui.lblRate.textContent = Number(ui.rngRate.value).toFixed(2) + 'x';
  });

  ui.btnPreviewVoice.addEventListener('click', function () {
    const prevVoice = cfg.voiceName;
    const prevRate = cfg.rate;
    const prevName = cfg.name;
    cfg.voiceName = ui.selVoice.value;
    cfg.rate = Number(ui.rngRate.value) || 1.0;
    cfg.name = (ui.inpName.value || 'Centinela').replace(/\./g, '').trim() || 'Centinela';
    speakNatural(`${saludoSegunHoraEcuador()}, soy ${cfg.name}. Listo para apoyarte con Seguridad y Salud en el Trabajo.`);
    cfg.voiceName = prevVoice;
    cfg.rate = prevRate;
    cfg.name = prevName;
  });

  ui.btnSaveCfg.addEventListener('click', function () {
    cfg.name = (ui.inpName.value || 'Centinela').replace(/\./g, '').trim() || 'Centinela';
    cfg.voiceName = ui.selVoice.value;
    cfg.recLang = ui.selLang.value || 'es-EC';
    cfg.rate = Number(ui.rngRate.value) || 1.0;
    cfg.sfx = ui.chkSfx.checked;
    saveConfig(cfg);
    updateNameLabels();
    updateBridgeSubtitle();
    toggleSettings(false);
    playTone('confirm');
    setDiag(`Calibrado · ${cfg.name} (${cfg.recLang})`, 'ok');
    if (state.sentinelActive) startRecognitionFresh(true);
  });

  ui.form.addEventListener('submit', function (e) {
    e.preventDefault();
    const val = ui.input.value.trim();
    if (!val) return;
    ui.input.value = '';
    handleCommand(val);
  });

  root.querySelectorAll('[data-sva-cmd]').forEach(function (btn) {
    btn.addEventListener('click', function () {
      handleCommand(btn.getAttribute('data-sva-cmd'));
    });
  });

  window.addEventListener('keydown', function (e) {
    if (e.altKey && e.key.toLowerCase() === 'j') {
      e.preventDefault();
      openDrawer(true);
      triggerTalkNow();
    }
  });

  // -------------------------------------------------------------------------
  // Arranque
  // -------------------------------------------------------------------------
  updateNameLabels();
  if ('speechSynthesis' in window) {
    populateVoicesUI();
    window.speechSynthesis.onvoiceschanged = populateVoicesUI;
  }
  if (SpeechRecognitionAPI) {
    setDiag(`Voz lista (${cfg.recLang}) · Pulsa Hablar o Alt+J`, 'ok');
  } else {
    setDiag('Dictado disponible en Chrome o Microsoft Edge.', 'warn');
  }

  appendMessage('assistant', `${saludoSegunHoraEcuador()}, a las órdenes. ¿Qué módulo o consulta SST revisamos?`);
  requestAnimationFrame(animateLoop);
  window.addEventListener('load', function () {
    setTimeout(probeBridge, 2800);
  });
})();
