(() => {
  'use strict';

  const STORAGE_KEY = 'trading_seminar_dual_state_v1';
  const CHANNEL_NAME = 'trading_seminar_sync_v1';
  const MEDIA_SLIDE_INDEX = 3;

  const DEFAULT_STATE = {
    eventDataVersion: 1,
    eventTitle: 'TPFx • BEYOND JUST TRADING',
    statusBadge: '',
    nextSessionTitle: '',
    nextSpeaker: '',
    nextRoom: '',
    wifiName: '',
    wifiPass: '',
    slidoCode: '',
    marketInstruments: [
      { symbol: 'BINANCE:BTCUSDT', label: 'Bitcoin / Tether' },
      { symbol: 'OANDA:XAUUSD', label: 'Emas / Dolar AS' },
      { symbol: 'OANDA:EURUSD', label: 'Euro / Dolar AS' },
      { symbol: 'IDX:COMPOSITE', label: 'IHSG (penutupan bursa)' },
      { symbol: 'BINANCE:ETHUSDT', label: 'Ethereum / Tether' },
      { symbol: 'FX_IDC:USDIDR', label: 'Dolar AS / Rupiah' },
    ],

    // Slide & Loop
    currentSlide: 0,
    isLooping: true,
    slideDurationSec: 12,
    screenMode: 'normal', // 'normal' | 'deck' | 'blackout'

    // PowerPoint / Slide Deck Mode
    deckSlideIndex: 0,
    deckTotalSlides: 0,
    deckTransition: 'fade', // 'fade' | 'slide' | 'instant'
    deckVersion: 0,

    mediaIndex: 0,
    mediaVersion: 0,
    mediaLoop: false,
    mediaPlaying: false,
    mediaPositionSec: 0,
    mediaPlaybackAt: 0,

    // Countdown Timer
    timerTotalSec: 15 * 60,
    timerRemainingSec: 15 * 60,
    timerRunning: false,
    timerUpdatedAt: Date.now(),

    // Flash Announcement Banner
    announcementActive: false,
    announcementText: '',
    announcementBlink: true,
    announcementBlinkSpeed: 'normal', // 'slow' | 'normal' | 'fast'

    // Dynamic Rundown & Time Keeper
    rundown: [],

    updatedAt: Date.now(),
  };

  // Earlier versions saved their bundled examples together with operator edits.
  const exampleEventFields = {
    nextSessionTitle: 'Price Action, Liquidity Sweep & Institutional Orderflow',
    nextSpeaker: 'Raka Pratama, CMT',
    nextRoom: 'Main Ballroom A',
    wifiName: 'TPFx_SEMINAR_5G',
    wifiPass: 'Alpha2026!',
    slidoCode: '#TPFx2026',
    announcementText: 'Harap kembali ke Main Ballroom A — Sesi berikutnya dimulai dalam 2 menit.',
  };
  const exampleRundown = {
    r1: ['Macroeconomics & Global Liquidity Cycle 2026', 'Andi Wijaya — Chief Macro Strategist'],
    r2: ['Coffee Break, Networking & Booth Visit', 'Foyer Ballroom — Tersedia snack & kopi'],
    r3: ['Price Action, Liquidity Sweep & Institutional Orderflow', 'Raka Pratama, CMT — Lead Equity & FX Trader'],
    r4: ['ISHOMA & Makan Siang Bersama', 'Dining Hall Lantai 2'],
    r5: ['Live Tape Reading, Risk Sizing & Portfolio Hedging', 'Panel Diskusi & Live Market Simulation'],
  };

  function restoreState(saved) {
    const state = { ...DEFAULT_STATE, ...saved };
    if (!Array.isArray(state.marketInstruments)) state.marketInstruments = DEFAULT_STATE.marketInstruments;
    if (saved?.eventDataVersion === DEFAULT_STATE.eventDataVersion) return state;
    state.eventDataVersion = DEFAULT_STATE.eventDataVersion;
    Object.entries(exampleEventFields).forEach(([field, example]) => {
      if (state[field] === example) state[field] = DEFAULT_STATE[field];
    });
    if (!state.announcementText) state.announcementActive = false;
    if (!Array.isArray(state.rundown)) state.rundown = [];
    state.rundown = state.rundown.filter((item) => {
      if (!item) return false;
      const example = exampleRundown[item.id];
      return !example || item.title !== example[0] || item.sub !== example[1]
        || item.speaker || item.room || item.linkedDeck;
    });
    return state;
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return { ...DEFAULT_STATE };
      return restoreState(JSON.parse(raw));
    } catch (_) {
      return { ...DEFAULT_STATE };
    }
  }

  function computeEffectiveRemaining(state) {
    if (!state.timerRunning) return Math.max(0, state.timerRemainingSec);
    const elapsedSec = Math.floor((Date.now() - (state.timerUpdatedAt || Date.now())) / 1000);
    return Math.max(0, state.timerRemainingSec - elapsedSec);
  }

  function isMediaOnAir(state) {
    return state.currentSlide === MEDIA_SLIDE_INDEX && state.screenMode === 'normal';
  }

  function computeMediaPosition(state) {
    const elapsed = state.mediaPlaying ? Math.max(0, Date.now() - state.mediaPlaybackAt) / 1000 : 0;
    return state.mediaPositionSec + elapsed;
  }

  const channel = typeof BroadcastChannel !== 'undefined' ? new BroadcastChannel(CHANNEL_NAME) : null;
  const listeners = new Set();
  let lastNotifiedAt = 0;

  function notify(state) {
    if (state.updatedAt < lastNotifiedAt) return;
    lastNotifiedAt = state.updatedAt;
    listeners.forEach((fn) => {
      try { fn(state); } catch (_) {}
    });
  }

  function saveState(partial) {
    const prev = loadState();
    const next = {
      ...prev,
      ...partial,
      updatedAt: Math.max(Date.now(), prev.updatedAt + 1),
    };
    if (next.mediaPlaying && !isMediaOnAir(next)) {
      next.mediaPositionSec = computeMediaPosition(prev);
      next.mediaPlaying = false;
    }
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(next));
    } catch (_) {}
    if (channel) {
      try { channel.postMessage({ type: 'STATE_UPDATE', state: next }); } catch (_) {}
    }
    notify(next);
    return next;
  }

  if (channel) {
    channel.addEventListener('message', (e) => {
      if (e.data && e.data.type === 'STATE_UPDATE' && e.data.state) {
        notify(restoreState(e.data.state));
      }
    });
  }

  window.addEventListener('storage', (e) => {
    if (e.key === STORAGE_KEY && e.newValue) {
      try {
        notify(restoreState(JSON.parse(e.newValue)));
      } catch (_) {}
    }
  });

  // --- INDEXEDDB STORAGE (shared across tabs) ---
  const DB_NAME = 'SeminarDeckDB';
  const DB_STORE = 'slides';
  const MEDIA_STORE = 'switcherMedia';

  function openDeckDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, 2);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(DB_STORE)) {
          db.createObjectStore(DB_STORE, { keyPath: 'index' });
        }
        if (!db.objectStoreNames.contains(MEDIA_STORE)) {
          db.createObjectStore(MEDIA_STORE);
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function saveDeckSlides(dataUrls) {
    const db = await openDeckDB();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(DB_STORE, 'readwrite');
      const store = tx.objectStore(DB_STORE);
      store.clear();
      dataUrls.forEach((url, index) => store.put({ index, url }));
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  }

  async function loadDeckSlides() {
    const db = await openDeckDB();
    const items = await new Promise((resolve, reject) => {
      const tx = db.transaction(DB_STORE, 'readonly');
      const store = tx.objectStore(DB_STORE);
      const req = store.getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
    db.close();
    return items.sort((a, b) => a.index - b.index).map((x) => x.url);
  }

  async function accessSwitcherMedia(files) {
    const db = await openDeckDB();
    try {
      return await new Promise((resolve, reject) => {
        const isImport = files !== undefined;
        const tx = db.transaction(MEDIA_STORE, isImport ? 'readwrite' : 'readonly');
        const store = tx.objectStore(MEDIA_STORE);
        const request = isImport ? store.put(files, 'files') : store.get('files');
        tx.oncomplete = () => resolve(isImport ? undefined : request.result || []);
        tx.onabort = () => reject(tx.error);
      });
    } finally {
      db.close();
    }
  }

  window.SeminarSync = {
    DEFAULT_STATE,
    MEDIA_SLIDE_INDEX,
    loadState,
    saveState,
    computeEffectiveRemaining,
    computeMediaPosition,
    isMediaOnAir,
    saveDeckSlides,
    loadDeckSlides,
    saveSwitcherMedia: (files) => accessSwitcherMedia(files),
    loadSwitcherMedia: () => accessSwitcherMedia(),
    subscribe(fn) {
      listeners.add(fn);
      fn(loadState());
      return () => listeners.delete(fn);
    },
  };
})();
