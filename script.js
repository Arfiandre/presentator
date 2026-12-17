(() => {
  'use strict';

  const Sync = window.SeminarSync;
  const isPreview = new URLSearchParams(window.location.search).get('preview') === '1';
  let state = Sync.loadState();

  // --- DOM REFS ---
  const slides = Array.from(document.querySelectorAll('.slide'));
  const slideIndexEl = document.getElementById('slide-index');
  const loopProgressFill = document.getElementById('loop-progress-fill');
  const slideDotsEl = document.getElementById('slide-dots');
  const mediaStatus = document.getElementById('switcher-screen-status');
  const mediaImage = document.getElementById('switcher-image');
  const mediaVideo = document.getElementById('switcher-video');
  let mediaVersion = -1;
  let mediaFiles = [];
  let mediaIndex = -1;
  let mediaUrl = '';

  const eventTitleDisplay = document.getElementById('event-title-display');
  const statusBadgeText = document.getElementById('status-badge-text');
  const nextSessionTitleEl = document.getElementById('next-session-title');
  const nextSpeakerDisplay = document.getElementById('next-speaker-display');
  const nextRoomDisplay = document.getElementById('next-room-display');
  const nextSessionMeta = document.getElementById('next-session-meta');
  const nextSpeakerDetail = document.getElementById('next-speaker-detail');
  const wifiCard = document.getElementById('wifi-card');
  const wifiPassDetail = document.getElementById('wifi-pass-detail');
  const wifiNameDisplay = document.getElementById('wifi-name-display');
  const wifiPassDisplay = document.getElementById('wifi-pass-display');
  const slidoCard = document.getElementById('slido-card');
  const slidoCodeDisplay = document.getElementById('slido-code-display');
  const qaSlidoCode = document.getElementById('qa-slido-code');
  const qaCodeBox = document.getElementById('qa-code-box');
  const qaInstructions = document.getElementById('qa-instructions');
  const qaUnconfigured = document.getElementById('qa-unconfigured');

  const announcementBanner = document.getElementById('announcement-banner');
  const announcementText = document.getElementById('announcement-text');
  const blackoutOverlay = document.getElementById('blackout-overlay');
  const blackoutTitle = document.getElementById('blackout-title');

  const deckOverlay = document.getElementById('deck-overlay');
  const deckImgA = document.getElementById('deck-img-a');
  const deckImgB = document.getElementById('deck-img-b');
  const deckEmptyMsg = document.getElementById('deck-empty-msg');
  const deckBadge = document.getElementById('deck-badge');

  function resetMedia() {
    mediaVideo.pause();
    mediaImage.hidden = true;
    mediaVideo.hidden = true;
    mediaImage.removeAttribute('src');
    if (mediaVideo.hasAttribute('src')) {
      mediaVideo.removeAttribute('src');
      mediaVideo.load();
    }
    if (mediaUrl) URL.revokeObjectURL(mediaUrl);
    mediaUrl = '';
  }

  function showMediaStatus(message) {
    mediaStatus.textContent = message;
    mediaStatus.hidden = false;
  }

  [mediaImage, mediaVideo].forEach((element) => {
    element.addEventListener('error', () => {
      if (element.hidden) return;
      element.hidden = true;
      showMediaStatus('File media tidak dapat ditampilkan.');
    });
  });

  async function loadMedia(version) {
    mediaVersion = version;
    mediaFiles = [];
    mediaIndex = -1;
    resetMedia();
    showMediaStatus('Memuat media…');
    try {
      const files = await Sync.loadSwitcherMedia();
      if (version !== mediaVersion) return;
      mediaFiles = files;
      if (!files.length) showMediaStatus('Belum ada media yang dimuat.');
      renderMedia();
    } catch (_) {
      if (version === mediaVersion) showMediaStatus('Media gagal dibaca.');
    }
  }

  function renderMedia() {
    if (!Sync.isMediaOnAir(state)) {
      mediaVideo.pause();
      return;
    }
    if (state.mediaVersion !== mediaVersion) {
      loadMedia(state.mediaVersion);
      return;
    }
    const item = mediaFiles[state.mediaIndex];
    if (!item) return;
    if (state.mediaIndex !== mediaIndex) {
      resetMedia();
      mediaIndex = state.mediaIndex;
      mediaUrl = URL.createObjectURL(item.file);
      const element = item.kind === 'video' ? mediaVideo : mediaImage;
      if (element === mediaImage) mediaImage.alt = item.file.name;
      element.src = mediaUrl;
      element.hidden = false;
      mediaStatus.hidden = true;
    }
    syncMediaVideo();
  }

  function syncMediaVideo() {
    if (mediaVideo.hidden || !mediaVideo.readyState || !Sync.isMediaOnAir(state)) return;
    const position = Math.min(mediaVideo.duration, Sync.computeMediaPosition(state));
    const shouldPlay = state.mediaPlaying && position < mediaVideo.duration;
    if (!shouldPlay && !mediaVideo.paused) mediaVideo.pause();
    const tolerance = shouldPlay && !mediaVideo.paused ? 0.3 : 0.02;
    if (Number.isFinite(position) && !mediaVideo.seeking && Math.abs(mediaVideo.currentTime - position) > tolerance) {
      mediaVideo.currentTime = position;
    }
    if (shouldPlay && mediaVideo.paused) {
      mediaVideo.muted = true;
      mediaVideo.play().catch(() => {});
    }
  }

  mediaVideo.addEventListener('loadedmetadata', syncMediaVideo);
  document.addEventListener('visibilitychange', syncMediaVideo);
  setInterval(syncMediaVideo, 500);

  let deckSlides = [];
  let requestedDeckVersion;
  let deckLoad;
  let activeBuffer = 'a';
  let lastDeckIndex = -1;
  let deckRenderId = 0;

  function ensureDeckLoaded(version) {
    if (version !== requestedDeckVersion) {
      requestedDeckVersion = version;
      deckLoad = Sync.loadDeckSlides().catch(() => []).then((slides) => {
        if (version !== requestedDeckVersion) return;
        deckSlides = slides;
        lastDeckIndex = -1;
      });
    }
    return deckLoad;
  }

  async function renderDeckSlide() {
    const version = state.deckVersion || 0;
    await ensureDeckLoaded(version);
    if (state.screenMode !== 'deck' || version !== requestedDeckVersion) return;
    if (!deckSlides.length) {
      deckEmptyMsg.textContent = 'Belum ada materi slide yang dimuat di Operator Panel.';
      deckEmptyMsg.classList.remove('hidden');
      deckBadge.classList.add('hidden');
      deckImgA.classList.remove('active');
      deckImgB.classList.remove('active');
      return;
    }

    const idx = Math.max(0, Math.min(deckSlides.length - 1, state.deckSlideIndex || 0));
    if (idx === lastDeckIndex) return;
    lastDeckIndex = idx;
    const renderId = ++deckRenderId;

    const nextImg = activeBuffer === 'a' ? deckImgB : deckImgA;
    const prevImg = activeBuffer === 'a' ? deckImgA : deckImgB;

    nextImg.src = deckSlides[idx];
    try {
      await nextImg.decode();
    } catch (_) {
      if (renderId === deckRenderId && version === requestedDeckVersion && !prevImg.classList.contains('active')) {
        deckEmptyMsg.textContent = 'Slide tidak dapat ditampilkan.';
        deckEmptyMsg.classList.remove('hidden');
      }
      return;
    }
    if (renderId !== deckRenderId || version !== requestedDeckVersion) return;

    deckEmptyMsg.classList.add('hidden');
    deckBadge.textContent = `SLIDE ${idx + 1} / ${deckSlides.length}`;
    deckBadge.classList.remove('hidden');
    // Force reflow for smooth transition
    void nextImg.offsetWidth;
    nextImg.classList.add('active');
    prevImg.classList.remove('active');
    activeBuffer = activeBuffer === 'a' ? 'b' : 'a';

    // Preload next slide for instant zero-lag clicker response
    if (deckSlides[idx + 1]) {
      const preload = new Image();
      preload.src = deckSlides[idx + 1];
    }
  }

  const liveClockEl = document.getElementById('live-clock');
  const liveDateEl = document.getElementById('live-date');

  const countdownEl = document.getElementById('countdown-display');
  const timerBarFill = document.getElementById('timer-bar-fill');
  const timerStatusText = document.getElementById('timer-status-text');

  const agendaListEl = document.querySelector('.agenda-list');
  const speakerCards = document.getElementById('speaker-cards');

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  }

  function renderRundown(rundown, upcoming) {
    agendaListEl.innerHTML = rundown.map((item) => {
      const isDone = item.status === 'done';
      const isActive = item.status === 'active';
      const isNext = item === upcoming;
      const cls = isDone ? 'done' : (isActive ? 'active-break' : (isNext ? 'next' : ''));
      const badge = isDone
        ? '<span class="badge-done">SELESAI</span>'
        : isActive
          ? '<span class="badge-live">SEKARANG</span>'
          : isNext
            ? '<span class="badge-next">BERIKUTNYA</span>'
            : '<span class="badge-queue">TERJADWAL</span>';
      return `
        <div class="agenda-item ${cls}">
          <div class="ag-time mono-num">${escapeHtml(item.time)}</div>
          <div class="ag-status">${badge}</div>
          <div class="ag-content">
            <div class="ag-title">${escapeHtml(item.title)}</div>
            <div class="ag-sub">${escapeHtml([item.speaker, item.room, item.sub].filter(Boolean).join(' • '))}</div>
          </div>
        </div>
      `;
    }).join('') || '<p class="slide-data-status">Rundown belum diisi.</p>';
  }

  function renderEventInfo() {
    const rundown = Array.isArray(state.rundown) ? state.rundown : [];
    const activeIndex = rundown.findIndex((item) => item.status === 'active');
    const upcoming = rundown.slice(activeIndex + 1).find((item) => item.status === 'queued');
    const nextTitle = state.nextSessionTitle || upcoming?.title;
    const matchingSession = !state.nextSessionTitle || state.nextSessionTitle === upcoming?.title ? upcoming : null;
    const nextSpeaker = state.nextSpeaker || matchingSession?.speaker || '';
    const nextRoom = state.nextRoom || matchingSession?.room || '';

    eventTitleDisplay.textContent = state.eventTitle;
    statusBadgeText.textContent = state.statusBadge || 'Informasi Acara';
    nextSessionTitleEl.textContent = nextTitle || 'Agenda berikutnya belum diisi.';
    nextSpeakerDisplay.textContent = nextSpeaker;
    nextRoomDisplay.textContent = nextRoom;
    nextSessionMeta.hidden = !nextSpeaker && !nextRoom;
    nextSpeakerDetail.hidden = !nextSpeaker;
    nextRoomDisplay.hidden = !nextRoom;

    wifiCard.hidden = !state.wifiName;
    wifiPassDetail.hidden = !state.wifiPass;
    wifiNameDisplay.textContent = state.wifiName;
    wifiPassDisplay.textContent = state.wifiPass;
    slidoCard.hidden = qaCodeBox.hidden = qaInstructions.hidden = !state.slidoCode;
    qaUnconfigured.hidden = !!state.slidoCode;
    slidoCodeDisplay.textContent = qaSlidoCode.textContent = state.slidoCode;

    renderRundown(rundown, upcoming);
    const sessions = rundown.filter((item) => item.speaker);
    if (nextSpeaker && !sessions.some((item) => item.speaker === nextSpeaker && item.title === nextTitle)) {
      sessions.unshift({ speaker: nextSpeaker, title: nextTitle, time: matchingSession?.time });
    }
    speakerCards.innerHTML = sessions.map((item) => {
      const featured = item.speaker === nextSpeaker && item.title === nextTitle;
      const initials = item.speaker.trim().split(/\s+/).slice(0, 2).map((part) => part[0]).join('').toUpperCase();
      return `
        <div class="speaker-card${featured ? ' featured' : ''}">
          <div class="sp-avatar${featured ? ' accent' : ''}" aria-hidden="true">${escapeHtml(initials)}</div>
          <div class="sp-info">
            ${item.time ? `<div class="sp-role">${escapeHtml(item.time)} WIB</div>` : ''}
            <div class="sp-name">${escapeHtml(item.speaker)}</div>
            ${item.title ? `<div class="sp-bio">${escapeHtml(item.title)}</div>` : ''}
          </div>
        </div>
      `;
    }).join('') || '<p class="slide-data-status">Daftar pembicara belum diisi.</p>';
  }

  // Build slide dots
  if (slideDotsEl) {
    slides.forEach((_, idx) => {
      const dot = document.createElement('button');
      dot.className = 'dot-btn' + (idx === 0 ? ' active' : '');
      dot.setAttribute('aria-label', `Slide ${idx + 1}`);
      dot.addEventListener('click', () => Sync.saveState({ currentSlide: idx }));
      slideDotsEl.appendChild(dot);
    });
  }

  // --- APPLY SYNCED STATE TO PRESENTATION ---
  let slideElapsedMs = 0;
  let lastSyncedSlide = state.currentSlide;

  function applyState(nextState) {
    const videoStarted = nextState.mediaPlaying && !state.mediaPlaying;
    state = nextState;

    renderEventInfo();
    renderMarketWatchlist();

    // Announcement + Blink
    announcementBanner.classList.toggle('hidden', !state.announcementActive || !state.announcementText);
    announcementBanner.classList.remove('blink-slow', 'blink-normal', 'blink-fast');
    if (state.announcementActive && state.announcementBlink) {
      const spd = state.announcementBlinkSpeed || 'normal';
      announcementBanner.classList.add(`blink-${spd}`);
    }
    announcementText.textContent = state.announcementText;

    // Blackout / Standby
    blackoutOverlay.classList.toggle('hidden', state.screenMode !== 'blackout');
    blackoutTitle.textContent = state.eventTitle;

    // PowerPoint / Slide Deck Mode
    const isDeck = state.screenMode === 'deck';
    deckOverlay.classList.toggle('hidden', !isDeck);
    deckOverlay.classList.toggle('transition-slide', state.deckTransition === 'slide');
    deckOverlay.classList.toggle('transition-instant', state.deckTransition === 'instant');
    if (isDeck) renderDeckSlide();

    // Slide index
    const idx = ((state.currentSlide % slides.length) + slides.length) % slides.length;
    if (idx !== lastSyncedSlide || videoStarted) {
      slideElapsedMs = 0;
      lastSyncedSlide = idx;
    }
    slides.forEach((s, i) => s.classList.toggle('active', i === idx));
    renderMedia();
    if (slideIndexEl) slideIndexEl.textContent = `/0.${idx + 1}`;
    if (slideDotsEl) {
      Array.from(slideDotsEl.children).forEach((d, i) => {
        d.classList.toggle('active', i === idx);
      });
    }

    if (!state.isLooping || state.mediaPlaying) {
      loopProgressFill.style.width = '0%';
    }

    renderCountdown();
  }

  // --- LIVE CLOCK (WIB) ---
  const DAYS_ID = ['MIN', 'SEN', 'SEL', 'RAB', 'KAM', 'JUM', 'SAB'];
  const MONTHS_ID = ['JAN', 'FEB', 'MAR', 'APR', 'MEI', 'JUN', 'JUL', 'AGU', 'SEP', 'OKT', 'NOV', 'DES'];

  function updateClock() {
    if (!liveClockEl && !liveDateEl) return;
    const now = new Date();
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    const ss = String(now.getSeconds()).padStart(2, '0');
    if (liveClockEl) liveClockEl.textContent = `${hh}:${mm}:${ss} WIB`;

    const dayName = DAYS_ID[now.getDay()];
    const dateNum = String(now.getDate()).padStart(2, '0');
    const monthName = MONTHS_ID[now.getMonth()];
    if (liveDateEl) liveDateEl.textContent = `${dayName}, ${dateNum} ${monthName} ${now.getFullYear()}`;
  }
  updateClock();
  setInterval(updateClock, 1000);

  // --- COUNTDOWN RENDERER ---
  function renderCountdown() {
    const remainingSec = Sync.computeEffectiveRemaining(state);
    const mins = Math.floor(remainingSec / 60);
    const secs = remainingSec % 60;
    countdownEl.textContent = `${String(mins).padStart(2, '0')}:${String(secs).padStart(2, '0')}`;

    const pct = state.timerTotalSec > 0 ? (remainingSec / state.timerTotalSec) * 100 : 0;
    timerBarFill.style.width = `${Math.max(0, Math.min(100, pct))}%`;

    countdownEl.classList.toggle('urgent', remainingSec <= 60 && remainingSec > 0);
    timerStatusText.textContent = remainingSec === 0 ? 'TIME UP' : (state.timerRunning ? 'RUNNING' : 'PAUSED');
    timerStatusText.classList.toggle('paused', !state.timerRunning);
  }
  setInterval(renderCountdown, 500);

  // --- AUTO-LOOP ENGINE ---
  const TICK_MS = 100;
  setInterval(() => {
    if (!state.isLooping || state.screenMode === 'blackout' || state.mediaPlaying) return;
    const durationMs = Math.max(5, Number(state.slideDurationSec) || 12) * 1000;
    slideElapsedMs += TICK_MS;
    const pct = Math.min(100, (slideElapsedMs / durationMs) * 100);
    loopProgressFill.style.width = `${pct}%`;

    if (slideElapsedMs >= durationMs) {
      slideElapsedMs = 0;
      if (!isPreview) {
        const nextIdx = (state.currentSlide + 1) % slides.length;
        Sync.saveState({ currentSlide: nextIdx });
      }
    }
  }, TICK_MS);

  // --- MARKET WATCHLIST ---
  const marketWatchlist = document.getElementById('market-watchlist');
  const marketStatus = document.getElementById('market-status');
  let renderedMarketInstruments = '';
  let marketRequest;

  function renderMarketWatchlist() {
    const listKey = JSON.stringify(state.marketInstruments);
    if (listKey === renderedMarketInstruments) return;
    renderedMarketInstruments = listKey;
    loadMarketWatchlist();
  }

  async function loadMarketWatchlist() {
    marketRequest?.abort();
    marketRequest = undefined;
    marketWatchlist.querySelector('iframe')?.remove();
    marketStatus.hidden = false;
    const instruments = state.marketInstruments;
    if (!instruments.length) {
      marketStatus.textContent = 'Belum ada instrumen. Tambahkan instrumen dari panel operator.';
      return;
    }
    if (!navigator.onLine) {
      marketStatus.textContent = 'Data pasar memerlukan koneksi internet.';
      return;
    }

    const request = new AbortController();
    marketRequest = request;
    marketStatus.textContent = 'Memuat data pasar…';
    const marketUrl = new URL('https://s.tradingview.com/embed-widget/market-overview/?locale=id');
    marketUrl.hash = encodeURIComponent(JSON.stringify({
      colorTheme: 'dark',
      dateRange: '1M',
      showChart: true,
      showSymbolLogo: true,
      tabs: [{
        title: 'Watchlist',
        symbols: instruments.map(({ symbol, label }) => ({ s: symbol, d: label || '' })),
      }],
    }));
    const timeout = setTimeout(() => request.abort(), 8000);
    try {
      await fetch(marketUrl, { mode: 'no-cors', credentials: 'omit', signal: request.signal });
      if (marketRequest !== request || request.signal.aborted) return;
      const frame = document.createElement('iframe');
      frame.title = 'Kutipan pasar dari TradingView';
      frame.referrerPolicy = 'no-referrer';
      frame.addEventListener('load', () => {
        if (marketRequest === request && frame.isConnected) marketStatus.hidden = true;
      }, { once: true });
      frame.src = marketUrl.href;
      marketWatchlist.appendChild(frame);
    } catch (_) {
      if (marketRequest === request && navigator.onLine) {
        marketStatus.textContent = 'Data TradingView belum dapat dimuat. Coba muat ulang halaman.';
      }
    } finally {
      clearTimeout(timeout);
    }
  }

  window.addEventListener('online', loadMarketWatchlist);
  window.addEventListener('offline', loadMarketWatchlist);

  // Subscribe to dual-screen sync
  Sync.subscribe(applyState);

  // Keyboard shortcuts on Presentation Screen
  window.addEventListener('keydown', (e) => {
    if (e.key.toLowerCase() === 'f') {
      if (!document.fullscreenElement) {
        document.documentElement.requestFullscreen().catch(() => {});
      } else {
        document.exitFullscreen().catch(() => {});
      }
    } else if (e.key.toLowerCase() === 'o') {
      window.open('operator.html', 'OperatorControlPanel');
    } else if (e.key === 'ArrowRight' || e.key === 'PageDown') {
      if (state.screenMode === 'deck' && deckSlides.length) {
        const nextDeck = Math.min(deckSlides.length - 1, (state.deckSlideIndex || 0) + 1);
        Sync.saveState({ deckSlideIndex: nextDeck });
      } else {
        Sync.saveState({ currentSlide: (state.currentSlide + 1) % slides.length });
      }
    } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
      if (state.screenMode === 'deck' && deckSlides.length) {
        const prevDeck = Math.max(0, (state.deckSlideIndex || 0) - 1);
        Sync.saveState({ deckSlideIndex: prevDeck });
      } else {
        Sync.saveState({ currentSlide: (state.currentSlide - 1 + slides.length) % slides.length });
      }
    }
  });
})();
