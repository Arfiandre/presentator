(() => {
  'use strict';

  const Sync = window.SeminarSync;
  const TOTAL_SLIDES = 5;
  let state = Sync.loadState();
  let cachedDeckUrls = [];

  // DOM
  const opClock = document.getElementById('op-clock');
  const btnOpenPresentation = document.getElementById('btn-open-presentation');
  const programFrame = document.getElementById('program-frame');
  const previewIframe = document.getElementById('preview-iframe');
  const monitorSlideIdx = document.getElementById('monitor-slide-idx');
  const marketInstrumentForm = document.getElementById('market-instrument-form');
  const marketInstrumentSymbol = document.getElementById('market-instrument-symbol');
  const marketInstrumentLabel = document.getElementById('market-instrument-label');
  const marketInstrumentList = document.getElementById('market-instrument-list');
  const marketInstrumentStatus = document.getElementById('market-instrument-status');
  let renderedMarketInstruments = '';

  const btnPrev = document.getElementById('btn-prev');
  const btnNext = document.getElementById('btn-next');
  const btnLoopToggle = document.getElementById('btn-loop-toggle');
  const btnModeNormal = document.getElementById('btn-mode-normal');
  const btnModeDeck = document.getElementById('btn-mode-deck');
  const btnModeBlackout = document.getElementById('btn-mode-blackout');
  const slidePicks = Array.from(document.querySelectorAll('.slide-pick'));
  const inputSwitcherFolder = document.getElementById('input-switcher-folder');
  const btnSwitcherFolder = document.getElementById('btn-switcher-folder');
  const switcherFileSelect = document.getElementById('switcher-media-file');
  const switcherMediaStatus = document.getElementById('switcher-media-status');
  const switcherPlayer = document.getElementById('switcher-audio-player');
  const switcherVideoControls = document.getElementById('switcher-video-controls');
  const btnSwitcherPlay = document.getElementById('btn-switcher-play');
  const btnSwitcherLoop = document.getElementById('btn-switcher-loop');
  const btnSwitcherMute = document.getElementById('btn-switcher-mute');
  const switcherSeek = document.getElementById('switcher-video-seek');
  const switcherPosition = document.getElementById('switcher-video-position');
  const switcherDuration = document.getElementById('switcher-video-duration');
  const switcherVolume = document.getElementById('switcher-video-volume');
  const switcherVolumeLabel = document.getElementById('switcher-video-volume-label');
  let loadedMediaVersion = -1;
  let switcherFiles = [];
  let switcherVideoFile = null;
  let switcherVideoUrl = '';
  let autoplayVideoFile = null;

  // PowerPoint / Deck DOM
  const selectDeckTransition = document.getElementById('select-deck-transition');
  const btnDeckClear = document.getElementById('btn-deck-clear');
  const deckDropzone = document.getElementById('deck-dropzone');
  const inputDeckFolder = document.getElementById('input-deck-folder');
  const inputDeckFiles = document.getElementById('input-deck-files');
  const btnDeckFolder = document.getElementById('btn-deck-folder');
  const btnDeckBrowse = document.getElementById('btn-deck-browse');
  const deckFolderList = document.getElementById('deck-folder-list');
  const deckStatusLine = document.getElementById('deck-status-line');
  const deckControlsArea = document.getElementById('deck-controls-area');
  const btnDeckPrev = document.getElementById('btn-deck-prev');
  const btnDeckNext = document.getElementById('btn-deck-next');
  const btnDeckGolive = document.getElementById('btn-deck-golive');
  const opDeckCounter = document.getElementById('op-deck-counter');
  const deckThumbStrip = document.getElementById('deck-thumb-strip');

  const opCountdown = document.getElementById('op-countdown');
  const opTimerStatus = document.getElementById('op-timer-status');
  const btnTimerToggle = document.getElementById('btn-timer-toggle');
  const btnTimerReset = document.getElementById('btn-timer-reset');
  const btnTimerMinus = document.getElementById('btn-timer-minus');
  const btnTimerPlus = document.getElementById('btn-timer-plus');
  const presetBtns = Array.from(document.querySelectorAll('.btn-preset'));
  const inputCustomMin = document.getElementById('input-custom-min');
  const btnSetCustomMin = document.getElementById('btn-set-custom-min');

  const btnToggleAnn = document.getElementById('btn-toggle-ann');
  const inputAnnText = document.getElementById('input-ann-text');
  const btnPushAnn = document.getElementById('btn-push-ann');
  const chkAnnBlink = document.getElementById('chk-ann-blink');
  const selectAnnSpeed = document.getElementById('select-ann-speed');

  // Rundown & Time Keeper DOM
  const tkActiveLabel = document.getElementById('tk-active-label');
  const btnRdAddToggle = document.getElementById('btn-rd-add-toggle');
  const rdForm = document.getElementById('rd-form');
  const rdInStart = document.getElementById('rd-in-start');
  const rdInDur = document.getElementById('rd-in-dur');
  const rdEndPreview = document.getElementById('rd-end-preview');
  const rdInTitle = document.getElementById('rd-in-title');
  const rdInSub = document.getElementById('rd-in-sub');
  const rdInSpeaker = document.getElementById('rd-in-speaker');
  const rdInRoom = document.getElementById('rd-in-room');
  const rdInDeck = document.getElementById('rd-in-deck');
  const btnRdCancel = document.getElementById('btn-rd-cancel');
  const btnRdSave = document.getElementById('btn-rd-save');
  const opRundownList = document.getElementById('op-rundown-list');
  let editingRdId = null;

  const btnApplyText = document.getElementById('btn-apply-text');
  const statusChips = Array.from(document.querySelectorAll('.btn-chip'));
  const inputEventTitle = document.getElementById('input-event-title');
  const inputStatusBadge = document.getElementById('input-status-badge');
  const inputNextSession = document.getElementById('input-next-session');
  const inputNextSpeaker = document.getElementById('input-next-speaker');
  const inputNextRoom = document.getElementById('input-next-room');
  const inputWifiName = document.getElementById('input-wifi-name');
  const inputWifiPass = document.getElementById('input-wifi-pass');
  const inputSlidoCode = document.getElementById('input-slido-code');
  const inputSlideDuration = document.getElementById('input-slide-duration');

  // Scale 1920x1080 iframe to fit .program-frame
  function resizePreviewIframe() {
    const rect = programFrame.getBoundingClientRect();
    const scale = rect.width / 1920;
    previewIframe.style.transform = `scale(${scale})`;
  }
  window.addEventListener('resize', resizePreviewIframe);
  resizePreviewIframe();

  // Live Clock
  function updateClock() {
    const d = new Date();
    opClock.textContent = d.toTimeString().slice(0, 8) + ' WIB';
  }
  updateClock();
  setInterval(updateClock, 1000);

  // Open Presentation Window
  btnOpenPresentation.addEventListener('click', () => {
    window.open('index.html', 'PresentationDisplay', 'width=1280,height=720');
  });

  // Populate text inputs once on load (so typing isn't overwritten by timer ticks)
  function populateInputs(s) {
    inputEventTitle.value = s.eventTitle;
    inputStatusBadge.value = s.statusBadge;
    inputNextSession.value = s.nextSessionTitle;
    inputNextSpeaker.value = s.nextSpeaker;
    inputNextRoom.value = s.nextRoom;
    inputWifiName.value = s.wifiName;
    inputWifiPass.value = s.wifiPass;
    inputSlidoCode.value = s.slidoCode;
    inputSlideDuration.value = s.slideDurationSec;
    inputAnnText.value = s.announcementText;
  }
  populateInputs(state);

  // Render synced state
  function renderState(next) {
    state = next;

    monitorSlideIdx.textContent = `/0.${state.currentSlide + 1}`;
    slidePicks.forEach((b, i) => b.classList.toggle('active', i === state.currentSlide));
    renderMarketInstruments(state.marketInstruments);
    if (state.mediaVersion !== loadedMediaVersion) loadSwitcherFiles(state.mediaVersion);
    switcherFileSelect.value = switcherFiles.length ? String(state.mediaIndex) : '';
    renderSwitcherPlayer();

    btnLoopToggle.textContent = state.isLooping ? '⏸ Auto-Loop: ON' : '▶ Auto-Loop: OFF';
    btnLoopToggle.classList.toggle('active-yellow', state.isLooping);

    btnModeNormal.classList.toggle('active-green', state.screenMode === 'normal');
    btnModeDeck.classList.toggle('active-yellow', state.screenMode === 'deck');
    btnModeBlackout.classList.toggle('active-red', state.screenMode === 'blackout');

    selectDeckTransition.value = state.deckTransition || 'fade';
    updateDeckActiveThumb();

    btnToggleAnn.textContent = state.announcementActive ? 'ON' : 'OFF';
    btnToggleAnn.className = state.announcementActive ? 'btn-toggle-on' : 'btn-toggle-off';
    chkAnnBlink.checked = state.announcementBlink !== false;
    selectAnnSpeed.value = state.announcementBlinkSpeed || 'normal';

    renderRundownList();
    renderCountdown();
  }

  function renderCountdown() {
    const rem = Sync.computeEffectiveRemaining(state);
    const m = String(Math.floor(rem / 60)).padStart(2, '0');
    const s = String(rem % 60).padStart(2, '0');
    opCountdown.textContent = `${m}:${s}`;
    opTimerStatus.textContent = rem === 0 ? 'TIME UP' : (state.timerRunning ? 'RUNNING' : 'PAUSED');
    opTimerStatus.classList.toggle('paused', !state.timerRunning);
    btnTimerToggle.textContent = state.timerRunning ? '⏸ Pause' : '▶ Start';
  }
  setInterval(renderCountdown, 500);

  Sync.subscribe(renderState);

  function renderMarketInstruments(instruments) {
    const listKey = JSON.stringify(instruments);
    if (listKey === renderedMarketInstruments) return;
    renderedMarketInstruments = listKey;
    marketInstrumentList.replaceChildren();
    if (!instruments.length) {
      const empty = document.createElement('li');
      empty.className = 'switcher-media-status';
      empty.textContent = 'Belum ada instrumen dalam watchlist.';
      marketInstrumentList.appendChild(empty);
      return;
    }

    instruments.forEach(({ symbol, label }, index) => {
      const row = document.createElement('li');
      row.className = 'market-instrument-row';
      row.dataset.symbol = symbol;
      const info = document.createElement('div');
      info.className = 'rd-info';
      const symbolText = document.createElement('div');
      symbolText.className = 'rd-title mono-num';
      symbolText.textContent = symbol;
      info.appendChild(symbolText);
      if (label) {
        const labelText = document.createElement('div');
        labelText.className = 'rd-sub';
        labelText.textContent = label;
        info.appendChild(labelText);
      }

      const controls = document.createElement('div');
      controls.className = 'rd-actions';
      [
        { action: 'up', text: '▲', title: 'Geser ke atas', disabled: index === 0 },
        { action: 'down', text: '▼', title: 'Geser ke bawah', disabled: index === instruments.length - 1 },
        { action: 'delete', text: '✕', title: 'Hapus', disabled: false },
      ].forEach(({ action, text, title, disabled }) => {
        const button = document.createElement('button');
        button.type = 'button';
        button.className = action === 'delete' ? 'rd-btn del' : 'rd-btn';
        button.dataset.action = action;
        button.textContent = text;
        button.title = title;
        button.setAttribute('aria-label', `${title} ${symbol}`);
        button.disabled = disabled;
        controls.appendChild(button);
      });
      row.append(info, controls);
      marketInstrumentList.appendChild(row);
    });
  }

  marketInstrumentForm.addEventListener('submit', (event) => {
    event.preventDefault();
    const symbol = marketInstrumentSymbol.value.trim().toUpperCase();
    const label = marketInstrumentLabel.value.trim();
    const instruments = Sync.loadState().marketInstruments;
    if (!/^[A-Z0-9_-]+:[^\s:<>\\]+$/.test(symbol)) {
      marketInstrumentStatus.textContent = 'Gunakan format BURSA:SIMBOL, misalnya IDX:BBCA.';
      marketInstrumentSymbol.focus();
      return;
    }
    if (instruments.some((item) => item.symbol === symbol)) {
      marketInstrumentStatus.textContent = `${symbol} sudah ada dalam watchlist.`;
      marketInstrumentSymbol.focus();
      return;
    }
    Sync.saveState({ marketInstruments: [...instruments, { symbol, label }] });
    marketInstrumentForm.reset();
    marketInstrumentStatus.textContent = `${symbol} ditambahkan.`;
    marketInstrumentSymbol.focus();
  });

  marketInstrumentList.addEventListener('click', (event) => {
    const button = event.target.closest('button[data-action]');
    if (!button || button.disabled) return;
    const symbol = button.closest('li').dataset.symbol;
    const action = button.dataset.action;
    const instruments = [...Sync.loadState().marketInstruments];
    const index = instruments.findIndex((item) => item.symbol === symbol);
    if (index === -1) return;

    let targetIndex = index;
    if (action === 'delete') {
      instruments.splice(index, 1);
      targetIndex = Math.min(index, instruments.length - 1);
      marketInstrumentStatus.textContent = `${symbol} dihapus.`;
    } else {
      targetIndex += action === 'up' ? -1 : 1;
      if (targetIndex < 0 || targetIndex >= instruments.length) return;
      [instruments[index], instruments[targetIndex]] = [instruments[targetIndex], instruments[index]];
      marketInstrumentStatus.textContent = `${symbol} dipindahkan ke urutan ${targetIndex + 1}.`;
    }

    Sync.saveState({ marketInstruments: instruments });
    const row = marketInstrumentList.children[targetIndex];
    const focusTarget = row?.querySelector(`button[data-action="${action}"]:enabled`) || row?.querySelector('button:enabled');
    (focusTarget || marketInstrumentSymbol).focus();
  });

  // Transport & Slide Switcher
  btnPrev.addEventListener('click', () => {
    Sync.saveState({ currentSlide: (state.currentSlide - 1 + TOTAL_SLIDES) % TOTAL_SLIDES });
  });
  btnNext.addEventListener('click', () => {
    Sync.saveState({ currentSlide: (state.currentSlide + 1) % TOTAL_SLIDES });
  });
  btnLoopToggle.addEventListener('click', () => {
    Sync.saveState({ isLooping: !state.isLooping });
  });
  btnModeNormal.addEventListener('click', () => {
    Sync.saveState({ screenMode: 'normal' });
  });
  btnModeDeck.addEventListener('click', () => {
    Sync.saveState({ screenMode: 'deck' });
  });
  btnModeBlackout.addEventListener('click', () => {
    Sync.saveState({ screenMode: 'blackout' });
  });

  async function loadSwitcherFiles(version) {
    loadedMediaVersion = version;
    switcherFiles = [];
    switcherFileSelect.disabled = true;
    try {
      const files = await Sync.loadSwitcherMedia();
      if (version !== loadedMediaVersion) return;
      switcherFiles = files;
      switcherFileSelect.replaceChildren();
      files.forEach(({ path }, index) => switcherFileSelect.add(new Option(path, index)));
      if (!files.length) switcherFileSelect.add(new Option('Belum ada media', ''));
      switcherFileSelect.disabled = !files.length;
      switcherFileSelect.value = files.length ? String(state.mediaIndex) : '';
      switcherMediaStatus.textContent = !files.length && version
        ? 'Folder tidak berisi gambar atau video yang didukung.'
        : '';
      renderSwitcherPlayer();
    } catch (_) {
      if (version === loadedMediaVersion) {
        switcherMediaStatus.textContent = 'Media gagal dibaca. Pilih kembali folder switcher/.';
      }
    }
  }

  function showSwitcherMedia(mediaIndex, mediaVersion = state.mediaVersion) {
    const next = { mediaIndex, mediaVersion, currentSlide: Sync.MEDIA_SLIDE_INDEX, screenMode: 'normal' };
    if (mediaIndex !== state.mediaIndex || mediaVersion !== state.mediaVersion) {
      Object.assign(next, { mediaPlaying: false, mediaPositionSec: 0 });
      if (mediaVersion === state.mediaVersion) switcherMediaStatus.textContent = '';
    }
    Sync.saveState(next);
  }

  function renderSwitcherPlayer() {
    const item = switcherFiles[state.mediaIndex];
    const file = item?.kind === 'video' ? item.file : null;
    if (file !== switcherVideoFile) {
      switcherPlayer.pause();
      if (switcherVideoUrl) URL.revokeObjectURL(switcherVideoUrl);
      switcherVideoFile = file;
      switcherVideoUrl = file ? URL.createObjectURL(file) : '';
      if (file) switcherPlayer.src = switcherVideoUrl;
      else switcherPlayer.removeAttribute('src');
      switcherPlayer.load();
    }
    switcherVideoControls.hidden = !file;
    btnSwitcherLoop.textContent = state.mediaLoop ? 'Loop Video ON' : 'Loop Video OFF';
    btnSwitcherLoop.setAttribute('aria-pressed', String(state.mediaLoop));
    btnSwitcherLoop.classList.toggle('active-green', state.mediaLoop);
    const nextAutoplayFile = state.mediaLoop && Sync.isMediaOnAir(state) ? file : null;
    const shouldAutoplay = nextAutoplayFile && nextAutoplayFile !== autoplayVideoFile;
    autoplayVideoFile = nextAutoplayFile;
    if (!file) return;
    if (!state.mediaPlaying && !switcherPlayer.paused) switcherPlayer.pause();
    if (switcherPlayer.readyState && switcherPlayer.paused) {
      const position = Math.min(switcherPlayer.duration, state.mediaPositionSec);
      if (Number.isFinite(position) && Math.abs(switcherPlayer.currentTime - position) > 0.02) {
        switcherPlayer.currentTime = position;
      }
    }
    updateSwitcherVideoControls();
    if (shouldAutoplay) playSwitcherVideo();
  }

  function updateSwitcherVideoControls() {
    const duration = switcherPlayer.duration;
    const position = switcherPlayer.currentTime;
    const canSeek = Number.isFinite(duration) && duration > 0;
    btnSwitcherPlay.disabled = !!switcherPlayer.error || (switcherPlayer.paused && !switcherPlayer.readyState);
    btnSwitcherPlay.textContent = switcherPlayer.paused ? '▶ Putar Video' : '⏸ Jeda Video';
    switcherSeek.disabled = !canSeek;
    switcherSeek.max = canSeek ? duration : 0;
    switcherSeek.value = position;
    switcherSeek.setAttribute('aria-valuetext', fmtTime(position));
    switcherPosition.textContent = fmtTime(position);
    switcherDuration.textContent = canSeek ? fmtTime(duration) : '--:--';
  }

  function pauseSwitcherVideo() {
    switcherPlayer.pause();
    Sync.saveState({ mediaPlaying: false, mediaPositionSec: switcherPlayer.currentTime });
  }

  function playSwitcherVideo() {
    if (!switcherVideoFile || !switcherPlayer.paused || !Sync.isMediaOnAir(state)) return;
    if (switcherPlayer.ended || switcherPlayer.currentTime >= switcherPlayer.duration) {
      switcherPlayer.currentTime = 0;
    }
    const url = switcherVideoUrl;
    switcherMediaStatus.textContent = '';
    const playback = switcherPlayer.play();
    Sync.saveState({ mediaPlaying: true, mediaPositionSec: switcherPlayer.currentTime, mediaPlaybackAt: Date.now() });
    playback.catch((error) => {
      if (error.name === 'AbortError' || url !== switcherVideoUrl || !state.mediaPlaying || !switcherPlayer.paused) return;
      pauseSwitcherVideo();
      switcherMediaStatus.textContent = error.name === 'NotAllowedError'
        ? 'Klik Putar Video untuk mengizinkan pemutaran otomatis.'
        : 'Video gagal diputar. Klik Putar Video untuk mencoba lagi.';
    });
  }

  switcherPlayer.addEventListener('loadedmetadata', renderSwitcherPlayer);
  switcherPlayer.addEventListener('playing', () => {
    if (state.mediaPlaying && !switcherPlayer.paused) {
      Sync.saveState({ mediaPositionSec: switcherPlayer.currentTime, mediaPlaybackAt: Date.now() });
    }
  });
  ['timeupdate', 'durationchange', 'play', 'pause'].forEach((event) => {
    switcherPlayer.addEventListener(event, updateSwitcherVideoControls);
  });
  switcherPlayer.addEventListener('ended', () => {
    if (!switcherPlayer.ended || !state.mediaPlaying) return;
    if (!state.mediaLoop) {
      pauseSwitcherVideo();
      return;
    }

    const nextVideo = switcherFiles.findIndex((item, index) => index > state.mediaIndex && item.kind === 'video');
    const nextIndex = nextVideo >= 0 ? nextVideo : switcherFiles.findIndex((item) => item.kind === 'video');
    if (nextIndex >= 0 && nextIndex !== state.mediaIndex) {
      Sync.saveState({ mediaIndex: nextIndex, mediaPlaying: false, mediaPositionSec: 0 });
    } else {
      playSwitcherVideo();
    }
  });
  switcherPlayer.addEventListener('error', () => {
    if (!switcherVideoFile) return;
    if (state.mediaPlaying) pauseSwitcherVideo();
    switcherMediaStatus.textContent = 'Video tidak dapat diputar.';
    updateSwitcherVideoControls();
  });
  window.addEventListener('pagehide', () => {
    if (!switcherPlayer.paused) pauseSwitcherVideo();
  });

  btnSwitcherPlay.addEventListener('click', () => {
    if (!switcherPlayer.paused) {
      pauseSwitcherVideo();
      return;
    }
    if (!Sync.isMediaOnAir(state)) showSwitcherMedia(state.mediaIndex);
    playSwitcherVideo();
  });
  btnSwitcherLoop.addEventListener('click', () => Sync.saveState({ mediaLoop: !state.mediaLoop }));
  switcherSeek.addEventListener('input', () => {
    const position = switcherSeek.valueAsNumber;
    switcherPlayer.currentTime = position;
    Sync.saveState({ mediaPositionSec: position, mediaPlaybackAt: Date.now() });
    updateSwitcherVideoControls();
  });
  switcherVolume.addEventListener('input', () => {
    switcherPlayer.volume = switcherVolume.valueAsNumber / 100;
    switcherVolumeLabel.textContent = `${switcherVolume.value}%`;
  });
  btnSwitcherMute.addEventListener('click', () => {
    switcherPlayer.muted = !switcherPlayer.muted;
    btnSwitcherMute.setAttribute('aria-pressed', String(switcherPlayer.muted));
    btnSwitcherMute.textContent = switcherPlayer.muted ? 'Aktifkan Suara' : 'Bisukan';
  });

  btnSwitcherFolder.addEventListener('click', () => inputSwitcherFolder.click());
  switcherFileSelect.addEventListener('change', () => showSwitcherMedia(Number(switcherFileSelect.value)));
  inputSwitcherFolder.addEventListener('change', async () => {
    const files = Array.from(inputSwitcherFolder.files, (file) => {
      const path = file.webkitRelativePath.split('/').slice(1).join('/') || file.name;
      const kind = /\.(mp4|m4v|webm|ogv)$/i.test(path) ? 'video' : 'image';
      return { file, path, kind };
    }).filter(({ path }) => /\.(jpe?g|png|gif|webp|avif|bmp|svg|mp4|m4v|webm|ogv)$/i.test(path));
    files.sort((a, b) => a.path.localeCompare(b.path, 'id', { numeric: true }));
    inputSwitcherFolder.value = '';
    btnSwitcherFolder.disabled = true;
    switcherFileSelect.disabled = true;
    switcherMediaStatus.textContent = 'Memuat media…';
    try {
      await Sync.saveSwitcherMedia(files);
      const mediaVersion = Sync.loadState().mediaVersion + 1;
      if (files.length) {
        showSwitcherMedia(0, mediaVersion);
      } else {
        Sync.saveState({ mediaIndex: 0, mediaVersion, mediaPlaying: false, mediaPositionSec: 0 });
      }
    } catch (_) {
      switcherMediaStatus.textContent = 'Media gagal dimuat. Coba pilih kembali folder switcher/.';
      switcherFileSelect.disabled = !switcherFiles.length;
    } finally {
      btnSwitcherFolder.disabled = false;
    }
  });

  // --- POWERPOINT / PDF / SLIDE DECK ENGINE ---

  function setDeckStatus(msg, show = true) {
    deckStatusLine.textContent = msg;
    deckStatusLine.classList.toggle('hidden', !show);
  }

  function updateDeckActiveThumb() {
    const total = cachedDeckUrls.length;
    if (!total) {
      deckControlsArea.classList.add('hidden');
      return;
    }
    deckControlsArea.classList.remove('hidden');
    const idx = Math.max(0, Math.min(total - 1, state.deckSlideIndex || 0));
    opDeckCounter.textContent = `SLIDE ${idx + 1} / ${total}`;
    Array.from(deckThumbStrip.children).forEach((el, i) => {
      el.classList.toggle('active', i === idx);
    });
  }

  function renderDeckThumbs() {
    deckThumbStrip.innerHTML = '';
    cachedDeckUrls.forEach((url, i) => {
      const btn = document.createElement('button');
      btn.className = 'deck-thumb' + (i === (state.deckSlideIndex || 0) ? ' active' : '');
      btn.innerHTML = `<img src="${url}" alt="Slide ${i + 1}" /><span class="deck-thumb-num">${i + 1}</span>`;
      btn.addEventListener('click', () => {
        Sync.saveState({ deckSlideIndex: i, screenMode: 'deck' });
      });
      deckThumbStrip.appendChild(btn);
    });
    updateDeckActiveThumb();
  }

  // Load existing deck from IndexedDB on startup
  Sync.loadDeckSlides().then((urls) => {
    cachedDeckUrls = urls;
    renderDeckThumbs();
  }).catch(() => {});

  function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error);
      reader.readAsDataURL(file);
    });
  }

  async function loadPdfJsLibrary() {
    if (window.pdfjsLib) return window.pdfjsLib;
    await new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
      s.onload = resolve;
      s.onerror = () => reject(new Error('Gagal memuat PDF.js (butuh koneksi internet untuk file PDF).'));
      document.head.appendChild(s);
    });
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    return window.pdfjsLib;
  }

  const powerpointSessionKey = 'seminar_powerpoint_session';
  const powerpointSessionPattern = /^([0-9]{1,5})\/([a-f0-9]{48})$/;
  let powerpointSession;

  function readPowerPointSession() {
    const launchSession = new URLSearchParams(location.hash.slice(1)).get('powerpoint');
    if (launchSession && powerpointSessionPattern.test(launchSession)) {
      powerpointSession = launchSession;
      try { localStorage.setItem(powerpointSessionKey, launchSession); } catch (_) {}
    } else {
      try { powerpointSession = localStorage.getItem(powerpointSessionKey); } catch (_) {}
    }
  }
  readPowerPointSession();
  window.addEventListener('hashchange', readPowerPointSession);

  async function renderPptxToDataUrls(file, signal) {
    const session = powerpointSessionPattern.exec(powerpointSession || '');
    if (!session) throw new Error('Jalankan Buka Operator.cmd, lalu pilih ulang file PPTX.');

    setDeckStatus('Microsoft PowerPoint sedang mengekspor slide…');
    let response;
    try {
      const url = `http://127.0.0.1:${session[1]}/render-pptx/${session[2]}`;
      response = await fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/octet-stream' },
        body: file,
        signal,
      });
    } catch (error) {
      if (signal.aborted) throw error;
      throw new Error('Perender PowerPoint belum terhubung. Jalankan Buka Operator.cmd dan pilih ulang file PPTX.');
    }
    const result = await response.json().catch(() => null);
    if (!response.ok) throw new Error(result?.error || 'PowerPoint gagal mengekspor slide.');
    if (!Array.isArray(result?.slides) || !result.slides.length) throw new Error('PowerPoint tidak menghasilkan slide.');
    return result.slides;
  }

  let deckRequest;
  let deckSave = Promise.resolve();

  function startDeckRequest() {
    deckRequest?.abort();
    deckRequest = new AbortController();
    return deckRequest.signal;
  }

  function commitDeckSlides(urls, message, signal) {
    const save = deckSave.then(async () => {
      if (signal.aborted) return false;
      await Sync.saveDeckSlides(urls);
      cachedDeckUrls = urls;
      renderDeckThumbs();
      const current = Sync.loadState();
      Sync.saveState({
        deckSlideIndex: 0,
        deckTotalSlides: urls.length,
        deckVersion: (current.deckVersion || 0) + 1,
        screenMode: urls.length ? 'deck' : current.screenMode === 'deck' ? 'normal' : current.screenMode,
      });
      if (!signal.aborted) setDeckStatus(message, !!message);
      return true;
    });
    deckSave = save.catch(() => {});
    return save;
  }

  async function processDeckFiles(fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    const pptxFile = files.find((f) => f.name.toLowerCase().endsWith('.pptx'));
    const pdfFile = files.find((f) => f.name.toLowerCase().endsWith('.pdf') || f.type === 'application/pdf');
    const imgFiles = files
      .filter((f) => f.type.startsWith('image/'))
      .sort((a, b) => a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' }));

    const signal = startDeckRequest();
    try {
      let urls = [];
      if (pptxFile) {
        urls = await renderPptxToDataUrls(pptxFile, signal);
      } else if (pdfFile) {
        setDeckStatus('Memuat pembaca PDF...');
        const pdfjs = await loadPdfJsLibrary();
        const buf = await pdfFile.arrayBuffer();
        const pdf = await pdfjs.getDocument({ data: buf }).promise;
        for (let p = 1; p <= pdf.numPages; p++) {
          if (signal.aborted) return;
          setDeckStatus(`Merender halaman PDF ${p} / ${pdf.numPages}...`);
          const page = await pdf.getPage(p);
          const viewport = page.getViewport({ scale: 1.75 });
          const canvas = document.createElement('canvas');
          canvas.width = Math.ceil(viewport.width);
          canvas.height = Math.ceil(viewport.height);
          const ctx = canvas.getContext('2d');
          await page.render({ canvasContext: ctx, viewport }).promise;
          urls.push(canvas.toDataURL('image/jpeg', 0.9));
        }
      } else if (imgFiles.length) {
        for (let i = 0; i < imgFiles.length; i++) {
          if (signal.aborted) return;
          setDeckStatus(`Memuat slide ${i + 1} / ${imgFiles.length}...`);
          urls.push(await readFileAsDataUrl(imgFiles[i]));
        }
      } else {
        setDeckStatus('Format tidak didukung. Gunakan PDF atau PNG/JPG.');
        return;
      }

      if (await commitDeckSlides(urls, `✓ ${urls.length} slide siap ditampilkan!`, signal)) return urls;
    } catch (err) {
      if (!signal.aborted) setDeckStatus(err.message || 'Gagal memproses file materi.');
    }
  }

  btnDeckBrowse.addEventListener('click', (e) => {
    e.stopPropagation();
    inputDeckFiles.click();
  });
  btnDeckFolder.addEventListener('click', (e) => {
    e.stopPropagation();
    inputDeckFolder.click();
  });
  deckDropzone.addEventListener('click', () => inputDeckFolder.click());
  inputDeckFiles.addEventListener('change', (e) => {
    const files = Array.from(e.target.files);
    inputDeckFiles.value = '';
    processDeckFiles(files);
  });

  // --- COLLECTIVE FOLDER LOADER (FOLDER: presentasi/) ---
  let folderDecks = []; // [{ name, files: File[], cachedUrls: string[] | null }]
  let activeFolderDeckIdx = -1;

  function renderFolderDeckChips() {
    if (!folderDecks.length) {
      deckFolderList.classList.add('hidden');
      deckFolderList.innerHTML = '';
      return;
    }
    deckFolderList.classList.remove('hidden');
    deckFolderList.innerHTML = '';
    folderDecks.forEach((dk, i) => {
      const b = document.createElement('button');
      b.className = 'seg-chip' + (i === activeFolderDeckIdx ? ' active' : '');
      b.textContent = dk.name;
      b.addEventListener('click', () => activateFolderDeck(i));
      deckFolderList.appendChild(b);
    });
  }

  async function activateFolderDeck(idx) {
    const dk = folderDecks[idx];
    if (!dk) return;
    activeFolderDeckIdx = idx;
    renderFolderDeckChips();

    if (dk.cachedUrls) {
      const signal = startDeckRequest();
      try {
        await commitDeckSlides(dk.cachedUrls, `✓ [${dk.name}] ${dk.cachedUrls.length} slide aktif!`, signal);
      } catch (err) {
        if (!signal.aborted) setDeckStatus(err.message || 'Gagal memuat materi yang tersimpan.');
      }
      return;
    }

    const urls = await processDeckFiles(dk.files);
    if (urls) dk.cachedUrls = urls;
  }

  inputDeckFolder.addEventListener('change', (e) => {
    const files = Array.from(e.target.files || []).filter(
      (f) =>
        f.name.toLowerCase().endsWith('.pptx') ||
        f.name.toLowerCase().endsWith('.pdf') ||
        f.type === 'application/pdf' ||
        f.type.startsWith('image/')
    );
    inputDeckFolder.value = '';
    if (!files.length) {
      setDeckStatus('Tidak ditemukan file PPTX, PDF, atau gambar di folder tersebut.');
      return;
    }

    const groups = new Map();
    files.forEach((f) => {
      const rel = f.webkitRelativePath || '';
      const parts = rel.split('/').filter(Boolean);
      let groupName = 'Utama';
      if (parts.length >= 3) {
        groupName = parts.slice(1, -1).join(' / ');
      } else if (f.name.toLowerCase().endsWith('.pptx') || f.name.toLowerCase().endsWith('.pdf') || f.type === 'application/pdf') {
        groupName = f.name.replace(/\.(pptx|pdf)$/i, '');
      }
      if (!groups.has(groupName)) groups.set(groupName, []);
      groups.get(groupName).push(f);
    });

    folderDecks = Array.from(groups.entries())
      .sort((a, b) => a[0].localeCompare(b[0], undefined, { numeric: true, sensitivity: 'base' }))
      .map(([name, grpFiles]) => ({ name, files: grpFiles, cachedUrls: null }));

    activeFolderDeckIdx = 0;
    populateRdDeckSelect(rdInDeck.value);
    renderFolderDeckChips();
    activateFolderDeck(0);
  });

  function populateRdDeckSelect(selectedVal = '') {
    if (!rdInDeck) return;
    rdInDeck.innerHTML = '<option value="">-- Tidak terhubung (Tampil Break Loop) --</option>';
    const names = folderDecks.map((d) => d.name);
    if (selectedVal && !names.includes(selectedVal)) {
      names.unshift(selectedVal);
    }
    names.forEach((name) => {
      const opt = document.createElement('option');
      opt.value = name;
      opt.textContent = `📊 ${name}`;
      rdInDeck.appendChild(opt);
    });
    rdInDeck.value = selectedVal || '';
  }

  deckDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    deckDropzone.classList.add('drag-over');
  });
  deckDropzone.addEventListener('dragleave', () => deckDropzone.classList.remove('drag-over'));
  deckDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    deckDropzone.classList.remove('drag-over');
    processDeckFiles(e.dataTransfer.files);
  });

  btnDeckPrev.addEventListener('click', () => {
    if (!cachedDeckUrls.length) return;
    const prev = Math.max(0, (state.deckSlideIndex || 0) - 1);
    Sync.saveState({ deckSlideIndex: prev, screenMode: 'deck' });
  });
  btnDeckNext.addEventListener('click', () => {
    if (!cachedDeckUrls.length) return;
    const next = Math.min(cachedDeckUrls.length - 1, (state.deckSlideIndex || 0) + 1);
    Sync.saveState({ deckSlideIndex: next, screenMode: 'deck' });
  });
  btnDeckGolive.addEventListener('click', () => {
    Sync.saveState({ screenMode: 'deck' });
  });
  selectDeckTransition.addEventListener('change', () => {
    Sync.saveState({ deckTransition: selectDeckTransition.value });
  });
  btnDeckClear.addEventListener('click', async () => {
    const signal = startDeckRequest();
    try {
      await commitDeckSlides([], '', signal);
    } catch (err) {
      if (!signal.aborted) setDeckStatus(err.message || 'Gagal menghapus materi.');
    }
  });

  // Keyboard clicker support on Operator window
  window.addEventListener('keydown', (e) => {
    const tag = document.activeElement && document.activeElement.tagName;
    if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;
    if (state.screenMode === 'deck' && cachedDeckUrls.length) {
      if (e.key === 'ArrowRight' || e.key === 'PageDown') {
        e.preventDefault();
        btnDeckNext.click();
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        btnDeckPrev.click();
      }
    }
  });
  slidePicks.forEach((btn) => {
    btn.addEventListener('click', () => {
      const index = Number(btn.dataset.slide);
      if (index !== Sync.MEDIA_SLIDE_INDEX) {
        Sync.saveState({ currentSlide: index });
      } else if (switcherFiles.length) {
        showSwitcherMedia(state.mediaIndex);
        if (state.mediaLoop) playSwitcherVideo();
      } else if (!btnSwitcherFolder.disabled) {
        inputSwitcherFolder.click();
      }
    });
  });

  // --- TIME & CASCADE HELPERS ---
  function parseHHMM(str) {
    const m = String(str || '').match(/(\d{1,2})[:.](\d{2})/);
    if (!m) return null;
    const hh = Math.min(23, Math.max(0, Number(m[1])));
    const mm = Math.min(59, Math.max(0, Number(m[2])));
    return hh * 60 + mm;
  }

  function parseTimeRange(timeStr) {
    const parts = String(timeStr || '').split(/[–—-]/);
    const startMin = parseHHMM(parts[0]);
    const endMin = parts[1] ? parseHHMM(parts[1]) : null;
    return { startMin, endMin };
  }

  function formatMinToHHMM(totalMin) {
    const norm = ((Math.round(totalMin) % 1440) + 1440) % 1440;
    const hh = String(Math.floor(norm / 60)).padStart(2, '0');
    const mm = String(norm % 60).padStart(2, '0');
    return `${hh}:${mm}`;
  }

  function recalculateRundownCascade(list, fromIndex, overrideStartMin = null) {
    const out = list.map((r) => ({ ...r }));
    if (!out.length || fromIndex < 0 || fromIndex >= out.length) return out;

    let cursorMin;
    if (overrideStartMin !== null) {
      cursorMin = overrideStartMin;
    } else if (fromIndex > 0) {
      const prevParsed = parseTimeRange(out[fromIndex - 1].time);
      cursorMin = prevParsed.endMin !== null ? prevParsed.endMin : (parseHHMM(out[fromIndex].time) ?? 540);
    } else {
      cursorMin = parseTimeRange(out[0].time).startMin ?? 540;
    }

    for (let i = fromIndex; i < out.length; i++) {
      const dur = Math.max(1, Number(out[i].durationMin) || 15);
      const endMin = cursorMin + dur;
      out[i].time = `${formatMinToHHMM(cursorMin)} – ${formatMinToHHMM(endMin)}`;
      cursorMin = endMin;
    }
    return out;
  }

  function updateRdEndPreview() {
    const startMin = parseHHMM(rdInStart.value);
    const dur = Math.max(1, Number(rdInDur.value) || 15);
    if (startMin === null) {
      rdEndPreview.textContent = 'Selesai: --:--';
    } else {
      rdEndPreview.textContent = `Selesai: ${formatMinToHHMM(startMin + dur)} (otomatis menggeser kegiatan setelahnya)`;
    }
  }
  rdInStart.addEventListener('input', updateRdEndPreview);
  rdInDur.addEventListener('input', updateRdEndPreview);

  // Timer Controls (Synced with Active Rundown Item)
  function setTimerMinutes(mins) {
    const cleanMins = Math.max(1, Math.round(mins));
    const secs = cleanMins * 60;
    presetBtns.forEach((b) => b.classList.toggle('active', Number(b.dataset.min) === cleanMins));

    const list = Array.isArray(state.rundown) ? [...state.rundown] : [];
    const activeIdx = list.findIndex((r) => r.status === 'active');
    let nextRundown = list;
    if (activeIdx !== -1) {
      list[activeIdx] = { ...list[activeIdx], durationMin: cleanMins };
      const anchorStart = parseTimeRange(list[activeIdx].time).startMin;
      nextRundown = recalculateRundownCascade(list, activeIdx, anchorStart);
    }

    Sync.saveState({
      rundown: nextRundown,
      timerTotalSec: secs,
      timerRemainingSec: secs,
      timerRunning: true,
      timerUpdatedAt: Date.now(),
    });
  }

  btnTimerToggle.addEventListener('click', () => {
    const currentRem = Sync.computeEffectiveRemaining(state);
    Sync.saveState({
      timerRemainingSec: currentRem,
      timerRunning: !state.timerRunning,
      timerUpdatedAt: Date.now(),
    });
  });

  btnTimerReset.addEventListener('click', () => {
    Sync.saveState({
      timerRemainingSec: state.timerTotalSec,
      timerRunning: true,
      timerUpdatedAt: Date.now(),
    });
  });

  function adjustTimer(deltaSec) {
    const currentRem = Sync.computeEffectiveRemaining(state);
    const nextRem = Math.max(0, currentRem + deltaSec);
    const nextTotal = Math.max(60, state.timerTotalSec + deltaSec);
    const newMins = Math.max(1, Math.round(nextTotal / 60));

    const list = Array.isArray(state.rundown) ? [...state.rundown] : [];
    const activeIdx = list.findIndex((r) => r.status === 'active');
    let nextRundown = list;
    if (activeIdx !== -1) {
      list[activeIdx] = { ...list[activeIdx], durationMin: newMins };
      const anchorStart = parseTimeRange(list[activeIdx].time).startMin;
      nextRundown = recalculateRundownCascade(list, activeIdx, anchorStart);
    }

    Sync.saveState({
      rundown: nextRundown,
      timerTotalSec: nextTotal,
      timerRemainingSec: nextRem,
      timerUpdatedAt: Date.now(),
    });
  }

  btnTimerMinus.addEventListener('click', () => adjustTimer(-60));
  btnTimerPlus.addEventListener('click', () => adjustTimer(60));

  presetBtns.forEach((btn) => {
    btn.addEventListener('click', () => setTimerMinutes(Number(btn.dataset.min)));
  });

  btnSetCustomMin.addEventListener('click', () => {
    const mins = Number(inputCustomMin.value);
    if (mins > 0) setTimerMinutes(mins);
  });

  // --- RUNDOWN & TIME KEEPER ---
  function renderRundownList() {
    const list = Array.isArray(state.rundown) ? state.rundown : [];
    const activeItem = list.find((r) => r.status === 'active');
    tkActiveLabel.textContent = activeItem ? `Aktif: ${activeItem.title} (${activeItem.durationMin || 15}m)` : 'Belum ada kegiatan aktif';

    opRundownList.innerHTML = '';
    if (!list.length) {
      opRundownList.textContent = 'Belum ada kegiatan. Tambahkan rundown acara untuk ditampilkan di layar.';
    }
    list.forEach((item, idx) => {
      const row = document.createElement('div');
      row.className = `rd-row ${item.status === 'done' ? 'done' : item.status === 'active' ? 'active' : ''}`;

      const chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.className = 'rd-check';
      chk.checked = item.status === 'done';
      chk.title = 'Centang jika kegiatan selesai';
      chk.addEventListener('change', () => {
        let timingNote = '';
        let timingStatus = '';
        if (chk.checked) {
          const parsed = parseTimeRange(item.time);
          if (parsed.endMin !== null) {
            const now = new Date();
            const nowSec = now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds();
            const endSec = parsed.endMin * 60;
            const diffSec = nowSec - endSec;
            const absMin = Math.floor(Math.abs(diffSec) / 60);
            const h = Math.floor(absMin / 60);
            const m = absMin % 60;
            const durText = h > 0 ? (m > 0 ? `${h}j ${m}m` : `${h}j`) : `${m}m`;

            if (Math.abs(diffSec) < 60) {
              timingStatus = 'ontime';
              timingNote = 'Tepat Waktu';
            } else if (diffSec < 0) {
              timingStatus = 'early';
              timingNote = `Lebih Cepat ${durText}`;
            } else {
              timingStatus = 'late';
              timingNote = `Terlambat ${durText}`;
            }
          }
        }
        const next = list.map((r) =>
          r.id === item.id
            ? { ...r, status: chk.checked ? 'done' : 'queued', timingNote, timingStatus }
            : r
        );
        Sync.saveState({ rundown: next });
      });

      const info = document.createElement('div');
      info.className = 'rd-info';
      const timingHtml =
        item.status === 'done' && item.timingNote
          ? `<span class="rd-timing-badge ${item.timingStatus || 'ontime'}">${item.timingNote}</span>`
          : '';
      const linkHtml = item.linkedDeck
        ? `<span class="rd-link-badge">📊 ${item.linkedDeck}</span>`
        : '';
      info.innerHTML = `
        <div class="rd-top">
          <span class="rd-time mono-num">${item.time}</span>
          <span class="rd-dur mono-num">${item.durationMin || 15}m</span>
          ${item.status === 'active' ? '<span class="accent-yellow">● BERJALAN</span>' : ''}
          ${linkHtml}
          ${timingHtml}
        </div>
        <div class="rd-title"></div>
        <div class="rd-sub"></div>
      `;
      info.querySelector('.rd-title').textContent = item.title;
      info.querySelector('.rd-sub').textContent = [item.speaker, item.room, item.sub].filter(Boolean).join(' • ');

      const acts = document.createElement('div');
      acts.className = 'rd-actions';

      const btnGo = document.createElement('button');
      btnGo.className = 'rd-btn go';
      btnGo.textContent = '▶';
      btnGo.title = 'Set Aktif & Mulai Time Keeper';
      btnGo.addEventListener('click', async () => {
        const next = list.map((r) => {
          if (r.id === item.id) return { ...r, status: 'active' };
          if (r.status === 'active') return { ...r, status: 'queued' };
          return r;
        });
        const mins = Math.max(1, Number(item.durationMin) || 15);
        const secs = mins * 60;
        presetBtns.forEach((b) => b.classList.toggle('active', Number(b.dataset.min) === mins));

        const targetDeck = item.linkedDeck || '';
        const deckIdx = targetDeck ? folderDecks.findIndex((d) => d.name === targetDeck) : -1;

        Sync.saveState({
          rundown: next,
          timerTotalSec: secs,
          timerRemainingSec: secs,
          timerRunning: true,
          timerUpdatedAt: Date.now(),
          ...(targetDeck ? {} : { screenMode: 'normal' }),
        });

        if (targetDeck) {
          if (deckIdx !== -1) {
            await activateFolderDeck(deckIdx);
          } else {
            setDeckStatus(`Kegiatan terhubung ke "${targetDeck}". Klik "Buka Folder presentasi/" untuk memuat file.`);
          }
        }
      });

      const btnUp = document.createElement('button');
      btnUp.className = 'rd-btn';
      btnUp.textContent = '▲';
      btnUp.title = 'Geser ke Atas';
      btnUp.disabled = idx === 0;
      btnUp.addEventListener('click', () => {
        if (idx === 0) return;
        const copy = [...list];
        const firstStart = parseTimeRange(copy[0].time).startMin ?? 540;
        [copy[idx - 1], copy[idx]] = [copy[idx], copy[idx - 1]];
        Sync.saveState({ rundown: recalculateRundownCascade(copy, 0, firstStart) });
      });

      const btnDown = document.createElement('button');
      btnDown.className = 'rd-btn';
      btnDown.textContent = '▼';
      btnDown.title = 'Geser ke Bawah';
      btnDown.disabled = idx === list.length - 1;
      btnDown.addEventListener('click', () => {
        if (idx >= list.length - 1) return;
        const copy = [...list];
        const firstStart = parseTimeRange(copy[0].time).startMin ?? 540;
        [copy[idx], copy[idx + 1]] = [copy[idx + 1], copy[idx]];
        Sync.saveState({ rundown: recalculateRundownCascade(copy, 0, firstStart) });
      });

      const btnEdit = document.createElement('button');
      btnEdit.className = 'rd-btn';
      btnEdit.textContent = '✎';
      btnEdit.title = 'Edit Kegiatan';
      btnEdit.addEventListener('click', () => {
        editingRdId = item.id;
        const parsed = parseTimeRange(item.time);
        rdInStart.value = parsed.startMin !== null ? formatMinToHHMM(parsed.startMin) : '09:00';
        rdInDur.value = item.durationMin || 15;
        rdInTitle.value = item.title;
        rdInSub.value = item.sub || '';
        rdInSpeaker.value = item.speaker || '';
        rdInRoom.value = item.room || '';
        populateRdDeckSelect(item.linkedDeck || '');
        updateRdEndPreview();
        rdForm.classList.remove('hidden');
      });

      const btnDel = document.createElement('button');
      btnDel.className = 'rd-btn del';
      btnDel.textContent = '✕';
      btnDel.title = 'Hapus Kegiatan';
      btnDel.addEventListener('click', () => {
        const firstStart = list.length ? (parseTimeRange(list[0].time).startMin ?? 540) : 540;
        const next = list.filter((r) => r.id !== item.id);
        Sync.saveState({ rundown: recalculateRundownCascade(next, 0, firstStart) });
      });

      acts.append(btnGo, btnUp, btnDown, btnEdit, btnDel);
      row.append(chk, info, acts);
      opRundownList.appendChild(row);
    });
  }

  btnRdAddToggle.addEventListener('click', () => {
    editingRdId = null;
    const list = Array.isArray(state.rundown) ? state.rundown : [];
    const lastEnd = list.length ? parseTimeRange(list[list.length - 1].time).endMin : 540;
    rdInStart.value = formatMinToHHMM(lastEnd !== null ? lastEnd : 540);
    rdInDur.value = '30';
    rdInTitle.value = '';
    rdInSub.value = '';
    rdInSpeaker.value = '';
    rdInRoom.value = '';
    populateRdDeckSelect('');
    updateRdEndPreview();
    rdForm.classList.toggle('hidden');
  });

  btnRdCancel.addEventListener('click', () => {
    editingRdId = null;
    rdForm.classList.add('hidden');
  });

  btnRdSave.addEventListener('click', () => {
    const title = rdInTitle.value.trim();
    if (!title) return;
    const startMin = parseHHMM(rdInStart.value) ?? 540;
    const sub = rdInSub.value.trim();
    const speaker = rdInSpeaker.value.trim();
    const room = rdInRoom.value.trim();
    const linkedDeck = rdInDeck ? rdInDeck.value : '';
    const durationMin = Math.max(1, Number(rdInDur.value) || 15);
    let list = Array.isArray(state.rundown) ? [...state.rundown] : [];
    let timerPatch = {};

    if (editingRdId) {
      const editIdx = list.findIndex((r) => r.id === editingRdId);
      if (editIdx !== -1) {
        const wasActive = list[editIdx].status === 'active';
        list[editIdx] = { ...list[editIdx], title, sub, speaker, room, durationMin, linkedDeck };
        list = recalculateRundownCascade(list, editIdx, startMin);
        if (wasActive) {
          const secs = durationMin * 60;
          presetBtns.forEach((b) => b.classList.toggle('active', Number(b.dataset.min) === durationMin));
          timerPatch = {
            timerTotalSec: secs,
            timerRemainingSec: secs,
            timerRunning: true,
            timerUpdatedAt: Date.now(),
          };
        }
      }
    } else {
      const newIdx = list.length;
      list.push({
        id: 'rd_' + Date.now(),
        time: `${formatMinToHHMM(startMin)} – ${formatMinToHHMM(startMin + durationMin)}`,
        title,
        sub,
        speaker,
        room,
        durationMin,
        linkedDeck,
        status: 'queued',
      });
      list = recalculateRundownCascade(list, newIdx, startMin);
    }

    Sync.saveState({ rundown: list, ...timerPatch });
    editingRdId = null;
    rdForm.classList.add('hidden');
  });

  // Flash Announcement & Blink
  btnToggleAnn.addEventListener('click', () => {
    Sync.saveState({
      announcementActive: !state.announcementActive,
      announcementText: inputAnnText.value.trim() || state.announcementText,
      announcementBlink: chkAnnBlink.checked,
      announcementBlinkSpeed: selectAnnSpeed.value,
    });
  });

  btnPushAnn.addEventListener('click', () => {
    Sync.saveState({
      announcementActive: true,
      announcementText: inputAnnText.value.trim() || state.announcementText,
      announcementBlink: chkAnnBlink.checked,
      announcementBlinkSpeed: selectAnnSpeed.value,
    });
  });

  chkAnnBlink.addEventListener('change', () => {
    Sync.saveState({ announcementBlink: chkAnnBlink.checked });
  });

  selectAnnSpeed.addEventListener('change', () => {
    Sync.saveState({ announcementBlinkSpeed: selectAnnSpeed.value });
  });

  // Quick Status & Event Text
  statusChips.forEach((chip) => {
    chip.addEventListener('click', () => {
      inputStatusBadge.value = chip.dataset.badge;
      Sync.saveState({ statusBadge: chip.dataset.badge });
    });
  });

  btnApplyText.addEventListener('click', () => {
    Sync.saveState({
      eventTitle: inputEventTitle.value.trim() || Sync.DEFAULT_STATE.eventTitle,
      statusBadge: inputStatusBadge.value.trim() || Sync.DEFAULT_STATE.statusBadge,
      nextSessionTitle: inputNextSession.value.trim() || Sync.DEFAULT_STATE.nextSessionTitle,
      nextSpeaker: inputNextSpeaker.value.trim() || Sync.DEFAULT_STATE.nextSpeaker,
      nextRoom: inputNextRoom.value.trim() || Sync.DEFAULT_STATE.nextRoom,
      wifiName: inputWifiName.value.trim() || Sync.DEFAULT_STATE.wifiName,
      wifiPass: inputWifiPass.value.trim() || Sync.DEFAULT_STATE.wifiPass,
      slidoCode: inputSlidoCode.value.trim() || Sync.DEFAULT_STATE.slidoCode,
      slideDurationSec: Math.max(5, Math.min(120, Number(inputSlideDuration.value) || 12)),
    });
  });

  // --- MUSIC PLAYER (FOLDER: music/) ---
  const musicDropzone = document.getElementById('music-dropzone');
  const musicNowPlaying = document.getElementById('music-now-playing');
  const inputMusicFolder = document.getElementById('input-music-folder');
  const inputMusicFiles = document.getElementById('input-music-files');
  const btnMusicFolder = document.getElementById('btn-music-folder');
  const btnMusicFiles = document.getElementById('btn-music-files');
  const btnMusicPrev = document.getElementById('btn-music-prev');
  const btnMusicPlay = document.getElementById('btn-music-play');
  const btnMusicNext = document.getElementById('btn-music-next');
  const btnMusicFade = document.getElementById('btn-music-fade');
  const btnMusicLoop = document.getElementById('btn-music-loop');
  const inputMusicVol = document.getElementById('input-music-vol');
  const musicVolLabel = document.getElementById('music-vol-label');
  const musicTimeCur = document.getElementById('music-time-cur');
  const inputMusicSeek = document.getElementById('input-music-seek');
  const musicTimeDur = document.getElementById('music-time-dur');
  const musicPlaylistEl = document.getElementById('music-playlist');
  const musicSegmentsEl = document.getElementById('music-segments');
  const audioPlayer = document.getElementById('audio-player');

  const AUDIO_EXT_RE = /\.(mp3|wav|ogg|m4a|aac|flac|webm)$/i;
  let playlist = [];
  let trackIdx = -1;
  let activeSegment = 'ALL';
  let loopPlaylist = true;
  let targetVolume = 0.75;
  let fadeInterval = null;

  audioPlayer.volume = targetVolume;

  function fmtTime(sec) {
    if (!Number.isFinite(sec) || sec < 0) return '00:00';
    const m = String(Math.floor(sec / 60)).padStart(2, '0');
    const s = String(Math.floor(sec % 60)).padStart(2, '0');
    return `${m}:${s}`;
  }

  function getSegmentFromFile(file) {
    const rel = file.webkitRelativePath || '';
    const parts = rel.split('/').filter(Boolean);
    // e.g. "music/Coffee Break/lagu.mp3" -> "Coffee Break"
    if (parts.length >= 3) {
      return parts.slice(1, -1).join(' / ');
    }
    return 'Utama';
  }

  function getFilteredIndices() {
    const indices = [];
    playlist.forEach((tr, i) => {
      if (activeSegment === 'ALL' || tr.segment === activeSegment) {
        indices.push(i);
      }
    });
    return indices;
  }

  function renderSegments() {
    if (!playlist.length) {
      musicSegmentsEl.classList.add('hidden');
      musicSegmentsEl.innerHTML = '';
      return;
    }
    const segs = Array.from(new Set(playlist.map((t) => t.segment)));
    musicSegmentsEl.classList.remove('hidden');
    musicSegmentsEl.innerHTML = '';

    const makeChip = (label, value, count) => {
      const b = document.createElement('button');
      b.className = 'seg-chip' + (activeSegment === value ? ' active' : '');
      b.textContent = `${label} (${count})`;
      b.addEventListener('click', () => {
        activeSegment = value;
        renderSegments();
        renderPlaylist();
      });
      return b;
    };

    musicSegmentsEl.appendChild(makeChip('Semua', 'ALL', playlist.length));
    segs.forEach((seg) => {
      const cnt = playlist.filter((t) => t.segment === seg).length;
      musicSegmentsEl.appendChild(makeChip(seg, seg, cnt));
    });
  }

  function renderPlaylist() {
    renderSegments();
    if (!playlist.length) {
      musicPlaylistEl.innerHTML =
        '<div class="music-empty">Taruh file MP3/WAV/M4A di folder <b>D:\\display presentasi\\music\\</b> (subfolder = segment lagu), lalu klik <b>Buka Folder music/</b>.</div>';
      musicNowPlaying.textContent = 'Belum ada lagu dimuat';
      return;
    }
    musicPlaylistEl.innerHTML = '';
    const visibleIndices = getFilteredIndices();
    visibleIndices.forEach((i, pos) => {
      const tr = playlist[i];
      const btn = document.createElement('button');
      btn.className = 'music-track' + (i === trackIdx ? ' active' : '');
      btn.innerHTML = `
        <span class="mt-left">
          <span class="mono-num">${i === trackIdx ? '▶' : String(pos + 1).padStart(2, '0')}</span>
          <span class="mt-title"></span>
        </span>
        <span class="mt-seg-badge"></span>
      `;
      btn.querySelector('.mt-title').textContent = tr.name;
      btn.querySelector('.mt-seg-badge').textContent = tr.segment;
      btn.addEventListener('click', () => playTrack(i, true));
      musicPlaylistEl.appendChild(btn);
    });
  }

  function loadTracks(fileList, append = false) {
    const files = Array.from(fileList || [])
      .filter((f) => f.type.startsWith('audio/') || AUDIO_EXT_RE.test(f.name))
      .sort((a, b) => {
        const sa = getSegmentFromFile(a);
        const sb = getSegmentFromFile(b);
        const segCmp = sa.localeCompare(sb, undefined, { numeric: true, sensitivity: 'base' });
        if (segCmp !== 0) return segCmp;
        return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
      });

    if (!files.length) return;

    if (!append) {
      playlist.forEach((t) => URL.revokeObjectURL(t.url));
      playlist = [];
      trackIdx = -1;
      activeSegment = 'ALL';
    }

    files.forEach((f) => {
      playlist.push({
        name: f.name.replace(AUDIO_EXT_RE, ''),
        segment: getSegmentFromFile(f),
        url: URL.createObjectURL(f),
      });
    });

    if (trackIdx === -1 && playlist.length) {
      playTrack(0, false);
    } else {
      renderPlaylist();
    }
  }

  function playTrack(idx, autoStart = true) {
    if (!playlist.length) return;
    trackIdx = ((idx % playlist.length) + playlist.length) % playlist.length;
    const track = playlist[trackIdx];
    audioPlayer.src = track.url;
    audioPlayer.volume = targetVolume;
    musicNowPlaying.textContent = `[${track.segment}] ${track.name}`;
    renderPlaylist();

    if (autoStart) {
      audioPlayer.play().catch(() => {});
      btnMusicPlay.textContent = '⏸ Pause';
    } else {
      btnMusicPlay.textContent = '▶ Play';
    }
  }

  function stepSegmentTrack(dir) {
    const indices = getFilteredIndices();
    if (!indices.length) return;
    const curPos = indices.indexOf(trackIdx);
    if (curPos === -1) {
      playTrack(indices[0], true);
      return;
    }
    const nextPos = curPos + dir;
    if (nextPos >= 0 && nextPos < indices.length) {
      playTrack(indices[nextPos], true);
    } else if (loopPlaylist) {
      playTrack(dir > 0 ? indices[0] : indices[indices.length - 1], true);
    } else {
      btnMusicPlay.textContent = '▶ Play';
    }
  }

  btnMusicFolder.addEventListener('click', () => inputMusicFolder.click());
  btnMusicFiles.addEventListener('click', () => inputMusicFiles.click());
  inputMusicFolder.addEventListener('change', (e) => loadTracks(e.target.files, false));
  inputMusicFiles.addEventListener('change', (e) => loadTracks(e.target.files, true));

  musicDropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    musicDropzone.classList.add('drag-over');
  });
  musicDropzone.addEventListener('dragleave', () => musicDropzone.classList.remove('drag-over'));
  musicDropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    musicDropzone.classList.remove('drag-over');
    loadTracks(e.dataTransfer.files, playlist.length > 0);
  });

  btnMusicPlay.addEventListener('click', () => {
    if (!playlist.length) {
      inputMusicFolder.click();
      return;
    }
    clearInterval(fadeInterval);
    audioPlayer.volume = targetVolume;
    if (audioPlayer.paused) {
      audioPlayer.play().catch(() => {});
      btnMusicPlay.textContent = '⏸ Pause';
    } else {
      audioPlayer.pause();
      btnMusicPlay.textContent = '▶ Play';
    }
  });

  btnMusicPrev.addEventListener('click', () => stepSegmentTrack(-1));
  btnMusicNext.addEventListener('click', () => stepSegmentTrack(1));

  btnMusicLoop.addEventListener('click', () => {
    loopPlaylist = !loopPlaylist;
    btnMusicLoop.classList.toggle('active-green', loopPlaylist);
  });

  btnMusicFade.addEventListener('click', () => {
    if (audioPlayer.paused) return;
    clearInterval(fadeInterval);
    fadeInterval = setInterval(() => {
      if (audioPlayer.volume > 0.05) {
        audioPlayer.volume = Math.max(0, audioPlayer.volume - 0.05);
      } else {
        clearInterval(fadeInterval);
        audioPlayer.pause();
        audioPlayer.volume = targetVolume;
        btnMusicPlay.textContent = '▶ Play';
      }
    }, 75);
  });

  inputMusicVol.addEventListener('input', () => {
    clearInterval(fadeInterval);
    targetVolume = Number(inputMusicVol.value) / 100;
    audioPlayer.volume = targetVolume;
    musicVolLabel.textContent = `${inputMusicVol.value}%`;
  });

  audioPlayer.addEventListener('timeupdate', () => {
    musicTimeCur.textContent = fmtTime(audioPlayer.currentTime);
    musicTimeDur.textContent = fmtTime(audioPlayer.duration);
    if (audioPlayer.duration) {
      inputMusicSeek.value = String((audioPlayer.currentTime / audioPlayer.duration) * 100);
    }
  });

  inputMusicSeek.addEventListener('input', () => {
    if (audioPlayer.duration) {
      audioPlayer.currentTime = (Number(inputMusicSeek.value) / 100) * audioPlayer.duration;
    }
  });

  audioPlayer.addEventListener('ended', () => {
    stepSegmentTrack(1);
  });

  // --- AUDIO TABS & SOUNDBOARD (SFX ACARA) ---
  const tabMusic = document.getElementById('tab-music');
  const tabSfx = document.getElementById('tab-sfx');
  const panelMusic = document.getElementById('panel-music');
  const panelSfx = document.getElementById('panel-sfx');
  const inputSfxVol = document.getElementById('input-sfx-vol');
  const sfxVolLabel = document.getElementById('sfx-vol-label');
  const btnSfxStop = document.getElementById('btn-sfx-stop');
  const sfxPads = Array.from(document.querySelectorAll('.sfx-pad'));
  const btnSfxAdd = document.getElementById('btn-sfx-add');
  const inputSfxCustom = document.getElementById('input-sfx-custom');
  const sfxCustomList = document.getElementById('sfx-custom-list');

  tabMusic.addEventListener('click', () => {
    tabMusic.classList.add('active');
    tabSfx.classList.remove('active');
    panelMusic.classList.remove('hidden');
    panelSfx.classList.add('hidden');
  });

  tabSfx.addEventListener('click', () => {
    tabSfx.classList.add('active');
    tabMusic.classList.remove('active');
    panelSfx.classList.remove('hidden');
    panelMusic.classList.add('hidden');
  });

  let sfxCtx = null;
  let sfxMasterGain = null;
  let activeSfxAudios = [];

  function getAudioCtx() {
    if (!sfxCtx) {
      const AC = window.AudioContext || window.webkitAudioContext;
      sfxCtx = new AC();
      sfxMasterGain = sfxCtx.createGain();
      sfxMasterGain.gain.value = Number(inputSfxVol.value) / 100;
      sfxMasterGain.connect(sfxCtx.destination);
    }
    if (sfxCtx.state === 'suspended') sfxCtx.resume();
    return sfxCtx;
  }

  inputSfxVol.addEventListener('input', () => {
    const v = Number(inputSfxVol.value) / 100;
    sfxVolLabel.textContent = `${inputSfxVol.value}%`;
    if (sfxMasterGain) sfxMasterGain.gain.value = v;
    activeSfxAudios.forEach((a) => { a.volume = v; });
  });

  function stopAllSfx() {
    activeSfxAudios.forEach((a) => { a.pause(); a.currentTime = 0; });
    activeSfxAudios = [];
    if (sfxCtx) {
      sfxCtx.close().catch(() => {});
      sfxCtx = null;
      sfxMasterGain = null;
    }
  }
  btnSfxStop.addEventListener('click', stopAllSfx);

  function playSynthSfx(type) {
    const ctx = getAudioCtx();
    const now = ctx.currentTime;

    if (type === 'bell') {
      [880, 1318.5].forEach((freq, idx) => {
        const osc = ctx.createOscillator();
        const g = ctx.createGain();
        osc.type = 'sine';
        osc.frequency.setValueAtTime(freq, now + idx * 0.08);
        g.gain.setValueAtTime(0.4, now + idx * 0.08);
        g.gain.exponentialRampToValueAtTime(0.001, now + 1.3 + idx * 0.08);
        osc.connect(g).connect(sfxMasterGain);
        osc.start(now + idx * 0.08);
        osc.stop(now + 1.4 + idx * 0.08);
      });
    } else if (type === 'fanfare') {
      const notes = [523.25, 659.25, 783.99, 1046.5];
      notes.forEach((freq, i) => {
        const osc = ctx.createOscillator();
        const g = ctx.createGain();
        osc.type = 'triangle';
        const t = now + i * 0.11;
        osc.frequency.setValueAtTime(freq, t);
        g.gain.setValueAtTime(0.001, t);
        g.gain.linearRampToValueAtTime(0.35, t + 0.03);
        g.gain.exponentialRampToValueAtTime(0.001, t + (i === 3 ? 0.9 : 0.25));
        osc.connect(g).connect(sfxMasterGain);
        osc.start(t);
        osc.stop(t + 0.95);
      });
    } else if (type === 'bullish') {
      const notes = [440, 554.37, 659.25, 880, 1108.73];
      notes.forEach((freq, i) => {
        const osc = ctx.createOscillator();
        const g = ctx.createGain();
        osc.type = 'sawtooth';
        const t = now + i * 0.07;
        osc.frequency.setValueAtTime(freq, t);
        g.gain.setValueAtTime(0.18, t);
        g.gain.exponentialRampToValueAtTime(0.001, t + 0.35);
        osc.connect(g).connect(sfxMasterGain);
        osc.start(t);
        osc.stop(t + 0.4);
      });
    } else if (type === 'drumroll') {
      for (let i = 0; i < 22; i++) {
        const t = now + i * 0.06;
        const bufSize = ctx.sampleRate * 0.04;
        const buf = ctx.createBuffer(1, bufSize, ctx.sampleRate);
        const data = buf.getChannelData(0);
        for (let j = 0; j < bufSize; j++) data[j] = (Math.random() * 2 - 1) * Math.exp(-j / (bufSize * 0.4));
        const src = ctx.createBufferSource();
        src.buffer = buf;
        const g = ctx.createGain();
        g.gain.setValueAtTime(0.15 + (i / 22) * 0.3, t);
        src.connect(g).connect(sfxMasterGain);
        src.start(t);
      }
    } else if (type === 'applause') {
      const dur = 2.4;
      const bufSize = ctx.sampleRate * dur;
      const buf = ctx.createBuffer(1, bufSize, ctx.sampleRate);
      const data = buf.getChannelData(0);
      for (let j = 0; j < bufSize; j++) {
        const env = Math.sin((j / bufSize) * Math.PI);
        data[j] = (Math.random() * 2 - 1) * env * 0.55;
      }
      const src = ctx.createBufferSource();
      src.buffer = buf;
      const filter = ctx.createBiquadFilter();
      filter.type = 'bandpass';
      filter.frequency.value = 1200;
      filter.Q.value = 0.7;
      src.connect(filter).connect(sfxMasterGain);
      src.start(now);
    } else if (type === 'whoosh') {
      const dur = 0.55;
      const bufSize = ctx.sampleRate * dur;
      const buf = ctx.createBuffer(1, bufSize, ctx.sampleRate);
      const data = buf.getChannelData(0);
      for (let j = 0; j < bufSize; j++) data[j] = Math.random() * 2 - 1;
      const src = ctx.createBufferSource();
      src.buffer = buf;
      const filter = ctx.createBiquadFilter();
      filter.type = 'bandpass';
      filter.frequency.setValueAtTime(250, now);
      filter.frequency.exponentialRampToValueAtTime(2400, now + dur * 0.6);
      const g = ctx.createGain();
      g.gain.setValueAtTime(0.01, now);
      g.gain.linearRampToValueAtTime(0.45, now + dur * 0.4);
      g.gain.exponentialRampToValueAtTime(0.001, now + dur);
      src.connect(filter).connect(g).connect(sfxMasterGain);
      src.start(now);
    }
  }

  sfxPads.forEach((pad) => {
    pad.addEventListener('click', () => {
      pad.classList.add('firing');
      setTimeout(() => pad.classList.remove('firing'), 220);
      playSynthSfx(pad.dataset.sfx);
    });
  });

  btnSfxAdd.addEventListener('click', () => inputSfxCustom.click());
  inputSfxCustom.addEventListener('change', (e) => {
    Array.from(e.target.files || []).forEach((file) => {
      const url = URL.createObjectURL(file);
      const btn = document.createElement('button');
      btn.className = 'sfx-pad';
      btn.textContent = `🔊 ${file.name.replace(AUDIO_EXT_RE, '')}`;
      btn.addEventListener('click', () => {
        const audio = new Audio(url);
        audio.volume = Number(inputSfxVol.value) / 100;
        activeSfxAudios.push(audio);
        audio.play().catch(() => {});
      });
      sfxCustomList.appendChild(btn);
    });
  });
})();
