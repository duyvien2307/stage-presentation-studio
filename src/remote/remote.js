const query = new URLSearchParams(location.search);
const sessionId = query.get("session");
const remoteToken = query.get("token") || "";

const connectionPill = document.querySelector("#connection-pill");
const connectionText = document.querySelector("#connection-text");
const titleEl = document.querySelector("#remote-title");
const slideEl = document.querySelector("#remote-slide");
const effectsEl = document.querySelector("#remote-effects");
const prevButton = document.querySelector("#remote-prev");
const nextButton = document.querySelector("#remote-next");
const firstButton = document.querySelector("#remote-first");
const skipEffectsButton = document.querySelector("#remote-skip-effects");
const autoplayButton = document.querySelector("#remote-autoplay");
const autoplayLabel = document.querySelector("#remote-autoplay-label");
const musicButton = document.querySelector("#remote-music");
const musicLabel = document.querySelector("#remote-music-label");
const fadeButton = document.querySelector("#remote-fade");
const muteButton = document.querySelector("#remote-mute");
const muteLabel = document.querySelector("#remote-mute-label");
const freezeButton = document.querySelector("#remote-freeze");
const freezeLabel = document.querySelector("#remote-freeze-label");
const standbyButton = document.querySelector("#remote-standby");
const standbyLabel = document.querySelector("#remote-standby-label");
const loopButton = document.querySelector("#remote-loop");
const loopLabel = document.querySelector("#remote-loop-label");
const screenLeftBtn = document.querySelector("#remote-screen-left");
const screenMainBtn = document.querySelector("#remote-screen-main");
const screenRightBtn = document.querySelector("#remote-screen-right");
const presentAllBtn = document.querySelector("#remote-present-all");
const wingLeftModeSelect = document.querySelector("#remote-wing-left-mode");
const wingRightModeSelect = document.querySelector("#remote-wing-right-mode");
const aspectMainSelect = document.querySelector("#remote-aspect-main");
const aspectWingSelect = document.querySelector("#remote-aspect-wing");
const audioWrapEl = document.querySelector("#remote-audio-wrap");
const audioCountEl = document.querySelector("#remote-audio-count");
const audioListEl = document.querySelector("#remote-audio-list");
const hintEl = document.querySelector("#remote-hint");
const queueCountEl = document.querySelector("#remote-queue-count");
const queuePrevButton = document.querySelector("#remote-queue-prev");
const queueNextButton = document.querySelector("#remote-queue-next");
const queueListEl = document.querySelector("#remote-queue-list");
const queueEmptyEl = document.querySelector("#remote-queue-empty");
const primaryLabelEl = document.querySelector("#remote-primary-label");
const secondaryLabelEl = document.querySelector("#remote-secondary-label");
const videoToggleButton = document.querySelector("#remote-video-toggle");
const videoIconEl = document.querySelector("#remote-video-icon");
const videoLabelEl = document.querySelector("#remote-video-label");
const prevLabelEl = document.querySelector("#remote-prev-label");
const nextLabelEl = document.querySelector("#remote-next-label");
const remoteSlidesSection = document.querySelector("#remote-slides");
const remoteSlidesCountEl = document.querySelector("#remote-slides-count");
const remoteSlidesStripEl = document.querySelector("#remote-slides-strip");

function setConnectionStatus(status, text) {
  connectionPill.classList.remove("is-connected", "is-error");
  if (status === "connected") connectionPill.classList.add("is-connected");
  if (status === "error") connectionPill.classList.add("is-error");
  connectionText.textContent = text;
}

function formatTime(seconds) {
  if (!Number.isFinite(seconds) || seconds < 0) return "00:00";
  const mins = Math.floor(seconds / 60);
  const secs = Math.floor(seconds % 60);
  return `${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
}

function renderState(state) {
  titleEl.textContent = state.title || "Untitled presentation";
  const isVideo = state.kind === "mp4";
  const hasSlides = state.slideCount > 0;

  videoToggleButton.classList.toggle("hidden", !isVideo);
  loopButton.classList.toggle("hidden", !isVideo);
  if (isVideo) {
    primaryLabelEl.textContent = "VIDEO TIME";
    secondaryLabelEl.textContent = "REMAINING";
    slideEl.textContent = state.videoDuration > 0
      ? `${formatTime(state.videoTime)} / ${formatTime(state.videoDuration)}`
      : "00:00";
    effectsEl.textContent = state.videoDuration > 0
      ? `-${formatTime(state.videoRemaining ?? Math.max(0, state.videoDuration - state.videoTime))}`
      : (state.videoPaused ? "PAUSED" : "PLAYING");
    videoIconEl.textContent = state.videoPaused ? "▶" : "Ⅱ";
    videoLabelEl.textContent = state.videoPaused ? "Play video" : "Pause video";
    prevLabelEl.textContent = "-10s";
    nextLabelEl.textContent = "+10s";
    prevButton.disabled = false;
    nextButton.disabled = false;
    firstButton.disabled = false;
    skipEffectsButton.disabled = true;
    hintEl.textContent = "Tap Play video, or use -10s / +10s to seek.";
  } else {
    primaryLabelEl.textContent = "SLIDE";
    secondaryLabelEl.textContent = "EFFECTS";
    slideEl.textContent = hasSlides ? `${state.slideIndex + 1} / ${state.slideCount}` : "— / —";
    effectsEl.textContent = hasSlides ? `${state.animationStep} / ${state.effectCount}` : "0 / 0";
    prevLabelEl.textContent = "Previous";
    nextLabelEl.textContent = "Next";
    prevButton.disabled = !hasSlides || (state.slideIndex <= 0 && state.animationStep <= 0);
    nextButton.disabled = !hasSlides || (state.slideIndex >= state.slideCount - 1 && state.animationStep >= state.effectCount);
    firstButton.disabled = !hasSlides || (state.slideIndex === 0 && state.animationStep === 0);
    skipEffectsButton.disabled = !hasSlides || state.animationStep >= state.effectCount;
    hintEl.textContent = hasSlides
      ? "Tap Next to play each effect and advance slides."
      : "Open a .pptx presentation or .mp4 video on your computer.";
  }

  autoplayButton.classList.toggle("is-active", Boolean(state.autoplay));
  autoplayLabel.textContent = state.autoplay ? "Autoplay: On" : "Autoplay: Off";

  musicButton.classList.toggle("is-active", Boolean(state.musicPlaying));
  musicLabel.textContent = state.musicPlaying ? "Music: On" : "Music: Off";
  fadeButton.disabled = !state.musicPlaying;
  muteButton.classList.toggle("is-active", Boolean(state.musicMuted));
  muteLabel.textContent = state.musicMuted ? "Muted" : "Mute: Off";

  freezeButton.classList.add("is-freeze");
  freezeButton.classList.toggle("is-active", Boolean(state.freezeActive));
  freezeLabel.textContent = state.freezeActive ? "Freeze: ON" : "Freeze: Off";

  standbyButton.classList.add("is-standby");
  standbyButton.classList.toggle("is-active", Boolean(state.standbyActive));
  standbyLabel.textContent = state.standbyActive ? "Standby: ON" : "Standby: Off";

  loopButton.classList.toggle("is-active", Boolean(state.videoLoop));
  loopLabel.textContent = state.videoLoop ? "Loop: ON" : "Loop: Off";

  screenLeftBtn.classList.toggle("is-open", Boolean(state.screens?.left?.open));
  screenMainBtn.classList.toggle("is-open", Boolean(state.screens?.main?.open));
  screenRightBtn.classList.toggle("is-open", Boolean(state.screens?.right?.open));

  if (state.screens?.left?.mode && state.screens.left.mode !== "custom") {
    wingLeftModeSelect.value = state.screens.left.mode;
  }
  if (state.screens?.right?.mode && state.screens.right.mode !== "custom") {
    wingRightModeSelect.value = state.screens.right.mode;
  }
  if (state.aspectMode) aspectMainSelect.value = state.aspectMode;
  if (state.wingAspectMode) aspectWingSelect.value = state.wingAspectMode;

  renderAudioTracks(state.audioTracks ?? [], state.activeAudioName ?? "");
  renderSlidesStrip(state.slideCount ?? 0, state.slideIndex ?? 0, state.hiddenSlides ?? [], isVideo);
  renderQueue(state.queue ?? [], state.activeQueueIndex ?? -1);
}

function renderAudioTracks(tracks, activeName) {
  audioWrapEl.classList.toggle("hidden", tracks.length === 0);
  audioCountEl.textContent = String(tracks.length);
  audioListEl.replaceChildren();
  tracks.forEach((trackName, idx) => {
    const isActive = trackName === activeName;
    const button = document.createElement("button");
    button.type = "button";
    button.className = `remote-queue-item${isActive ? " is-active" : ""}`;
    const num = document.createElement("span");
    num.className = "remote-queue-idx";
    num.textContent = String(idx + 1).padStart(2, "0");
    const name = document.createElement("span");
    name.className = "remote-queue-name";
    name.textContent = trackName.replace(/\.(mp3|wav|ogg|m4a|aac|flac)$/i, "");
    button.append(num, name);
    if (isActive) {
      const tag = document.createElement("span");
      tag.className = "remote-queue-active";
      tag.textContent = "ACTIVE";
      button.append(tag);
    }
    button.addEventListener("click", () => sendCommand("audio-play-track", { name: trackName }));
    audioListEl.append(button);
  });
}

let lastSlideTapIndex = -1;
let lastSlideTapTime = 0;

function renderSlidesStrip(slideCount, activeSlideIndex, hiddenList, isVideo) {
  const showSlides = !isVideo && slideCount > 0;
  remoteSlidesSection.classList.toggle("hidden", !showSlides);
  if (!showSlides) {
    remoteSlidesStripEl.replaceChildren();
    remoteSlidesCountEl.textContent = "0";
    return;
  }

  const hiddenSet = new Set(hiddenList);
  remoteSlidesCountEl.textContent = String(slideCount);

  if (remoteSlidesStripEl.children.length !== slideCount) {
    remoteSlidesStripEl.replaceChildren();
    for (let i = 0; i < slideCount; i += 1) {
      const tile = document.createElement("button");
      tile.type = "button";
      tile.className = "remote-slide-tile";
      tile.dataset.index = String(i);

      const num = document.createElement("strong");
      num.textContent = String(i + 1).padStart(2, "0");
      const status = document.createElement("span");
      tile.append(num, status);

      tile.addEventListener("click", () => {
        const now = Date.now();
        if (lastSlideTapIndex === i && now - lastSlideTapTime < 450) {
          lastSlideTapIndex = -1;
          lastSlideTapTime = 0;
          sendCommand("slide-toggle-hide", { index: i });
          return;
        }
        lastSlideTapIndex = i;
        lastSlideTapTime = now;
        const currentlyHidden = tile.classList.contains("is-hidden-slide");
        const currentlyActive = tile.classList.contains("is-active");
        if (!currentlyHidden && !currentlyActive) {
          sendCommand("slide-jump", { index: i });
        }
      });

      remoteSlidesStripEl.append(tile);
    }
  }

  let activeTile = null;
  Array.from(remoteSlidesStripEl.children).forEach((tile, i) => {
    const isHidden = hiddenSet.has(i);
    const isActive = i === activeSlideIndex;
    tile.classList.toggle("is-active", isActive);
    tile.classList.toggle("is-hidden-slide", isHidden);
    const status = tile.querySelector("span");
    if (status) {
      status.textContent = isHidden ? "HIDDEN" : isActive ? "ACTIVE" : "SLIDE";
    }
    if (isActive) activeTile = tile;
  });

  if (activeTile) {
    const targetLeft = Math.max(
      0,
      activeTile.offsetLeft - (remoteSlidesStripEl.clientWidth - activeTile.offsetWidth) / 2
    );
    remoteSlidesStripEl.scrollTo({ left: targetLeft, behavior: "smooth" });
  }
}

function renderQueue(queue, activeIndex) {
  queueCountEl.textContent = String(queue.length);
  queuePrevButton.disabled = queue.length === 0 || activeIndex <= 0;
  queueNextButton.disabled = queue.length === 0 || activeIndex >= queue.length - 1;
  queueListEl.replaceChildren();
  if (queue.length === 0) {
    queueListEl.append(queueEmptyEl);
    return;
  }

  queue.forEach((item, idx) => {
    const isActive = idx === activeIndex;
    const button = document.createElement("button");
    button.type = "button";
    button.className = `remote-queue-item${isActive ? " is-active" : ""}`;

    const indexSpan = document.createElement("span");
    indexSpan.className = "remote-queue-idx";
    indexSpan.textContent = String(idx + 1).padStart(2, "0");

    const badge = document.createElement("span");
    const badgeClass = item.kind === "mp4" ? " is-video" : item.kind === "pdf" ? " is-pdf" : item.kind === "image" ? " is-img" : "";
    badge.className = `remote-queue-badge${badgeClass}`;
    badge.textContent = item.kind === "mp4" ? "VIDEO" : item.kind === "pdf" ? "PDF" : item.kind === "image" ? "IMG" : "SLIDE";

    const name = document.createElement("span");
    name.className = "remote-queue-name";
    name.textContent = item.name;

    button.append(indexSpan, badge, name);
    if (isActive) {
      const activeTag = document.createElement("span");
      activeTag.className = "remote-queue-active";
      activeTag.textContent = "ACTIVE";
      button.append(activeTag);
    }

    button.addEventListener("click", () => sendCommand("queue-play", { index: idx }));
    queueListEl.append(button);
  });
}

async function sendCommand(action, payload = null) {
  if (!sessionId) return;
  navigator.vibrate?.(15);
  try {
    const response = await fetch("/api/remote/command", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ session: sessionId, token: remoteToken, action, payload })
    });
    if (!response.ok) throw new Error("Command failed");
    const result = await response.json();
    if (!result.connected) {
      setConnectionStatus("waiting", "WAITING FOR PRESENTER");
    }
  } catch {
    setConnectionStatus("error", "DISCONNECTED");
  }
}

if (!sessionId) {
  setConnectionStatus("error", "INVALID QR LINK");
  hintEl.textContent = "Scan the QR code from the Stage presenter screen to connect.";
} else {
  const events = new EventSource(`/api/remote/events?session=${encodeURIComponent(sessionId)}&role=remote&token=${encodeURIComponent(remoteToken)}`);
  events.addEventListener("open", () => {
    setConnectionStatus("connected", "CONNECTED");
  });
  events.addEventListener("state", (event) => {
    setConnectionStatus("connected", "CONNECTED");
    renderState(JSON.parse(event.data));
  });
  events.addEventListener("error", () => {
    setConnectionStatus("error", "RECONNECTING");
  });
}

videoToggleButton.addEventListener("click", () => sendCommand("video-toggle"));
prevButton.addEventListener("click", () => sendCommand("prev"));
nextButton.addEventListener("click", () => sendCommand("next"));
firstButton.addEventListener("click", () => sendCommand("first"));
skipEffectsButton.addEventListener("click", () => sendCommand("skip-effects"));
autoplayButton.addEventListener("click", () => sendCommand("toggle-autoplay"));
musicButton.addEventListener("click", () => sendCommand("toggle-music"));
fadeButton.addEventListener("click", () => sendCommand("audio-fade"));
muteButton.addEventListener("click", () => sendCommand("audio-mute"));
freezeButton.addEventListener("click", () => sendCommand("toggle-freeze"));
standbyButton.addEventListener("click", () => sendCommand("toggle-standby"));
loopButton.addEventListener("click", () => sendCommand("toggle-video-loop"));
function bindWingScreenButton(button, role) {
  let lastTap = 0;
  button.addEventListener("click", () => {
    const now = Date.now();
    if (now - lastTap < 350) {
      lastTap = 0;
      sendCommand("screen-close", { role });
      return;
    }
    lastTap = now;
    sendCommand("screen-open", { role });
  });
}

bindWingScreenButton(screenLeftBtn, "left");
screenMainBtn.addEventListener("click", () => sendCommand("screen-open", { role: "main" }));
bindWingScreenButton(screenRightBtn, "right");
presentAllBtn.addEventListener("click", () => sendCommand("present-all"));
wingLeftModeSelect.addEventListener("change", () => sendCommand("wing-mode", { role: "left", mode: wingLeftModeSelect.value }));
wingRightModeSelect.addEventListener("change", () => sendCommand("wing-mode", { role: "right", mode: wingRightModeSelect.value }));
aspectMainSelect.addEventListener("change", () => sendCommand("aspect-main", { mode: aspectMainSelect.value }));
aspectWingSelect.addEventListener("change", () => sendCommand("aspect-wing", { mode: aspectWingSelect.value }));
queuePrevButton.addEventListener("click", () => sendCommand("queue-prev"));
queueNextButton.addEventListener("click", () => sendCommand("queue-next"));
