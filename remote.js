const query = new URLSearchParams(location.search);
const sessionId = query.get("session");

const connectionPill = document.querySelector("#connection-pill");
const connectionText = document.querySelector("#connection-text");
const titleEl = document.querySelector("#remote-title");
const slideEl = document.querySelector("#remote-slide");
const effectsEl = document.querySelector("#remote-effects");
const prevButton = document.querySelector("#remote-prev");
const nextButton = document.querySelector("#remote-next");
const firstButton = document.querySelector("#remote-first");
const autoplayButton = document.querySelector("#remote-autoplay");
const autoplayLabel = document.querySelector("#remote-autoplay-label");
const musicButton = document.querySelector("#remote-music");
const musicLabel = document.querySelector("#remote-music-label");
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
  if (isVideo) {
    primaryLabelEl.textContent = "VIDEO TIME";
    secondaryLabelEl.textContent = "STATUS";
    slideEl.textContent = state.videoDuration > 0
      ? `${formatTime(state.videoTime)} / ${formatTime(state.videoDuration)}`
      : "00:00";
    effectsEl.textContent = state.videoPaused ? "PAUSED" : "PLAYING";
    videoIconEl.textContent = state.videoPaused ? "▶" : "Ⅱ";
    videoLabelEl.textContent = state.videoPaused ? "Play video" : "Pause video";
    prevLabelEl.textContent = "-10s";
    nextLabelEl.textContent = "+10s";
    prevButton.disabled = false;
    nextButton.disabled = false;
    firstButton.disabled = false;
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
    hintEl.textContent = hasSlides
      ? "Tap Next to play each effect and advance slides."
      : "Open a .pptx presentation or .mp4 video on your computer.";
  }

  autoplayButton.classList.toggle("is-active", Boolean(state.autoplay));
  autoplayLabel.textContent = state.autoplay ? "Autoplay: On" : "Autoplay: Off";

  musicButton.classList.toggle("is-active", Boolean(state.musicPlaying));
  musicLabel.textContent = state.musicPlaying ? "Music: On" : "Music: Off";

  renderSlidesStrip(state.slideCount ?? 0, state.slideIndex ?? 0, state.hiddenSlides ?? [], isVideo);
  renderQueue(state.queue ?? [], state.activeQueueIndex ?? -1);
}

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
  remoteSlidesStripEl.replaceChildren();

  let lastTapIndex = -1;
  let lastTapTime = 0;

  for (let i = 0; i < slideCount; i += 1) {
    const isHidden = hiddenSet.has(i);
    const isActive = i === activeSlideIndex;
    const tile = document.createElement("button");
    tile.type = "button";
    tile.className = `remote-slide-tile${isActive ? " is-active" : ""}${isHidden ? " is-hidden-slide" : ""}`;

    const num = document.createElement("strong");
    num.textContent = String(i + 1).padStart(2, "0");
    const status = document.createElement("span");
    status.textContent = isHidden ? "HIDDEN" : isActive ? "ACTIVE" : "SLIDE";
    tile.append(num, status);

    tile.addEventListener("click", () => {
      const now = Date.now();
      if (lastTapIndex === i && now - lastTapTime < 350) {
        lastTapIndex = -1;
        lastTapTime = 0;
        sendCommand("slide-toggle-hide", { index: i });
        return;
      }
      lastTapIndex = i;
      lastTapTime = now;
      if (!isHidden && !isActive) {
        sendCommand("slide-jump", { index: i });
      }
    });

    remoteSlidesStripEl.append(tile);
    if (isActive) {
      tile.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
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
    badge.className = `remote-queue-badge${item.kind === "mp4" ? " is-video" : ""}`;
    badge.textContent = item.kind === "mp4" ? "VIDEO" : "SLIDE";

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
      body: JSON.stringify({ session: sessionId, action, payload })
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
  const events = new EventSource(`/api/remote/events?session=${encodeURIComponent(sessionId)}&role=remote`);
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
autoplayButton.addEventListener("click", () => sendCommand("toggle-autoplay"));
musicButton.addEventListener("click", () => sendCommand("toggle-music"));
queuePrevButton.addEventListener("click", () => sendCommand("queue-prev"));
queueNextButton.addEventListener("click", () => sendCommand("queue-next"));
