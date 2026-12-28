import QRCode from "qrcode";
import { playSlideTransition, readSlideTransition } from "./presentation-effects.js";
import {
  applySlideAnimation,
  readSlideAnimationsForSlide,
  resetSlideAnimations,
  restoreSlideAnimationProgress
} from "./slide-animations.js";

const contentInput = document.querySelector("#content-file");
const musicInput = document.querySelector("#music-file");
const connectFolderButton = document.querySelector("#connect-folder");
const folderBrowser = document.querySelector("#folder-browser");
const folderName = document.querySelector("#folder-name");
const folderFiles = document.querySelector("#folder-files");
const stage = document.querySelector("#media-stage");
const stageFrame = document.querySelector("#stage-frame");
const welcomeCard = document.querySelector("#welcome-card");
const pptxViewport = document.querySelector("#pptx-viewport");
const pptxContainer = document.querySelector("#pptx-container");
const videoPlayer = document.querySelector("#video-player");
const loadingOverlay = document.querySelector("#loading-overlay");
const title = document.querySelector("#presentation-title");
const stageLabel = document.querySelector("#stage-label");
const fileChip = document.querySelector("#file-chip");
const fileType = document.querySelector("#file-type");
const fileName = document.querySelector("#file-name");
const slideCounter = document.querySelector("#slide-counter");
const previousButton = document.querySelector("#previous-slide");
const nextButton = document.querySelector("#next-slide");
const musicSelect = document.querySelector("#music-select");
const audioControls = document.querySelector("#audio-controls");
const audioToggle = document.querySelector("#audio-toggle");
const audioTitle = document.querySelector("#audio-track-title");
const audioTime = document.querySelector("#audio-time");
const audioProgress = document.querySelector("#audio-progress");
const muteButton = document.querySelector("#mute-button");
const uploadedAudio = document.querySelector("#uploaded-audio");
const customAudioName = document.querySelector("#custom-audio-name");
const autoplayToggle = document.querySelector("#autoplay-toggle");
const aspectRatioSelect = document.querySelector("#aspect-ratio-select");
const intervalRow = document.querySelector("#interval-row");
const intervalSelect = document.querySelector("#slide-interval");
const presentButton = document.querySelector("#present-button");
const projectorButton = document.querySelector("#projector-button");
const projectorHint = document.querySelector("#projector-hint");
const remoteButton = document.querySelector("#remote-button");
const remoteBadge = document.querySelector("#remote-badge");
const remoteModal = document.querySelector("#remote-modal");
const remoteModalBackdrop = document.querySelector("#remote-modal-backdrop");
const remoteModalClose = document.querySelector("#remote-modal-close");
const remoteQrCanvas = document.querySelector("#remote-qr");
const remoteStatusText = document.querySelector("#remote-status-text");
const remoteHostRow = document.querySelector("#remote-host-row");
const remoteHostSelect = document.querySelector("#remote-host-select");
const remoteUrlInput = document.querySelector("#remote-url");
const remoteCopyButton = document.querySelector("#remote-copy");
const queueDock = document.querySelector("#queue-dock");
const queueCount = document.querySelector("#queue-count");
const queuePrevButton = document.querySelector("#queue-prev");
const queueNextButton = document.querySelector("#queue-next");
const queueFilesInput = document.querySelector("#queue-files-input");
const queueCollapseButton = document.querySelector("#queue-collapse");
const queueStrip = document.querySelector("#queue-strip");
const queueEmpty = document.querySelector("#queue-empty");
const slideStripDock = document.querySelector("#slide-strip-dock");
const slideStripCount = document.querySelector("#slide-strip-count");
const slideStripCollapseButton = document.querySelector("#slide-strip-collapse");
const slideStrip = document.querySelector("#slide-strip");

let currentFileUrl = null;
let currentContentFile = null;
let audioUrl = null;
let connectedDirectory = null;
let projectorChannel = null;
let projectorWindow = null;
const remoteSessionId = (crypto.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`);
let remoteEventSource = null;
let mediaQueue = [];
let activeQueueIndex = -1;
let slideThumbObserver = null;
let lastVideoSync = 0;
let pptxModulePromise = null;
let pptxPreviewer = null;
let contentLoadGeneration = 0;
const PPTX_CACHE_LIMIT = 3;
const pptxDeckCache = new Map();

function getDeckCacheKey(file) {
  return `${file.name}:${file.size}:${file.lastModified || 0}`;
}

function detachActivePreviewer() {
  if (!pptxPreviewer) return;
  const cached = Array.from(pptxDeckCache.values()).find((entry) => entry.previewer === pptxPreviewer);
  if (cached) {
    cached.slot.remove();
  } else {
    pptxPreviewer.destroy();
  }
  pptxPreviewer = null;
}

function cacheDeckEntry(key, entry) {
  if (pptxDeckCache.has(key)) {
    pptxDeckCache.delete(key);
  }
  pptxDeckCache.set(key, entry);
  while (pptxDeckCache.size > PPTX_CACHE_LIMIT) {
    const oldestKey = pptxDeckCache.keys().next().value;
    const oldest = pptxDeckCache.get(oldestKey);
    if (oldest && oldest.previewer === pptxPreviewer) break;
    pptxDeckCache.delete(oldestKey);
    oldest?.previewer?.destroy();
    oldest?.slot?.remove();
  }
}
let slideCount = 0;
let slideIndex = 0;
let slideTransitions = [];
let slideAnimations = [];
let animationStep = 0;
let stageRatio = 16 / 9;
let naturalStageRatio = 16 / 9;
let autoplayTimer = null;
let audioContext = null;
let musicGain = null;
let musicTimer = null;
let musicPlaying = false;
let muted = false;
let soundNodes = [];
let musicStartedAt = 0;
let musicElapsed = 0;
let musicTrack = "none";
const tracks = {
  ambient: { name: "Quiet atmosphere", chords: [[261.63, 329.63, 392], [220, 261.63, 329.63], [174.61, 220, 261.63], [196, 246.94, 293.66]], duration: 4, waveform: "sine" },
  pulse: { name: "Slow motion", chords: [[220, 329.63], [196, 293.66], [174.61, 261.63], [196, 293.66]], duration: 2.5, waveform: "triangle" }
};

function setLoading(loading, message = "Preparing your presentation…") {
  loadingOverlay.classList.toggle("hidden", !loading);
  document.querySelector("#loading-message").textContent = message;
}

function revokeUrl(url) {
  if (url) URL.revokeObjectURL(url);
}

function sendToProjector(message) {
  if (!projectorChannel || !projectorWindow || projectorWindow.closed) return;
  try {
    projectorChannel.postMessage(message);
  } catch (error) {
    console.error("Could not sync the presentation to the projector window.", error);
    projectorHint.textContent = "Could not share this file with the projector window. Reopen the projector and try again.";
    projectorHint.classList.remove("hidden");
  }
}

function syncContentToProjector() {
  if (!currentContentFile) {
    sendToProjector({ type: "reset" });
    return;
  }
  const isPptx = currentContentFile.name.toLowerCase().endsWith(".pptx");
  sendToProjector({
    type: "content",
    file: currentContentFile,
    kind: isPptx ? "pptx" : "mp4",
    slideIndex,
    animationStep,
    aspectMode: aspectRatioSelect.value,
    transition: slideTransitions[slideIndex] ?? null,
    videoTime: videoPlayer.currentTime || 0,
    videoPaused: videoPlayer.paused
  });
}

function applyStageAspectRatio(naturalRatio = naturalStageRatio) {
  naturalStageRatio = naturalRatio > 0 ? naturalRatio : 16 / 9;
  const mode = aspectRatioSelect.value;
  stageRatio = (mode === "4:3" || mode === "4:3-squeeze") ? 4 / 3 : mode === "16:9" ? 16 / 9 : naturalStageRatio;
  stage.style.aspectRatio = mode === "auto" && !currentContentFile ? "" : `${stageRatio}`;
  videoPlayer.style.objectFit = mode === "4:3-squeeze" ? "fill" : "";
  const label = mode === "4:3-squeeze" ? "4:3 SQUEEZE"
    : mode === "4:3" ? "4:3"
      : mode === "16:9" ? "16:9"
        : Math.abs(stageRatio - 16 / 9) < 0.02 ? "16:9"
          : Math.abs(stageRatio - 4 / 3) < 0.02 ? "4:3"
            : `${stageRatio.toFixed(2)}:1`;
  document.querySelector(".stage-resolution").textContent = label;
  if (document.fullscreenElement) {
    stageFrame.style.width = `${Math.min(window.innerWidth, window.innerHeight * stageRatio)}px`;
  }
}

function resetMedia() {
  contentLoadGeneration += 1;
  stopAutoplay();
  revokeUrl(currentFileUrl);
  currentFileUrl = null;
  currentContentFile = null;
  detachActivePreviewer();
  videoPlayer.pause();
  videoPlayer.removeAttribute("src");
  videoPlayer.load();
  pptxContainer.replaceChildren();
  welcomeCard.classList.remove("hidden");
  pptxViewport.classList.add("hidden");
  videoPlayer.classList.add("hidden");
  applyStageAspectRatio(16 / 9);
  stageLabel.textContent = "READY TO CREATE";
  slideCount = 0;
  slideIndex = 0;
  slideTransitions = [];
  slideAnimations = [];
  animationStep = 0;
  clearSlideStrip();
  updateSlideControls();
  fileChip.classList.add("hidden");
  title.textContent = "Untitled presentation";
  syncContentToProjector();
}

function isVideoActive() {
  return Boolean(currentContentFile && currentContentFile.name.toLowerCase().endsWith(".mp4"));
}

function formatVideoTime(seconds) {
  if (!Number.isFinite(seconds) || seconds < 0) return "00:00";
  const mins = Math.floor(seconds / 60);
  const secs = Math.floor(seconds % 60);
  return `${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
}

function updateSlideControls() {
  const isSlides = slideCount > 0;
  const isVideo = isVideoActive();
  const effectCount = slideAnimations[slideIndex]?.length ?? 0;
  if (isVideo) {
    previousButton.disabled = false;
    nextButton.disabled = false;
    previousButton.setAttribute("aria-label", "Rewind 10 seconds");
    nextButton.setAttribute("aria-label", "Forward 10 seconds");
    slideCounter.textContent = videoPlayer.duration
      ? `${formatVideoTime(videoPlayer.currentTime)} / ${formatVideoTime(videoPlayer.duration)}`
      : "VIDEO";
  } else {
    previousButton.disabled = !isSlides || (slideIndex <= 0 && animationStep === 0);
    nextButton.disabled = !isSlides || (slideIndex >= slideCount - 1 && animationStep >= effectCount);
    previousButton.setAttribute("aria-label", animationStep > 0 ? "Previous effect" : "Previous slide");
    nextButton.setAttribute("aria-label", animationStep < effectCount ? "Play next effect" : "Next slide");
    slideCounter.textContent = isSlides ? `${slideIndex + 1} / ${slideCount}` : "— / —";
  }
  syncRemoteState();
}

function moveSlide(direction) {
  if (!slideCount) return;
  const nextIndex = Math.max(0, Math.min(slideCount - 1, slideIndex + direction));
  if (nextIndex === slideIndex) return;
  slideIndex = nextIndex;
  animationStep = 0;
  pptxPreviewer?.renderSingleSlide(slideIndex);
  resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
  playSlideTransition(pptxContainer, slideIndex, slideTransitions[slideIndex]);
  fitCurrentSlide();
  updateActiveSlideThumb();
  updateSlideControls();
  sendToProjector({ type: "slide", index: slideIndex, transition: slideTransitions[slideIndex], animationStep });
}

function nextPresentationStep() {
  if (!slideCount) return;
  const currentAnimations = slideAnimations[slideIndex] ?? [];
  if (animationStep < currentAnimations.length) {
    applySlideAnimation(pptxContainer, currentAnimations, animationStep);
    animationStep += 1;
    updateSlideControls();
    sendToProjector({ type: "animation-step", index: slideIndex, step: animationStep });
    return;
  }
  moveSlide(1);
}

function previousPresentationStep() {
  if (!slideCount) return;
  if (animationStep > 0) {
    animationStep -= 1;
    const currentAnimations = slideAnimations[slideIndex] ?? [];
    restoreSlideAnimationProgress(pptxContainer, slideIndex, currentAnimations, animationStep);
    updateSlideControls();
    sendToProjector({ type: "animation-step", index: slideIndex, step: animationStep });
    return;
  }
  moveSlide(-1);
}

function fitCurrentSlide() {
  const rendererWrapper = pptxContainer.querySelector(".pptx-preview-wrapper");
  const slide = rendererWrapper?.querySelector(`.pptx-preview-slide-wrapper-${slideIndex}`);
  if (!rendererWrapper || !slide) return;
  slide.style.top = `${Math.max(0, Math.round((rendererWrapper.clientHeight - slide.offsetHeight) / 2))}px`;
  if (aspectRatioSelect.value === "4:3-squeeze" && slide.offsetWidth > 0) {
    const scaleX = rendererWrapper.clientWidth / slide.offsetWidth;
    slide.style.left = "50%";
    slide.style.transformOrigin = "center center";
    slide.style.transform = `translateX(-50%) scaleX(${scaleX})`;
  } else {
    slide.style.left = "";
    slide.style.transformOrigin = "";
    slide.style.transform = "";
  }
}

function fitPreviewerToViewport(previewer, viewport) {
  const width = Math.max(1, viewport.clientWidth);
  const height = Math.max(1, viewport.clientHeight);
  const isSqueeze = aspectRatioSelect.value === "4:3-squeeze";
  const scale = isSqueeze
    ? height / previewer.pptx.height
    : Math.min(width / previewer.pptx.width, height / previewer.pptx.height);
  previewer.htmlRender.scale = scale;
  previewer.htmlRender.renderPort = {
    width: previewer.pptx.width * scale,
    height: previewer.pptx.height * scale,
    left: 0,
    top: 0
  };
  previewer.htmlRender.options.viewPort = { width, height };
  const rendererWrapper = pptxContainer.querySelector(".pptx-preview-wrapper");
  if (rendererWrapper) {
    rendererWrapper.style.width = `${width}px`;
    rendererWrapper.style.height = `${height}px`;
  }
  previewer.renderSingleSlide(slideIndex);
}

async function loadRemainingSlideEffects(presentation, generation, cacheEntry = null) {
  const total = presentation?.slides?.length ?? 0;
  for (let i = 1; i < total; i += 1) {
    if (generation !== contentLoadGeneration) return;
    const [transition, animations] = await Promise.all([
      readSlideTransition(presentation, i),
      readSlideAnimationsForSlide(presentation, i)
    ]);
    if (generation !== contentLoadGeneration) return;
    slideTransitions[i] = transition;
    slideAnimations[i] = animations;
    if (cacheEntry) {
      cacheEntry.slideTransitions[i] = transition;
      cacheEntry.slideAnimations[i] = animations;
    }
    if (i % 4 === 0) {
      await new Promise((resolve) => setTimeout(resolve, 0));
    }
  }
  if (cacheEntry) cacheEntry.effectsLoaded = true;
}

function scheduleNextDeckPreload(generation) {
  const nextIndex = activeQueueIndex + 1;
  const nextItem = activeQueueIndex >= 0 && nextIndex < mediaQueue.length ? mediaQueue[nextIndex] : null;
  if (!nextItem || nextItem.kind !== "pptx") return;
  const runPreload = async () => {
    if (generation !== contentLoadGeneration) return;
    try {
      const nextFile = await nextItem.getFile();
      if (generation !== contentLoadGeneration || nextFile.size > 150 * 1024 * 1024) return;
      const key = getDeckCacheKey(nextFile);
      if (pptxDeckCache.has(key)) return;
      pptxModulePromise ??= import("pptx-preview");
      const { init: initPowerPointPreview } = await pptxModulePromise;
      if (generation !== contentLoadGeneration) return;
      const slot = document.createElement("div");
      slot.style.width = "100%";
      slot.style.height = "100%";
      const width = Math.max(320, Math.round(pptxViewport.clientWidth) || 960);
      const height = Math.max(180, Math.round(pptxViewport.clientHeight) || 540);
      const previewer = initPowerPointPreview(slot, { width, height, mode: "slide" });
      await previewer.load(await nextFile.arrayBuffer());
      if (generation !== contentLoadGeneration) {
        previewer.destroy();
        return;
      }
      const presentation = previewer.pptx;
      const totalSlides = previewer.slideCount || 0;
      const transitions = new Array(totalSlides).fill(null);
      const animations = new Array(totalSlides).fill([]);
      if (totalSlides > 0) {
        const [t0, a0] = await Promise.all([
          readSlideTransition(presentation, 0),
          readSlideAnimationsForSlide(presentation, 0)
        ]);
        transitions[0] = t0;
        animations[0] = a0;
      }
      cacheDeckEntry(key, {
        slot,
        previewer,
        slideTransitions: transitions,
        slideAnimations: animations,
        stageRatio: presentation.width / presentation.height,
        slideCount: totalSlides,
        effectsLoaded: false
      });
    } catch {
      // Background preload is best-effort
    }
  };
  if (typeof requestIdleCallback === "function") {
    requestIdleCallback(runPreload, { timeout: 3000 });
  } else {
    setTimeout(runPreload, 800);
  }
}

async function openPowerPoint(file, generation) {
  welcomeCard.classList.add("hidden");
  pptxViewport.classList.remove("hidden");
  const cacheKey = getDeckCacheKey(file);
  const cached = pptxDeckCache.get(cacheKey);
  if (cached) {
    cacheDeckEntry(cacheKey, cached);
    pptxPreviewer = cached.previewer;
    pptxContainer.replaceChildren(cached.slot);
    slideTransitions = cached.slideTransitions;
    slideAnimations = cached.slideAnimations;
    applyStageAspectRatio(cached.stageRatio);
    slideCount = cached.slideCount;
    slideIndex = 0;
    animationStep = 0;
    buildSlideStrip(cached.previewer);
    requestAnimationFrame(() => {
      if (generation !== contentLoadGeneration) return;
      fitPreviewerToViewport(cached.previewer, pptxViewport);
      resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
      playSlideTransition(pptxContainer, slideIndex, slideTransitions[slideIndex]);
      fitCurrentSlide();
    });
    pptxContainer.scrollTop = 0;
    stageLabel.textContent = "POWERPOINT READY";
    setLoading(false);
    updateSlideControls();
    syncContentToProjector();
    if (autoplayToggle.checked) startAutoplay();
    if (!cached.effectsLoaded) {
      loadRemainingSlideEffects(cached.previewer.pptx, generation, cached);
    }
    scheduleNextDeckPreload(generation);
    return;
  }

  stageLabel.textContent = "LOADING SLIDES";
  setLoading(true, "Reading PowerPoint file…");
  try {
    await new Promise((resolve) => requestAnimationFrame(resolve));
    if (generation !== contentLoadGeneration) return;
    pptxModulePromise ??= import("pptx-preview");
    const { init: initPowerPointPreview } = await pptxModulePromise;
    if (generation !== contentLoadGeneration) return;
    const slot = document.createElement("div");
    slot.style.width = "100%";
    slot.style.height = "100%";
    pptxContainer.replaceChildren(slot);
    const width = Math.max(320, Math.round(pptxViewport.clientWidth));
    const height = Math.max(180, Math.round(pptxViewport.clientHeight));
    const previewer = initPowerPointPreview(slot, { width, height, mode: "slide" });
    pptxPreviewer = previewer;
    const buffer = await file.arrayBuffer();
    if (generation !== contentLoadGeneration) {
      previewer.destroy();
      return;
    }
    setLoading(true, "Unpacking slides…");
    await new Promise((resolve) => requestAnimationFrame(resolve));
    await previewer.load(buffer);
    if (generation !== contentLoadGeneration) {
      previewer.destroy();
      return;
    }
    const presentation = previewer.pptx;
    const totalSlides = previewer.slideCount || 0;
    slideTransitions = new Array(totalSlides).fill(null);
    slideAnimations = new Array(totalSlides).fill([]);
    if (totalSlides > 0) {
      const [firstTransition, firstAnimations] = await Promise.all([
        readSlideTransition(presentation, 0),
        readSlideAnimationsForSlide(presentation, 0)
      ]);
      if (generation !== contentLoadGeneration) return;
      slideTransitions[0] = firstTransition;
      slideAnimations[0] = firstAnimations;
    }
    const naturalRatio = presentation.width / presentation.height;
    applyStageAspectRatio(naturalRatio);
    slideCount = totalSlides;
    slideIndex = 0;
    animationStep = 0;
    buildSlideStrip(previewer);
    fitPreviewerToViewport(previewer, pptxViewport);
    resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
    playSlideTransition(pptxContainer, slideIndex, slideTransitions[slideIndex]);
    fitCurrentSlide();
    pptxContainer.scrollTop = 0;
    const cacheEntry = {
      slot,
      previewer,
      slideTransitions,
      slideAnimations,
      stageRatio: naturalRatio,
      slideCount: totalSlides,
      effectsLoaded: false
    };
    cacheDeckEntry(cacheKey, cacheEntry);
    stageLabel.textContent = "POWERPOINT READY";
    setLoading(false);
    updateSlideControls();
    syncContentToProjector();
    if (autoplayToggle.checked) startAutoplay();
    loadRemainingSlideEffects(presentation, generation, cacheEntry);
    scheduleNextDeckPreload(generation);
  } catch (error) {
    if (generation !== contentLoadGeneration) return;
    console.error("Could not preview this PowerPoint file.", error);
    pptxViewport.classList.add("hidden");
    welcomeCard.classList.remove("hidden");
    stageLabel.textContent = "COULD NOT OPEN FILE";
    alert("This PowerPoint could not be previewed. Try another .pptx file or check your internet connection.");
    resetMedia();
    return;
  } finally {
    if (generation === contentLoadGeneration) {
      setLoading(false);
    }
  }
}

async function openContentFile(file, options = {}) {
  const extension = file.name.toLowerCase();
  const isPptx = extension.endsWith(".pptx");
  const isMp4 = file.type === "video/mp4" || extension.endsWith(".mp4");
  if (!isPptx && !isMp4) {
    throw new Error("Choose a .pptx or .mp4 file.");
  }
  const sizeLimit = isPptx ? 3 * 1024 ** 3 : 500 * 1024 ** 2;
  if (file.size > sizeLimit) {
    throw new Error(isPptx
      ? "This PowerPoint file is larger than 3 GB. Choose a smaller file."
      : "This video file is larger than 500 MB. Choose a smaller file.");
  }
  resetMedia();
  if (Number.isInteger(options.queueIndex)) {
    activeQueueIndex = options.queueIndex;
  } else {
    const existingIndex = mediaQueue.findIndex((item) => item.name === file.name && item.size === file.size);
    if (existingIndex >= 0) {
      activeQueueIndex = existingIndex;
    } else {
      mediaQueue.push({
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
        name: file.name,
        size: file.size,
        kind: isPptx ? "pptx" : "mp4",
        getFile: async () => file
      });
      activeQueueIndex = mediaQueue.length - 1;
    }
  }
  renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});
  currentFileUrl = URL.createObjectURL(file);
  currentContentFile = file;
  fileChip.classList.remove("hidden");
  fileType.textContent = isPptx ? "PPTX" : "MP4";
  fileName.textContent = file.name;
  title.textContent = file.name.replace(/\.(pptx|mp4)$/i, "");
  if (isPptx) {
    await openPowerPoint(file, contentLoadGeneration);
  } else {
    const videoGeneration = contentLoadGeneration;
    welcomeCard.classList.add("hidden");
    videoPlayer.classList.remove("hidden");
    videoPlayer.src = currentFileUrl;
    videoPlayer.load();
    stageLabel.textContent = "LOADING VIDEO";
    videoPlayer.addEventListener("loadedmetadata", () => {
      if (videoGeneration !== contentLoadGeneration || !isVideoActive()) return;
      if (videoPlayer.videoWidth && videoPlayer.videoHeight) {
        applyStageAspectRatio(videoPlayer.videoWidth / videoPlayer.videoHeight);
      }
      stageLabel.textContent = "VIDEO READY";
      updateSlideControls();
      sendToProjector({
        type: "video-sync",
        currentTime: videoPlayer.currentTime,
        paused: videoPlayer.paused
      });
    }, { once: true });
    videoPlayer.addEventListener("error", () => {
      if (videoGeneration !== contentLoadGeneration || !isVideoActive()) return;
      stageLabel.textContent = "VIDEO COULD NOT BE PLAYED";
      alert("This MP4 video could not be played. Check that it uses a browser-supported codec (H.264 / AAC).");
    }, { once: true });
    syncContentToProjector();
    updateSlideControls();
  }
}

contentInput.addEventListener("change", async () => {
  const file = contentInput.files?.[0];
  contentInput.value = "";
  if (!file) return;
  try {
    await openContentFile(file);
  } catch (error) {
    alert(error.message);
  }
});

document.querySelector("#remove-file").addEventListener("click", () => {
  activeQueueIndex = -1;
  resetMedia();
  renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
  title.textContent = "Untitled presentation";
});

document.querySelector("#welcome-upload").addEventListener("click", () => contentInput.click());
previousButton.addEventListener("click", () => {
  if (isVideoActive()) {
    videoPlayer.currentTime = Math.max(0, videoPlayer.currentTime - 10);
    updateSlideControls();
    return;
  }
  previousPresentationStep();
});
nextButton.addEventListener("click", () => {
  if (isVideoActive()) {
    const duration = Number.isFinite(videoPlayer.duration) ? videoPlayer.duration : Infinity;
    videoPlayer.currentTime = Math.min(duration, videoPlayer.currentTime + 10);
    updateSlideControls();
    return;
  }
  nextPresentationStep();
});

function openProjectorWindow() {
  if (projectorWindow && !projectorWindow.closed && projectorChannel) {
    projectorWindow.focus();
    syncContentToProjector();
    return;
  }
  if (typeof BroadcastChannel === "undefined") {
    alert("This browser does not support projector sync. Try a recent version of Microsoft Edge or Google Chrome.");
    return;
  }
  projectorChannel?.close();
  const channelId = crypto.randomUUID();
  projectorChannel = new BroadcastChannel(`stage-projector-${channelId}`);
  projectorChannel.addEventListener("message", ({ data }) => {
    if (data?.type === "projector-ready") {
      syncContentToProjector();
    } else if (data?.type === "projector-closed") {
      projectorHint.textContent = "Projector window closed. Choose Projector view to reopen it.";
      projectorHint.classList.remove("hidden");
    } else if (data?.type === "projector-visible") {
      projectorHint.textContent = "Projector window is ready. Move it to the second screen and choose Enter full screen.";
      projectorHint.classList.remove("hidden");
    }
  });
  const projectorUrl = new URL("projection.html", location.href);
  projectorUrl.searchParams.set("channel", channelId);
  projectorWindow = window.open(projectorUrl, "stage-projector", "popup,width=1280,height=800");
  if (!projectorWindow) {
    projectorChannel.close();
    projectorChannel = null;
    alert("The projector window was blocked. Allow pop-ups for this app, then choose Projector view again.");
    return;
  }
  projectorHint.textContent = "Projector window opened. Move it to the second screen and choose Enter full screen.";
  projectorHint.classList.remove("hidden");
}

projectorButton.addEventListener("click", openProjectorWindow);

for (const eventName of ["play", "pause", "seeking", "seeked", "timeupdate"]) {
  videoPlayer.addEventListener(eventName, () => {
    if (!isVideoActive()) return;
    const now = performance.now();
    if (eventName === "timeupdate" && now - lastVideoSync < 400) return;
    lastVideoSync = now;
    if (eventName === "play" || eventName === "pause" || eventName === "seeked" || eventName === "timeupdate") {
      updateSlideControls();
    }
    sendToProjector({
      type: "video-sync",
      currentTime: videoPlayer.currentTime,
      paused: videoPlayer.paused
    });
  });
}

async function loadConnectedFolder() {
  if (!connectedDirectory) return;
  folderName.textContent = connectedDirectory.name;
  folderFiles.replaceChildren();
  const mediaFiles = [];
  for await (const entry of connectedDirectory.values()) {
    if (entry.kind !== "file") continue;
    const extension = entry.name.split(".").pop().toLowerCase();
    if (["pptx", "mp4", "mp3", "wav", "ogg", "m4a", "aac", "flac"].includes(extension)) {
      mediaFiles.push({ entry, extension });
    }
  }
  mediaFiles.sort((left, right) => left.entry.name.localeCompare(right.entry.name));
  const folderQueueItems = mediaFiles
    .filter(({ extension }) => extension === "pptx" || extension === "mp4")
    .map(({ entry, extension }) => ({
      id: `folder-${entry.name}`,
      name: entry.name,
      size: null,
      kind: extension,
      getFile: () => entry.getFile()
    }));
  if (folderQueueItems.length > 0) {
    const activeName = mediaQueue[activeQueueIndex]?.name;
    mediaQueue = folderQueueItems;
    activeQueueIndex = activeName ? mediaQueue.findIndex((item) => item.name === activeName) : -1;
    renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
  }
  if (!mediaFiles.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "folder-empty";
    emptyMessage.textContent = "No PPTX, MP4, or audio files found in this folder.";
    folderFiles.append(emptyMessage);
    return;
  }
  for (const { entry, extension } of mediaFiles) {
    const button = document.createElement("button");
    const kind = document.createElement("span");
    const name = document.createElement("span");
    button.type = "button";
    button.className = "folder-file";
    kind.className = `folder-file-kind${extension === "pptx" || extension === "mp4" ? "" : " audio-kind"}`;
    kind.textContent = extension === "pptx" ? "PPTX" : extension === "mp4" ? "MP4" : "AUDIO";
    name.className = "folder-file-name";
    name.textContent = entry.name;
    button.append(kind, name);
    button.addEventListener("click", async () => {
      try {
        const file = await entry.getFile();
        if (["mp3", "wav", "ogg", "m4a", "aac", "flac"].includes(extension)) {
          loadAudioFile(file);
        } else {
          const queueIndex = mediaQueue.findIndex((item) => item.name === entry.name);
          await openContentFile(file, queueIndex >= 0 ? { queueIndex } : {});
        }
      } catch (error) {
        console.error(`Could not open ${entry.name} from the connected folder.`, error);
        alert(error.message || `Could not open ${entry.name}. Check that the folder is still available.`);
      }
    });
    folderFiles.append(button);
  }
}

connectFolderButton.addEventListener("click", async () => {
  if (!window.showDirectoryPicker) {
    alert("Folder access requires a recent version of Microsoft Edge or Google Chrome. You can still choose individual files.");
    return;
  }
  try {
    connectedDirectory = await window.showDirectoryPicker({ mode: "read" });
    folderBrowser.classList.remove("hidden");
    await loadConnectedFolder();
  } catch (error) {
    if (error.name === "AbortError") return;
    console.error("Could not connect to the selected folder.", error);
    alert("Could not open that folder. Check the browser’s folder access permission and try again.");
  }
});

document.querySelector("#refresh-folder").addEventListener("click", () => {
  loadConnectedFolder().catch((error) => {
    console.error("Could not refresh the connected folder.", error);
    alert("Could not refresh the folder. Reconnect it and try again.");
  });
});

function stopAutoplay() {
  if (autoplayTimer) clearInterval(autoplayTimer);
  autoplayTimer = null;
  syncRemoteState();
}

function startAutoplay() {
  stopAutoplay();
  if (!slideCount) return;
  autoplayTimer = setInterval(() => {
    const effectCount = slideAnimations[slideIndex]?.length ?? 0;
    if (slideIndex >= slideCount - 1 && animationStep >= effectCount) {
      stopAutoplay();
      autoplayToggle.checked = false;
      intervalRow.classList.add("hidden");
      return;
    }
    nextPresentationStep();
  }, Number(intervalSelect.value) * 1000);
  syncRemoteState();
}

autoplayToggle.addEventListener("change", () => {
  intervalRow.classList.toggle("hidden", !autoplayToggle.checked);
  if (autoplayToggle.checked) startAutoplay();
  else stopAutoplay();
});
aspectRatioSelect.addEventListener("change", () => {
  applyStageAspectRatio(naturalStageRatio);
  if (pptxPreviewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  }
  sendToProjector({ type: "aspect-ratio", mode: aspectRatioSelect.value });
});
intervalSelect.addEventListener("change", () => {
  if (autoplayToggle.checked) startAutoplay();
});

function showMusicControls(track, label) {
  audioControls.classList.remove("hidden");
  audioTitle.textContent = label;
  musicTrack = track;
  audioToggle.textContent = musicPlaying ? "Ⅱ" : "▶";
  audioToggle.setAttribute("aria-label", musicPlaying ? "Pause music" : "Play music");
  audioTime.textContent = "00:00";
  audioProgress.style.width = "0%";
}

function formatTime(seconds) {
  const minutes = Math.floor(seconds / 60);
  const remainder = Math.floor(seconds % 60);
  return `${String(minutes).padStart(2, "0")}:${String(remainder).padStart(2, "0")}`;
}

function clearGeneratedSound() {
  if (musicTimer) clearInterval(musicTimer);
  musicTimer = null;
  for (const node of soundNodes) {
    try { node.stop(); } catch { /* Nodes may already have stopped. */ }
  }
  soundNodes = [];
  musicPlaying = false;
  musicElapsed = 0;
}

function playGeneratedNote() {
  if (!musicPlaying || muted || !audioContext || !tracks[musicTrack]) return;
  const track = tracks[musicTrack];
  const chordIndex = Math.floor(musicElapsed / track.duration) % track.chords.length;
  for (const frequency of track.chords[chordIndex]) {
    const oscillator = audioContext.createOscillator();
    const gain = audioContext.createGain();
    oscillator.type = track.waveform;
    oscillator.frequency.value = frequency;
    gain.gain.setValueAtTime(0, audioContext.currentTime);
    gain.gain.linearRampToValueAtTime(0.022 / track.chords[chordIndex].length, audioContext.currentTime + 0.35);
    gain.gain.exponentialRampToValueAtTime(0.001, audioContext.currentTime + track.duration * 0.95);
    oscillator.connect(gain).connect(musicGain);
    oscillator.start();
    oscillator.stop(audioContext.currentTime + track.duration);
    soundNodes.push(oscillator);
    oscillator.addEventListener("ended", () => {
      soundNodes = soundNodes.filter((node) => node !== oscillator);
    }, { once: true });
  }
  musicElapsed += track.duration;
  audioTime.textContent = formatTime(musicElapsed);
  audioProgress.style.width = `${(musicElapsed % (track.duration * track.chords.length)) / (track.duration * track.chords.length) * 100}%`;
}

async function playMusic() {
  if (musicTrack === "upload") {
    await uploadedAudio.play();
    musicPlaying = true;
    audioToggle.textContent = "Ⅱ";
    audioToggle.setAttribute("aria-label", "Pause music");
    return;
  }
  if (!tracks[musicTrack]) return;
  audioContext ??= new AudioContext();
  if (!musicGain) {
    musicGain = audioContext.createGain();
    musicGain.gain.value = muted ? 0 : 0.65;
    musicGain.connect(audioContext.destination);
  }
  if (audioContext.state === "suspended") await audioContext.resume();
  musicPlaying = true;
  audioToggle.textContent = "Ⅱ";
  audioToggle.setAttribute("aria-label", "Pause music");
  playGeneratedNote();
  musicTimer = setInterval(playGeneratedNote, tracks[musicTrack].duration * 1000);
}

function pauseMusic() {
  musicPlaying = false;
  audioToggle.textContent = "▶";
  audioToggle.setAttribute("aria-label", "Play music");
  if (musicTrack === "upload") {
    uploadedAudio.pause();
  } else if (musicTimer) {
    clearInterval(musicTimer);
    musicTimer = null;
  }
}

musicSelect.addEventListener("change", () => {
  pauseMusic();
  clearGeneratedSound();
  uploadedAudio.pause();
  uploadedAudio.removeAttribute("src");
  revokeUrl(audioUrl);
  audioUrl = null;
  customAudioName.classList.add("hidden");
  if (musicSelect.value === "none") {
    audioControls.classList.add("hidden");
    musicTrack = "none";
    return;
  }
  showMusicControls(musicSelect.value, tracks[musicSelect.value].name);
});

function loadAudioFile(file) {
  if (!file.type.startsWith("audio/")) {
    throw new Error("Choose a supported audio file.");
  }
  pauseMusic();
  clearGeneratedSound();
  revokeUrl(audioUrl);
  audioUrl = URL.createObjectURL(file);
  uploadedAudio.src = audioUrl;
  musicSelect.value = "none";
  musicTrack = "upload";
  customAudioName.textContent = file.name;
  customAudioName.classList.remove("hidden");
  showMusicControls("upload", file.name);
}

musicInput.addEventListener("change", () => {
  const file = musicInput.files?.[0];
  musicInput.value = "";
  if (!file) return;
  try {
    loadAudioFile(file);
  } catch (error) {
    alert(error.message);
  }
});

uploadedAudio.addEventListener("timeupdate", () => {
  if (musicTrack !== "upload" || !Number.isFinite(uploadedAudio.duration)) return;
  audioTime.textContent = formatTime(uploadedAudio.currentTime);
  audioProgress.style.width = `${uploadedAudio.currentTime / uploadedAudio.duration * 100}%`;
});

audioToggle.addEventListener("click", () => {
  if (musicPlaying) pauseMusic();
  else playMusic().catch((error) => {
    console.error("Could not play the selected music.", error);
    alert("The selected audio could not be played.");
  });
});

muteButton.addEventListener("click", () => {
  muted = !muted;
  muteButton.textContent = muted ? "♩" : "♫";
  muteButton.setAttribute("aria-label", muted ? "Unmute music" : "Mute music");
  if (musicTrack === "upload") uploadedAudio.muted = muted;
  else if (musicGain) musicGain.gain.setTargetAtTime(muted ? 0 : 0.65, audioContext.currentTime, 0.03);
});

function updateMusicOnEnter() {
  if (musicTrack !== "none" && !musicPlaying) playMusic().catch((error) => {
    console.error("Could not start presentation music.", error);
  });
}

async function togglePresentation() {
  if (document.fullscreenElement) {
    await document.exitFullscreen();
    return;
  }
  document.body.classList.add("is-presenting");
  try {
    await document.documentElement.requestFullscreen();
    stageFrame.style.width = `${Math.min(window.innerWidth, window.innerHeight * stageRatio)}px`;
  } catch {
    document.body.classList.remove("is-presenting");
    stageFrame.style.removeProperty("width");
  }
  updateMusicOnEnter();
  if (autoplayToggle.checked) startAutoplay();
}

presentButton.addEventListener("click", togglePresentation);

document.addEventListener("fullscreenchange", () => {
  if (!document.fullscreenElement) {
    document.body.classList.remove("is-presenting");
    stageFrame.style.removeProperty("width");
    stopAutoplay();
    if (autoplayToggle.checked && slideCount > 0) startAutoplay();
  }
});

window.addEventListener("resize", () => {
  if (document.fullscreenElement) {
    stageFrame.style.width = `${Math.min(window.innerWidth, window.innerHeight * stageRatio)}px`;
  }
  if (pptxPreviewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      const currentAnimations = slideAnimations[slideIndex] ?? [];
      restoreSlideAnimationProgress(pptxContainer, slideIndex, currentAnimations, animationStep);
    });
  }
});

document.querySelector("#fullscreen-button").addEventListener("click", togglePresentation);

document.addEventListener("keydown", (event) => {
  if (event.target instanceof HTMLInputElement || event.target instanceof HTMLSelectElement) return;
  if (isVideoActive()) {
    if (event.key === " ") {
      event.preventDefault();
      if (videoPlayer.paused) videoPlayer.play().catch(() => {});
      else videoPlayer.pause();
    } else if (event.key === "ArrowRight") {
      event.preventDefault();
      const duration = Number.isFinite(videoPlayer.duration) ? videoPlayer.duration : Infinity;
      videoPlayer.currentTime = Math.min(duration, videoPlayer.currentTime + 10);
      updateSlideControls();
    } else if (event.key === "ArrowLeft") {
      event.preventDefault();
      videoPlayer.currentTime = Math.max(0, videoPlayer.currentTime - 10);
      updateSlideControls();
    } else if (event.key === "Escape") {
      document.body.classList.remove("is-presenting");
    }
    return;
  }
  if (event.key === "ArrowRight" || event.key === " ") {
    if (slideCount) {
      event.preventDefault();
      nextPresentationStep();
    }
  } else if (event.key === "ArrowLeft" && slideCount) {
    event.preventDefault();
    previousPresentationStep();
  } else if (event.key === "Escape") {
    document.body.classList.remove("is-presenting");
  }
});

window.addEventListener("beforeunload", () => {
  revokeUrl(currentFileUrl);
  revokeUrl(audioUrl);
  sendToProjector({ type: "presenter-closed" });
  projectorChannel?.close();
  remoteEventSource?.close();
  if (audioContext) audioContext.close();
});

function syncRemoteState() {
  const effectCount = slideAnimations[slideIndex]?.length ?? 0;
  fetch("/api/remote/state", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session: remoteSessionId,
      state: {
        title: title.textContent || "Untitled presentation",
        kind: isVideoActive() ? "mp4" : slideCount > 0 ? "pptx" : "none",
        slideCount,
        slideIndex,
        animationStep,
        effectCount,
        videoPaused: videoPlayer.paused,
        videoTime: Math.floor(videoPlayer.currentTime || 0),
        videoDuration: Math.floor(videoPlayer.duration || 0),
        autoplay: Boolean(autoplayToggle.checked),
        musicPlaying: Boolean(musicPlaying),
        hasContent: Boolean(currentContentFile),
        activeQueueIndex,
        queue: mediaQueue.map((item, index) => ({
          index,
          name: item.name.replace(/\.(pptx|mp4)$/i, ""),
          kind: item.kind
        }))
      }
    })
  }).catch(() => {});
}

function jumpToFirstSlide() {
  if (!slideCount) return;
  slideIndex = 0;
  animationStep = 0;
  pptxPreviewer?.renderSingleSlide(0);
  resetSlideAnimations(pptxContainer, 0, slideAnimations[0] ?? []);
  playSlideTransition(pptxContainer, 0, slideTransitions[0]);
  fitCurrentSlide();
  updateSlideControls();
  sendToProjector({ type: "slide", index: 0, transition: slideTransitions[0], animationStep: 0 });
}

function handleRemoteCommand({ action, payload }) {
  if (action === "video-toggle" && isVideoActive()) {
    if (videoPlayer.paused) videoPlayer.play().catch(() => {});
    else videoPlayer.pause();
    return;
  }
  if (isVideoActive() && (action === "next" || action === "prev" || action === "first")) {
    if (action === "first") {
      videoPlayer.currentTime = 0;
    } else if (action === "prev") {
      videoPlayer.currentTime = Math.max(0, videoPlayer.currentTime - 10);
    } else if (action === "next") {
      const duration = Number.isFinite(videoPlayer.duration) ? videoPlayer.duration : Infinity;
      videoPlayer.currentTime = Math.min(duration, videoPlayer.currentTime + 10);
    }
    updateSlideControls();
    return;
  }
  if (action === "next") nextPresentationStep();
  else if (action === "prev") previousPresentationStep();
  else if (action === "first") jumpToFirstSlide();
  else if (action === "queue-play" && Number.isInteger(payload?.index)) playQueueItem(payload.index);
  else if (action === "queue-prev" && activeQueueIndex > 0) playQueueItem(activeQueueIndex - 1);
  else if (action === "queue-next" && activeQueueIndex < mediaQueue.length - 1) playQueueItem(activeQueueIndex + 1);
  else if (action === "toggle-autoplay") {
    autoplayToggle.checked = !autoplayToggle.checked;
    autoplayToggle.dispatchEvent(new Event("change"));
  } else if (action === "toggle-music") {
    if (musicTrack !== "none" || uploadedAudio.src) {
      audioToggle.click();
      setTimeout(syncRemoteState, 80);
    }
  }
}

function connectRemoteRelay() {
  if (typeof EventSource === "undefined") return;
  remoteEventSource = new EventSource(`/api/remote/events?session=${encodeURIComponent(remoteSessionId)}&role=presenter`);
  remoteEventSource.addEventListener("remote-count", (event) => {
    const { count } = JSON.parse(event.data);
    remoteBadge.textContent = String(count);
    remoteBadge.classList.toggle("hidden", count <= 0);
    remoteStatusText.textContent = count > 0
      ? `${count} phone${count > 1 ? "s" : ""} connected`
      : "Waiting for phone connection…";
  });
  remoteEventSource.addEventListener("command", (event) => {
    handleRemoteCommand(JSON.parse(event.data));
  });
}

async function renderRemoteQr(url) {
  remoteUrlInput.value = url;
  await QRCode.toCanvas(remoteQrCanvas, url, {
    width: 220,
    margin: 1,
    color: { dark: "#15111e", light: "#ffffff" }
  });
}

function buildRemoteUrl(hostIp) {
  const port = location.port ? `:${location.port}` : "";
  const protocol = location.protocol || "http:";
  const host = hostIp ? `${hostIp}${port}` : location.host;
  return `${protocol}//${host}/remote.html?session=${encodeURIComponent(remoteSessionId)}`;
}

async function openRemoteModal() {
  remoteModal.classList.remove("hidden");
  let ips = [];
  try {
    const response = await fetch("/api/remote/info");
    if (response.ok) {
      const info = await response.json();
      ips = Array.isArray(info.ips) ? info.ips : [];
    }
  } catch {
    ips = [];
  }

  remoteHostSelect.replaceChildren();
  if (ips.length > 1) {
    ips.forEach((ip) => {
      const option = document.createElement("option");
      option.value = ip;
      option.textContent = ip;
      remoteHostSelect.appendChild(option);
    });
    remoteHostRow.classList.remove("hidden");
  } else {
    remoteHostRow.classList.add("hidden");
  }

  await renderRemoteQr(buildRemoteUrl(ips[0] || ""));
  syncRemoteState();
}

function closeRemoteModal() {
  remoteModal.classList.add("hidden");
}

remoteButton.addEventListener("click", openRemoteModal);
remoteModalClose.addEventListener("click", closeRemoteModal);
remoteModalBackdrop.addEventListener("click", closeRemoteModal);
remoteHostSelect.addEventListener("change", () => {
  renderRemoteQr(buildRemoteUrl(remoteHostSelect.value));
});
remoteCopyButton.addEventListener("click", async () => {
  try {
    await navigator.clipboard.writeText(remoteUrlInput.value);
    remoteCopyButton.textContent = "Copied";
    setTimeout(() => { remoteCopyButton.textContent = "Copy"; }, 1500);
  } catch {
    remoteUrlInput.select();
  }
});

connectRemoteRelay();

function renderMediaQueue() {
  queueCount.textContent = `${mediaQueue.length} item${mediaQueue.length === 1 ? "" : "s"}`;
  queuePrevButton.disabled = mediaQueue.length === 0 || activeQueueIndex <= 0;
  queueNextButton.disabled = mediaQueue.length === 0 || activeQueueIndex >= mediaQueue.length - 1;
  queueStrip.replaceChildren();
  if (mediaQueue.length === 0) {
    queueStrip.append(queueEmpty);
    syncRemoteState();
    return;
  }

  mediaQueue.forEach((item, index) => {
    const isActive = index === activeQueueIndex;
    const card = document.createElement("div");
    card.className = `queue-item${isActive ? " is-active" : ""}`;
    card.tabIndex = 0;
    card.setAttribute("role", "button");
    card.setAttribute("aria-label", `Open ${item.name}`);

    const top = document.createElement("div");
    top.className = "queue-item-top";
    const idx = document.createElement("span");
    idx.className = "queue-item-index";
    idx.textContent = String(index + 1).padStart(2, "0");
    const kind = document.createElement("span");
    kind.className = `queue-item-kind${item.kind === "mp4" ? " is-video" : ""}`;
    kind.textContent = item.kind === "mp4" ? "VIDEO" : "SLIDE";
    top.append(idx, kind);

    const name = document.createElement("div");
    name.className = "queue-item-name";
    name.title = item.name;
    name.textContent = item.name.replace(/\.(pptx|mp4)$/i, "");

    const controls = document.createElement("div");
    controls.className = "queue-item-controls";
    if (isActive) {
      const status = document.createElement("span");
      status.className = "queue-item-status";
      status.textContent = "ACTIVE";
      controls.append(status);
    }

    const btns = document.createElement("div");
    btns.className = "queue-item-btns";

    const moveLeft = document.createElement("button");
    moveLeft.type = "button";
    moveLeft.className = "queue-mini-btn";
    moveLeft.textContent = "‹";
    moveLeft.title = "Move left";
    moveLeft.disabled = index === 0;
    moveLeft.addEventListener("click", (event) => {
      event.stopPropagation();
      moveQueueItem(index, -1);
    });

    const moveRight = document.createElement("button");
    moveRight.type = "button";
    moveRight.className = "queue-mini-btn";
    moveRight.textContent = "›";
    moveRight.title = "Move right";
    moveRight.disabled = index === mediaQueue.length - 1;
    moveRight.addEventListener("click", (event) => {
      event.stopPropagation();
      moveQueueItem(index, 1);
    });

    const removeBtn = document.createElement("button");
    removeBtn.type = "button";
    removeBtn.className = "queue-mini-btn";
    removeBtn.textContent = "×";
    removeBtn.title = "Remove from sequence";
    removeBtn.addEventListener("click", (event) => {
      event.stopPropagation();
      removeQueueItem(index);
    });

    btns.append(moveLeft, moveRight, removeBtn);
    controls.append(btns);
    card.append(top, name, controls);

    const activate = () => playQueueItem(index);
    card.addEventListener("click", activate);
    card.addEventListener("keydown", (event) => {
      if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        activate();
      }
    });

    queueStrip.append(card);
  });
  syncRemoteState();
}

async function playQueueItem(index) {
  const item = mediaQueue[index];
  if (!item) return;
  try {
    const file = await item.getFile();
    await openContentFile(file, { queueIndex: index });
  } catch (error) {
    alert(error.message || `Could not open ${item.name}.`);
  }
}

function moveQueueItem(index, delta) {
  const target = index + delta;
  if (target < 0 || target >= mediaQueue.length) return;
  const [moved] = mediaQueue.splice(index, 1);
  mediaQueue.splice(target, 0, moved);
  if (activeQueueIndex === index) activeQueueIndex = target;
  else if (activeQueueIndex === target) activeQueueIndex = index;
  renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
}

function removeQueueItem(index) {
  const wasActive = index === activeQueueIndex;
  mediaQueue.splice(index, 1);
  if (wasActive) {
    activeQueueIndex = -1;
    resetMedia();
  } else if (activeQueueIndex > index) {
    activeQueueIndex -= 1;
  }
  renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
}

queueFilesInput.addEventListener("change", async () => {
  const files = Array.from(queueFilesInput.files ?? []);
  queueFilesInput.value = "";
  if (files.length === 0) return;
  const validFiles = files.filter((file) => {
    const lower = file.name.toLowerCase();
    return lower.endsWith(".pptx") || file.type === "video/mp4" || lower.endsWith(".mp4");
  });
  if (validFiles.length === 0) {
    alert("Choose .pptx or .mp4 files.");
    return;
  }
  const firstNewIndex = mediaQueue.length;
  for (const file of validFiles) {
    const lower = file.name.toLowerCase();
    mediaQueue.push({
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: file.name,
      size: file.size,
      kind: lower.endsWith(".pptx") ? "pptx" : "mp4",
      getFile: async () => file
    });
  }
  renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
  if (!currentContentFile) {
    await playQueueItem(firstNewIndex);
  }
});

queuePrevButton.addEventListener("click", () => {
  if (activeQueueIndex > 0) playQueueItem(activeQueueIndex - 1);
});

queueNextButton.addEventListener("click", () => {
  if (activeQueueIndex < mediaQueue.length - 1) playQueueItem(activeQueueIndex + 1);
});

queueCollapseButton.addEventListener("click", () => {
  const collapsed = queueDock.classList.toggle("is-collapsed");
  queueCollapseButton.textContent = collapsed ? "▴" : "▾";
  queueCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

videoPlayer.addEventListener("ended", () => {
  if (autoplayToggle.checked && activeQueueIndex >= 0 && activeQueueIndex < mediaQueue.length - 1) {
    playQueueItem(activeQueueIndex + 1);
  }
});

renderMediaQueue();

function clearSlideStrip() {
  slideThumbObserver?.disconnect();
  slideThumbObserver = null;
  slideStripDock.classList.add("hidden");
  slideStrip.replaceChildren();
  slideStripCount.textContent = "0 slides";
}

function renderSlideThumbnail(previewer, frame, index) {
  if (!previewer?.htmlRender || !previewer.pptx?.slides?.[index]) return;
  const render = previewer.htmlRender;
  const prevWrapper = render.wrapper;
  const prevScale = render.scale;
  const prevPort = render.renderPort;
  const prevViewPort = render.options.viewPort;
  const thumbW = frame.clientWidth || 130;
  const thumbH = frame.clientHeight || 73;
  const thumbScale = Math.min(thumbW / previewer.pptx.width, thumbH / previewer.pptx.height);
  try {
    frame.replaceChildren();
    render.wrapper = frame;
    render.scale = thumbScale;
    render.renderPort = {
      width: previewer.pptx.width * thumbScale,
      height: previewer.pptx.height * thumbScale,
      left: 0,
      top: 0
    };
    render.options.viewPort = { width: thumbW, height: thumbH };
    render.renderSlide(index);
    const rendered = frame.firstElementChild;
    if (rendered) {
      rendered.style.position = "relative";
      rendered.style.top = `${Math.max(0, Math.round((thumbH - previewer.pptx.height * thumbScale) / 2))}px`;
    }
  } finally {
    render.wrapper = prevWrapper;
    render.scale = prevScale;
    render.renderPort = prevPort;
    render.options.viewPort = prevViewPort;
  }
}

function updateActiveSlideThumb() {
  const cards = slideStrip.querySelectorAll(".slide-thumb-card");
  cards.forEach((card, index) => {
    const active = index === slideIndex;
    card.classList.toggle("is-active", active);
    if (active) {
      card.scrollIntoView({ behavior: "smooth", block: "nearest", inline: "center" });
    }
  });
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbH = Math.max(58, Math.min(96, Math.round(130 / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}`;
    card.dataset.slideIndex = String(i);
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    label.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (i !== slideIndex) {
        moveSlide(i - slideIndex);
      }
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);

  slideThumbObserver = new IntersectionObserver((entries) => {
    for (const entry of entries) {
      if (!entry.isIntersecting) continue;
      const card = entry.target;
      slideThumbObserver?.unobserve(card);
      const idx = Number(card.dataset.slideIndex);
      const frame = card.querySelector(".slide-thumb-frame");
      if (frame && Number.isInteger(idx) && pptxPreviewer === previewer) {
        renderSlideThumbnail(previewer, frame, idx);
      }
    }
  }, { root: slideStrip, rootMargin: "140px" });

  slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
    slideThumbObserver.observe(card);
  });
}

slideStripCollapseButton.addEventListener("click", () => {
  const collapsed = slideStripDock.classList.toggle("is-collapsed");
  slideStripCollapseButton.textContent = collapsed ? "▴" : "▾";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
});

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}
