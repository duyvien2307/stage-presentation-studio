import QRCode from "qrcode";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import { playSlideTransition, readSlideTransition } from "../effects/presentation-effects.js";
import {
  applySlideAnimation,
  readSlideAnimationsForSlide,
  resetSlideAnimations,
  restoreSlideAnimationProgress
} from "../effects/slide-animations.js";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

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
const stageImage = document.querySelector("#stage-image");
const pdfCanvas = document.querySelector("#pdf-canvas");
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
const skipEffectsButton = document.querySelector("#skip-effects");
const videoLoopButton = document.querySelector("#video-loop-button");
const freezeButton = document.querySelector("#freeze-button");
const standbyButton = document.querySelector("#standby-button");
const connectAudioFolderButton = document.querySelector("#connect-audio-folder");
const audioFolderBrowser = document.querySelector("#audio-folder-browser");
const audioFolderName = document.querySelector("#audio-folder-name");
const audioFolderFiles = document.querySelector("#audio-folder-files");
const audioControls = document.querySelector("#audio-controls");
const audioToggle = document.querySelector("#audio-toggle");
const audioTitle = document.querySelector("#audio-track-title");
const audioTime = document.querySelector("#audio-time");
const audioProgress = document.querySelector("#audio-progress");
const fadeOutButton = document.querySelector("#fade-out-button");
const muteButton = document.querySelector("#mute-button");
const uploadedAudio = document.querySelector("#uploaded-audio");
const customAudioName = document.querySelector("#custom-audio-name");
const autoplayToggle = document.querySelector("#autoplay-toggle");
const renderEngineSelect = document.querySelector("#render-engine-select");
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
const wingLeftButton = document.querySelector("#wing-left-button");
const wingRightButton = document.querySelector("#wing-right-button");
const wingAspectSelect = document.querySelector("#wing-aspect-select");
const wingLeftModeSelect = document.querySelector("#wing-left-mode");
const wingRightModeSelect = document.querySelector("#wing-right-mode");
const wingLeftFileInput = document.querySelector("#wing-left-file");
const wingRightFileInput = document.querySelector("#wing-right-file");
const detectScreensButton = document.querySelector("#detect-screens-btn");
const displayRoutingStatus = document.querySelector("#display-routing-status");
const displayRoutingList = document.querySelector("#display-routing-list");
const screenTargetSelects = {
  left: document.querySelector("#screen-target-left"),
  main: document.querySelector("#screen-target-main"),
  right: document.querySelector("#screen-target-right")
};
const standbyLogoInput = document.querySelector("#standby-logo-input");
const standbyLogoReset = document.querySelector("#standby-logo-reset");
const saveShowBtn = document.querySelector("#save-show-btn");
const loadShowInput = document.querySelector("#load-show-input");

let currentFileUrl = null;
let currentContentFile = null;
let audioUrl = null;
let connectedDirectory = null;
let audioDirectory = null;
let audioFolderTrackNames = [];
let detectedDisplays = [];
const stageScreens = {
  main: { role: "main", label: "Main screen", button: projectorButton, window: null, channel: null, acked: false, mode: "mirror", customFile: null, targetDisplayIndex: null },
  left: { role: "left", label: "Left wing", button: wingLeftButton, window: null, channel: null, acked: false, mode: "mirror", customFile: null, targetDisplayIndex: null },
  right: { role: "right", label: "Right wing", button: wingRightButton, window: null, channel: null, acked: false, mode: "mirror", customFile: null, targetDisplayIndex: null }
};
const remoteSessionId = (crypto.randomUUID?.() ?? `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`);
let remoteEventSource = null;
let mediaQueue = [];
let activeQueueIndex = -1;
let slideThumbObserver = null;
let lastVideoSync = 0;
let pptxModulePromise = null;
let pptxPreviewer = null;
let pdfDoc = null;
let pdfRenderTask = null;
let hdSlideUrls = [];
let hdSlideSteps = [];
let hdDeckMeta = null;
let contentLoadGeneration = 0;
let remoteToken = "";
let freezeActive = false;
let standbyActive = false;
let videoLoop = false;
let standbyLogoUrl = localStorage.getItem("stage-standby-logo") || "/brand-logo.jpg";
let savedHiddenByFile = {};
let savedQueueOrder = [];
let savedActiveFileName = "";
let savedActiveSlideIndex = 0;
const PPTX_CACHE_LIMIT = 3;
const pptxDeckCache = new Map();

function getDeckCacheKey(file) {
  return `${renderEngineSelect.value}:${file.name}:${file.size}:${file.lastModified || 0}`;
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
let hiddenSlides = new Set();
let animationStep = 0;
let stageRatio = 16 / 9;
let naturalStageRatio = 16 / 9;
let autoplayTimer = null;
let musicPlaying = false;
let muted = false;
let musicTrack = "none";
let audioFadeRaf = 0;
let audioFadeTimer = null;

function setLoading(loading, message = "Preparing your presentation…") {
  loadingOverlay.classList.toggle("hidden", !loading);
  document.querySelector("#loading-message").textContent = message;
}

function revokeUrl(url) {
  if (url) URL.revokeObjectURL(url);
}

function getFileKind(fileOrName) {
  const name = typeof fileOrName === "string" ? fileOrName : fileOrName?.name || "";
  const type = typeof fileOrName === "string" ? "" : fileOrName?.type || "";
  const lower = name.toLowerCase();
  if (lower.endsWith(".pptx")) return "pptx";
  if (type === "video/mp4" || lower.endsWith(".mp4")) return "mp4";
  if (type === "application/pdf" || lower.endsWith(".pdf")) return "pdf";
  if (type.startsWith("image/") || /\.(png|jpe?g|webp|gif)$/i.test(lower)) return "image";
  return null;
}

function getBaseTitle(name) {
  return String(name || "").replace(/\.(pptx|mp4|pdf|png|jpe?g|webp|gif)$/i, "");
}

function getWingTitlePayload() {
  return {
    type: "title-update",
    title: title.textContent || "Untitled presentation",
    subtitle: slideCount > 0 ? `Slide ${slideIndex + 1} / ${slideCount}` : (isVideoActive() ? "Video" : ""),
    logoUrl: standbyLogoUrl
  };
}

function syncWingTitleScreens() {
  const payload = getWingTitlePayload();
  for (const wingRole of ["left", "right"]) {
    if (stageScreens[wingRole].mode === "title") {
      sendToScreen(wingRole, payload);
    }
  }
}

function sendToScreen(role, message) {
  const screenState = stageScreens[role];
  if (!screenState?.channel || !screenState.window || screenState.window.closed) return;
  if (
    role === "main" &&
    freezeActive &&
    ["content", "slide", "animation-step", "reset", "video-sync"].includes(message?.type)
  ) {
    return;
  }
  try {
    screenState.channel.postMessage(message);
  } catch (error) {
    console.error(`Could not sync presentation to ${screenState.label}.`, error);
    projectorHint.textContent = `Could not share this file with ${screenState.label}. Reopen it and try again.`;
    projectorHint.classList.remove("hidden");
  }
}

function sendToProjector(message) {
  if (message?.type === "aspect-ratio") {
    sendToScreen("main", { type: "aspect-ratio", mode: aspectRatioSelect.value });
    sendToScreen("left", { type: "aspect-ratio", mode: wingAspectSelect.value });
    sendToScreen("right", { type: "aspect-ratio", mode: wingAspectSelect.value });
    return;
  }
  sendToScreen("main", message);
  for (const wingRole of ["left", "right"]) {
    if (stageScreens[wingRole].mode === "mirror") {
      sendToScreen(wingRole, message);
    }
  }
}

function syncScreenContent(role) {
  const screenState = stageScreens[role];
  if (!screenState?.channel || !screenState.window || screenState.window.closed) return;
  const aspectMode = role === "main" ? aspectRatioSelect.value : wingAspectSelect.value;

  if (role !== "main" && screenState.mode === "brand") {
    sendToScreen(role, { type: "content", kind: "brand", logoUrl: standbyLogoUrl, aspectMode });
    return;
  }
  if (role !== "main" && screenState.mode === "title") {
    sendToScreen(role, {
      type: "content",
      kind: "title",
      ...getWingTitlePayload(),
      aspectMode
    });
    return;
  }
  if (role !== "main" && screenState.mode === "custom" && screenState.customFile) {
    const file = screenState.customFile;
    const kind = getFileKind(file) || "image";
    sendToScreen(role, {
      type: "content",
      file,
      kind,
      slideIndex: 0,
      animationStep: 0,
      aspectMode,
      videoTime: 0,
      videoPaused: false
    });
    return;
  }

  if (!currentContentFile) {
    sendToScreen(role, { type: "reset" });
    return;
  }
  if (hdSlideUrls.length > 0 && hdDeckMeta) {
    sendToScreen(role, {
      type: "content",
      kind: "pptx-hd",
      slides: hdSlideUrls,
      slideSteps: hdSlideSteps,
      transitions: slideTransitions,
      width: hdDeckMeta.width,
      height: hdDeckMeta.height,
      slideIndex,
      animationStep,
      aspectMode
    });
    return;
  }
  const kind = getFileKind(currentContentFile) || "mp4";
  sendToScreen(role, {
    type: "content",
    file: currentContentFile,
    kind,
    slideIndex,
    animationStep,
    aspectMode,
    transition: slideTransitions[slideIndex] ?? null,
    videoTime: videoPlayer.currentTime || 0,
    videoPaused: videoPlayer.paused,
    videoLoop
  });
}

function syncContentToProjector() {
  syncScreenContent("main");
  syncScreenContent("left");
  syncScreenContent("right");
}

const ASPECT_PRESETS = {
  "16:9": { ratio: 16 / 9, label: "16:9" },
  "4:3": { ratio: 4 / 3, label: "4:3" },
  "4:3-squeeze": { ratio: 4 / 3, label: "4:3 SQUEEZE", squeeze: true },
  "16:10": { ratio: 16 / 10, label: "16:10" },
  "1:1": { ratio: 1, label: "1:1" },
  "21:9": { ratio: 21 / 9, label: "21:9" },
  "2.35:1": { ratio: 2.35, label: "2.35:1" },
  "9:16": { ratio: 9 / 16, label: "9:16" },
  "3:4": { ratio: 3 / 4, label: "3:4" },
  "2:3": { ratio: 2 / 3, label: "2:3" },
  "1:2": { ratio: 1 / 2, label: "1:2" }
};

function applyStageAspectRatio(naturalRatio = naturalStageRatio) {
  naturalStageRatio = naturalRatio > 0 ? naturalRatio : 16 / 9;
  const mode = aspectRatioSelect.value;
  const preset = ASPECT_PRESETS[mode];
  stageRatio = preset ? preset.ratio : naturalStageRatio;
  stage.dataset.aspect = mode;
  stage.style.aspectRatio = mode === "auto" && !currentContentFile ? "" : `${stageRatio}`;
  videoPlayer.style.objectFit = preset?.squeeze ? "fill" : "";
  const label = preset
    ? preset.label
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
  hdSlideUrls = [];
  hdSlideSteps = [];
  hdDeckMeta = null;
  detachActivePreviewer();
  pdfRenderTask?.cancel();
  pdfRenderTask = null;
  pdfDoc?.destroy();
  pdfDoc = null;
  pdfCanvas.classList.add("hidden");
  stageImage.removeAttribute("src");
  stageImage.classList.add("hidden");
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
  hiddenSlides = new Set();
  animationStep = 0;
  clearSlideStrip();
  updateSlideControls();
  fileChip.classList.add("hidden");
  title.textContent = "Untitled presentation";
  syncContentToProjector();
}

function toggleVideoPlayback() {
  if (!isVideoActive()) return;
  if (videoPlayer.paused) videoPlayer.play().catch(() => {});
  else videoPlayer.pause();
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
    const hasDur = Number.isFinite(videoPlayer.duration) && videoPlayer.duration > 0;
    const remaining = hasDur ? Math.max(0, videoPlayer.duration - (videoPlayer.currentTime || 0)) : 0;
    slideCounter.textContent = hasDur
      ? `${formatVideoTime(videoPlayer.currentTime)} / ${formatVideoTime(videoPlayer.duration)} (-${formatVideoTime(remaining)})`
      : "VIDEO";
  } else {
    previousButton.disabled = !isSlides || (findNextVisibleSlide(slideIndex, -1) === -1 && animationStep === 0);
    nextButton.disabled = !isSlides || (findNextVisibleSlide(slideIndex, 1) === -1 && animationStep >= effectCount);
    previousButton.setAttribute("aria-label", animationStep > 0 ? "Previous effect" : "Previous slide");
    nextButton.setAttribute("aria-label", animationStep < effectCount ? "Play next effect" : "Next slide");
    slideCounter.textContent = isSlides ? `${slideIndex + 1} / ${slideCount}` : "— / —";
  }
  videoLoopButton.classList.toggle("hidden", !isVideo);
  videoLoopButton.classList.toggle("is-active", videoLoop);
  videoLoopButton.setAttribute("aria-pressed", String(videoLoop));
  skipEffectsButton.classList.toggle("hidden", !isSlides || isVideo || Boolean(pdfDoc) || animationStep >= effectCount);
  syncWingTitleScreens();
  syncRemoteState();
}

function findNextVisibleSlide(fromIndex, direction) {
  const step = direction >= 0 ? 1 : -1;
  for (let idx = fromIndex + step; idx >= 0 && idx < slideCount; idx += step) {
    if (!hiddenSlides.has(idx)) return idx;
  }
  return -1;
}

function renderHdSlide(index, step = animationStep, playTransition = true) {
  const stepEntries = hdSlideSteps[index];
  const stepItem = Array.isArray(stepEntries) && stepEntries.length > 1
    ? stepEntries[Math.max(0, Math.min(step, stepEntries.length - 1))]
    : null;
  const url = (typeof stepItem === "string" ? stepItem : stepItem?.url) || hdSlideUrls[index];
  if (!url) return;
  let stageBox = pptxContainer.querySelector(".hd-slide-stage");
  let prevImg = stageBox?.querySelector(".hd-slide-img-prev");
  let img = stageBox?.querySelector(".hd-slide-img");
  if (!stageBox || !img || !prevImg) {
    stageBox = document.createElement("div");
    stageBox.className = "hd-slide-stage pptx-preview-slide-wrapper-0";
    prevImg = document.createElement("img");
    prevImg.className = "hd-slide-img-prev";
    prevImg.alt = "";
    img = document.createElement("img");
    img.className = "hd-slide-img";
    stageBox.append(prevImg, img);
    pptxContainer.replaceChildren(stageBox);
  }
  const fit = aspectRatioSelect.value === "4:3-squeeze" ? "fill" : "contain";
  prevImg.style.objectFit = fit;
  img.style.objectFit = fit;
  if (!playTransition && img.getAttribute("src")) {
    prevImg.src = img.src;
    prevImg.classList.remove("hidden");
  } else {
    prevImg.removeAttribute("src");
    prevImg.classList.add("hidden");
  }
  img.src = url;
  img.alt = `Slide ${index + 1}`;
  img.classList.remove("is-step-fade", "is-step-wipe", "is-step-zoom");
  if (playTransition) {
    playSlideTransition(pptxContainer, 0, slideTransitions[index] ?? null);
  } else {
    const effect = typeof stepItem === "object" && stepItem?.effect ? stepItem.effect : "fade";
    const dur = typeof stepItem === "object" && stepItem?.duration ? stepItem.duration : 280;
    if (effect !== "appear") {
      img.style.setProperty("--hd-step-duration", `${dur}ms`);
      void img.offsetWidth;
      img.classList.add(effect === "wipe" ? "is-step-wipe" : effect === "zoom" ? "is-step-zoom" : "is-step-fade");
    }
  }
}

function jumpToSlide(targetIndex) {
  if (!slideCount) return;
  const clamped = Math.max(0, Math.min(slideCount - 1, targetIndex));
  if (clamped === slideIndex) return;
  slideIndex = clamped;
  animationStep = 0;
  if (pdfDoc) {
    renderPdfPage(slideIndex, contentLoadGeneration);
  } else if (hdSlideUrls.length > 0) {
    renderHdSlide(slideIndex);
  } else {
    pptxPreviewer?.renderSingleSlide(slideIndex);
    resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
    playSlideTransition(pptxContainer, slideIndex, slideTransitions[slideIndex]);
    fitCurrentSlide();
  }
  updateActiveSlideThumb();
  updateSlideControls();
  persistShowToLocalStorage();
  sendToProjector({ type: "slide", index: slideIndex, transition: slideTransitions[slideIndex], animationStep });
}

function moveSlide(direction) {
  if (!slideCount || direction === 0) return;
  const step = direction > 0 ? 1 : -1;
  const nextIndex = Math.abs(direction) === 1
    ? findNextVisibleSlide(slideIndex, step)
    : Math.max(0, Math.min(slideCount - 1, slideIndex + direction));
  if (nextIndex === -1 || nextIndex === slideIndex) return;
  jumpToSlide(nextIndex);
}

function nextPresentationStep() {
  if (!slideCount) return;
  const currentAnimations = slideAnimations[slideIndex] ?? [];
  if (animationStep < currentAnimations.length) {
    if (hdSlideUrls.length > 0) {
      animationStep += 1;
      renderHdSlide(slideIndex, animationStep, false);
    } else {
      applySlideAnimation(pptxContainer, currentAnimations, animationStep);
      animationStep += 1;
    }
    updateSlideControls();
    sendToProjector({ type: "animation-step", index: slideIndex, step: animationStep });
    return;
  }
  if (findNextVisibleSlide(slideIndex, 1) === -1 && activeQueueIndex >= 0 && activeQueueIndex < mediaQueue.length - 1) {
    playQueueItem(activeQueueIndex + 1);
    return;
  }
  moveSlide(1);
}

function skipSlideEffects() {
  if (!slideCount) return;
  const currentAnimations = slideAnimations[slideIndex] ?? [];
  if (animationStep >= currentAnimations.length) return;
  animationStep = currentAnimations.length;
  if (hdSlideUrls.length > 0) {
    renderHdSlide(slideIndex, animationStep, false);
  } else {
    restoreSlideAnimationProgress(pptxContainer, slideIndex, currentAnimations, animationStep);
  }
  updateSlideControls();
  sendToProjector({ type: "animation-step", index: slideIndex, step: animationStep });
}

skipEffectsButton.addEventListener("click", skipSlideEffects);

function previousPresentationStep() {
  if (!slideCount) return;
  if (animationStep > 0) {
    animationStep -= 1;
    if (hdSlideUrls.length > 0) {
      renderHdSlide(slideIndex, animationStep, false);
    } else {
      const currentAnimations = slideAnimations[slideIndex] ?? [];
      restoreSlideAnimationProgress(pptxContainer, slideIndex, currentAnimations, animationStep);
    }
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
    slide.style.left = `${Math.max(0, Math.round((rendererWrapper.clientWidth - slide.offsetWidth) / 2))}px`;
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

async function loadRemainingSlideEffects(presentation, generation, cacheEntry = null, startIndex = 0) {
  const total = presentation?.slides?.length ?? 0;
  for (let i = startIndex; i < total; i += 1) {
    if (generation !== contentLoadGeneration) return;
    let transition = null;
    let animations = [];
    try {
      transition = await readSlideTransition(presentation, i);
      animations = await readSlideAnimationsForSlide(presentation, i);
    } catch (error) {
      console.warn(`Không đọc được hiệu ứng slide ${i + 1}`, error);
    }
    if (generation !== contentLoadGeneration) return;
    slideTransitions[i] = transition;
    slideAnimations[i] = animations;
    if (cacheEntry) {
      cacheEntry.slideTransitions[i] = transition;
      cacheEntry.slideAnimations[i] = animations;
    }
    if (i % 4 === 0) {
      setLoading(true, `Đang đọc hiệu ứng ${i + 1}/${total}…`);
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
  if (typeof ResizeObserver === "function") {
  let resizeRaf = 0;
  const viewportResizeObserver = new ResizeObserver(() => {
    if (!pptxPreviewer) return;
    cancelAnimationFrame(resizeRaf);
    resizeRaf = requestAnimationFrame(() => {
      if (!pptxPreviewer) return;
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  });
  viewportResizeObserver.observe(pptxViewport);
}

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
    if (cached.engine === "powerpoint") {
      hdDeckMeta = cached.hdDeckMeta;
      hdSlideUrls = cached.hdDeckMeta.slides;
      hdSlideSteps = Array.isArray(cached.hdDeckMeta.slideSteps) ? cached.hdDeckMeta.slideSteps : [];
      slideTransitions = Array.isArray(cached.hdDeckMeta.transitions) ? cached.hdDeckMeta.transitions : [];
      slideAnimations = hdSlideSteps.map((urls) => (urls.length > 1 ? new Array(urls.length - 1).fill({ hd: true }) : []));
      hiddenSlides = cached.hiddenSlides ?? new Set();
      applyStageAspectRatio(cached.stageRatio);
      slideCount = cached.slideCount;
      slideIndex = hiddenSlides.has(0) ? Math.max(0, findNextVisibleSlide(-1, 1)) : 0;
      animationStep = 0;
      buildHdSlideStrip(hdSlideUrls, cached.stageRatio);
      renderHdSlide(slideIndex);
      stageLabel.textContent = "POWERPOINT HD READY";
      setLoading(false);
      updateSlideControls();
      syncContentToProjector();
      if (autoplayToggle.checked) startAutoplay();
      return;
    }
    pptxPreviewer = cached.previewer;
    pptxContainer.replaceChildren(cached.slot);
    slideTransitions = cached.slideTransitions;
    slideAnimations = cached.slideAnimations;
    hiddenSlides = cached.hiddenSlides ?? new Set();
    applyStageAspectRatio(cached.stageRatio);
    slideCount = cached.slideCount;
    slideIndex = hiddenSlides.has(0) ? Math.max(0, findNextVisibleSlide(-1, 1)) : 0;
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
  const engineMode = renderEngineSelect.value;
  setLoading(
    true,
    engineMode === "powerpoint" ? "Rendering with PowerPoint HD…" : "Reading PowerPoint file…"
  );
  try {
    if (engineMode === "powerpoint") {
      try {
        const response = await fetch("/api/pptx/render", {
          method: "POST",
          headers: { "Content-Type": "application/octet-stream" },
          body: file
        });
        if (generation !== contentLoadGeneration) return;
        if (response.ok) {
          const data = await response.json();
          if (data?.ok && Array.isArray(data.slides) && data.slides.length > 0) {
            hdDeckMeta = data;
            hdSlideUrls = data.slides;
            hdSlideSteps = Array.isArray(data.slideSteps) ? data.slideSteps : [];
            slideTransitions = Array.isArray(data.transitions) ? data.transitions : [];
            slideAnimations = hdSlideSteps.map((urls) => (urls.length > 1 ? new Array(urls.length - 1).fill({ hd: true }) : []));
            hiddenSlides = new Set();
            const naturalRatio = data.width / data.height;
            applyStageAspectRatio(naturalRatio);
            slideCount = data.count;
            slideIndex = 0;
            animationStep = 0;
            buildHdSlideStrip(hdSlideUrls, naturalRatio);
            renderHdSlide(0);
            cacheDeckEntry(cacheKey, {
              engine: "powerpoint",
              hdDeckMeta: data,
              hiddenSlides,
              stageRatio: naturalRatio,
              slideCount: data.count
            });
            stageLabel.textContent = "POWERPOINT HD READY";
            setLoading(false);
            updateSlideControls();
            syncContentToProjector();
            if (autoplayToggle.checked) startAutoplay();
            return;
          }
        }
      } catch (err) {
        console.warn("[pptx-hd] Falling back to Web Preview:", err);
      }
      if (generation !== contentLoadGeneration) return;
      setLoading(true, "Reading PowerPoint file…");
    }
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
    hiddenSlides = new Set();
    await loadRemainingSlideEffects(presentation, generation);
    if (generation !== contentLoadGeneration) return;
    const naturalRatio = presentation.width / presentation.height;
    applyStageAspectRatio(naturalRatio);
    slideCount = totalSlides;
    slideIndex = 0;
    animationStep = 0;
    buildSlideStrip(previewer);
    requestAnimationFrame(() => {
      if (generation !== contentLoadGeneration) return;
      fitPreviewerToViewport(previewer, pptxViewport);
      resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
      playSlideTransition(pptxContainer, slideIndex, slideTransitions[slideIndex]);
      fitCurrentSlide();
    });
    pptxContainer.scrollTop = 0;
    const cacheEntry = {
      slot,
      previewer,
      slideTransitions,
      slideAnimations,
      hiddenSlides,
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

async function renderPdfPage(index, generation = contentLoadGeneration) {
  if (!pdfDoc || generation !== contentLoadGeneration) return;
  const pageNum = Math.max(1, Math.min(pdfDoc.numPages, index + 1));
  const page = await pdfDoc.getPage(pageNum);
  if (generation !== contentLoadGeneration) return;
  const baseViewport = page.getViewport({ scale: 1 });
  const ratio = baseViewport.width / Math.max(1, baseViewport.height);
  applyStageAspectRatio(ratio);
  const targetWidth = Math.max(640, stage.clientWidth * (window.devicePixelRatio || 1));
  const scale = targetWidth / Math.max(1, baseViewport.width);
  const viewport = page.getViewport({ scale });
  pdfCanvas.width = Math.round(viewport.width);
  pdfCanvas.height = Math.round(viewport.height);
  const ctx = pdfCanvas.getContext("2d");
  pdfRenderTask?.cancel();
  pdfRenderTask = page.render({ canvasContext: ctx, viewport });
  try {
    await pdfRenderTask.promise;
  } catch (error) {
    if (error?.name !== "RenderingCancelledException") {
      console.error("Could not render PDF page.", error);
    }
  }
}

function buildPdfSlideStrip(doc, ratio) {
  clearSlideStrip();
  const total = doc?.numPages || 0;
  if (!total) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${total} page${total === 1 ? "" : "s"}`;

  const thumbW = 148;
  const thumbH = Math.max(66, Math.min(110, Math.round(thumbW / (ratio || 16 / 9))));
  const renderedThumbs = new Set();

  if (typeof IntersectionObserver === "function") {
    slideThumbObserver = new IntersectionObserver((entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const card = entry.target;
        const index = Number(card.dataset.slideIndex);
        if (renderedThumbs.has(index)) continue;
        renderedThumbs.add(index);
        const frame = card.querySelector(".slide-thumb-frame");
        if (frame && pdfDoc === doc) {
          doc.getPage(index + 1).then((page) => {
            if (pdfDoc !== doc) return;
            const vp1 = page.getViewport({ scale: 1 });
            const scale = (frame.clientWidth || thumbW) / Math.max(1, vp1.width);
            const vp = page.getViewport({ scale });
            const canvas = document.createElement("canvas");
            canvas.className = "slide-thumb-img";
            canvas.width = Math.round(vp.width);
            canvas.height = Math.round(vp.height);
            frame.replaceChildren(canvas);
            page.render({ canvasContext: canvas.getContext("2d"), viewport: vp }).promise.catch(() => {});
          }).catch(() => {});
        }
        slideThumbObserver?.unobserve(card);
      }
    }, { root: slideStrip, rootMargin: "120px" });
  }

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < total; i += 1) {
    const isHidden = hiddenSlides.has(i);
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}${isHidden ? " is-hidden-slide" : ""}`;
    card.dataset.slideIndex = String(i);
    card.title = "Click to jump · Double-click to hide/show";
    card.setAttribute("aria-label", `Go to page ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    const numText = document.createElement("span");
    numText.textContent = `Page ${String(i + 1).padStart(2, "0")}`;
    const hiddenTag = document.createElement("span");
    hiddenTag.className = `slide-thumb-hidden-tag${isHidden ? "" : " hidden"}`;
    hiddenTag.textContent = "HIDDEN";
    label.append(numText, hiddenTag);

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (!hiddenSlides.has(i) && i !== slideIndex) {
        jumpToSlide(i);
      }
    });
    card.addEventListener("dblclick", (event) => {
      event.preventDefault();
      toggleSlideHidden(i);
    });
    fragment.append(card);
    slideThumbObserver?.observe(card);
  }
  slideStrip.append(fragment);
}

async function openContentFile(file, options = {}) {
  const kind = getFileKind(file);
  if (!kind) {
    throw new Error("Choose a .pptx, .pdf, .mp4, or image (.png, .jpg, .webp) file.");
  }
  const sizeLimit = kind === "pptx" ? 3 * 1024 ** 3 : 500 * 1024 ** 2;
  if (file.size > sizeLimit) {
    throw new Error(kind === "pptx"
      ? "This PowerPoint file is larger than 3 GB. Choose a smaller file."
      : "This file is larger than 500 MB. Choose a smaller file.");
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
        kind,
        getFile: async () => file
      });
      activeQueueIndex = mediaQueue.length - 1;
    }
  }
  renderMediaQueue();
  currentFileUrl = URL.createObjectURL(file);
  currentContentFile = file;
  savedActiveFileName = file.name;
  persistShowToLocalStorage();
  if (file.size <= 150 * 1024 * 1024) {
    saveFolderHandle("last-file", file);
  }
  if (Array.isArray(savedHiddenByFile[file.name])) {
    hiddenSlides = new Set(savedHiddenByFile[file.name]);
  }
  fileChip.classList.remove("hidden");
  fileType.textContent = kind.toUpperCase();
  fileName.textContent = file.name;
  title.textContent = getBaseTitle(file.name);
  if (kind === "pptx") {
    await openPowerPoint(file, contentLoadGeneration);
  } else if (kind === "pdf") {
    const pdfGeneration = contentLoadGeneration;
    setLoading(true, "Opening PDF document…");
    try {
      const buffer = await file.arrayBuffer();
      if (pdfGeneration !== contentLoadGeneration) return;
      const loadingTask = pdfjsLib.getDocument({ data: buffer });
      pdfDoc = await loadingTask.promise;
      if (pdfGeneration !== contentLoadGeneration) return;
      welcomeCard.classList.add("hidden");
      pdfCanvas.classList.remove("hidden");
      slideCount = pdfDoc.numPages || 0;
      slideIndex = hiddenSlides.has(0) ? Math.max(0, findNextVisibleSlide(-1, 1)) : 0;
      animationStep = 0;
      const firstPage = await pdfDoc.getPage(slideIndex + 1);
      if (pdfGeneration !== contentLoadGeneration) return;
      const vp = firstPage.getViewport({ scale: 1 });
      const ratio = vp.width / Math.max(1, vp.height);
      buildPdfSlideStrip(pdfDoc, ratio);
      await renderPdfPage(slideIndex, pdfGeneration);
      stageLabel.textContent = "PDF READY";
      updateSlideControls();
      syncContentToProjector();
      if (autoplayToggle.checked) startAutoplay();
    } catch (error) {
      if (pdfGeneration === contentLoadGeneration) {
        console.error("Could not open PDF.", error);
        alert("This PDF file could not be opened.");
        resetMedia();
      }
    } finally {
      if (pdfGeneration === contentLoadGeneration) setLoading(false);
    }
  } else if (kind === "image") {
    const imgGeneration = contentLoadGeneration;
    welcomeCard.classList.add("hidden");
    stageImage.classList.remove("hidden");
    stageImage.src = currentFileUrl;
    stageImage.addEventListener("load", () => {
      if (imgGeneration !== contentLoadGeneration) return;
      if (stageImage.naturalWidth && stageImage.naturalHeight) {
        applyStageAspectRatio(stageImage.naturalWidth / stageImage.naturalHeight);
      }
      stageLabel.textContent = "IMAGE READY";
      updateSlideControls();
    }, { once: true });
    stageLabel.textContent = "IMAGE READY";
    syncContentToProjector();
    updateSlideControls();
  } else {
    const videoGeneration = contentLoadGeneration;
    welcomeCard.classList.add("hidden");
    videoPlayer.classList.remove("hidden");
    videoPlayer.loop = videoLoop;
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
  savedActiveFileName = "";
  savedActiveSlideIndex = 0;
  saveFolderHandle("last-file", null);
  resetMedia();
  renderMediaQueue();
  persistShowToLocalStorage();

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

function requestProjectorFullscreen(win) {
  if (!win || win.closed) return;
  try {
    if (!win.document.fullscreenElement) {
      win.document.documentElement.requestFullscreen().catch(() => {});
    }
  } catch {
    // Some browsers require clicking directly inside the projector window for fullscreen
  }
}

function updateScreenButtonsState() {
  for (const screenState of Object.values(stageScreens)) {
    const isOpen = Boolean(screenState.window && !screenState.window.closed);
    screenState.button?.classList.toggle("is-open", isOpen);
  }
  syncRemoteState();
}

function closeScreenWindow(role) {
  const screenState = stageScreens[role];
  if (!screenState) return;
  try {
    screenState.channel?.close();
  } catch {
    // Ignore channel close errors
  }
  screenState.channel = null;
  screenState.acked = false;
  if (screenState.window && !screenState.window.closed) {
    screenState.window.close();
  }
  screenState.window = null;
  updateScreenButtonsState();
}

function openScreenWindow(role, { autoFullscreen = false } = {}) {
  const screenState = stageScreens[role];
  if (!screenState) return;
  if (screenState.window && !screenState.window.closed && screenState.channel) {
    screenState.window.focus();
    syncScreenContent(role);
    if (autoFullscreen) requestProjectorFullscreen(screenState.window);
    updateScreenButtonsState();
    return;
  }
  if (typeof BroadcastChannel === "undefined") {
    alert("This browser does not support projector sync. Try a recent version of Microsoft Edge or Google Chrome.");
    return;
  }
  screenState.channel?.close();
  const channelId = crypto.randomUUID();
  screenState.acked = false;
  screenState.channel = new BroadcastChannel(`stage-projector-${channelId}`);
  screenState.channel.addEventListener("message", ({ data }) => {
    if (data?.type === "projector-ready") {
      syncScreenContent(role);
      if (role === "main" && standbyActive) {
        sendToScreen("main", { type: "standby", active: true, logoUrl: standbyLogoUrl });
      }
      updateScreenButtonsState();
    } else if (data?.type === "content-ack") {
      screenState.acked = true;
      updateScreenButtonsState();
    } else if (data?.type === "projector-closed") {
      screenState.acked = false;
      updateScreenButtonsState();
      projectorHint.textContent = `${screenState.label} closed. Click ${screenState.label} to reopen it.`;
      projectorHint.classList.remove("hidden");
    } else if (data?.type === "projector-visible") {
      updateScreenButtonsState();
    }
  });
  const projectorUrl = new URL("projection.html", location.href);
  projectorUrl.searchParams.set("channel", channelId);
  projectorUrl.searchParams.set("role", role);

  const targetDisplay = Number.isInteger(screenState.targetDisplayIndex)
    ? detectedDisplays[screenState.targetDisplayIndex]
    : null;
  const left = targetDisplay ? targetDisplay.availLeft : (role === "left" ? 0 : role === "right" ? Math.max(0, (screen.availWidth || 1280) - 640) : 0);
  const top = targetDisplay ? targetDisplay.availTop : 0;
  const w = targetDisplay ? targetDisplay.availWidth : (role === "main" ? (screen.availWidth || 1280) : 540);
  const h = targetDisplay ? targetDisplay.availHeight : (screen.availHeight || 800);

  screenState.window = window.open(
    projectorUrl,
    `stage-projector-${role}`,
    `popup,width=${w},height=${h},left=${left},top=${top}`
  );
  if (!screenState.window) {
    screenState.channel.close();
    screenState.channel = null;
    alert(`${screenState.label} window was blocked. Allow pop-ups for this app and try again.`);
    return;
  }
  screenState.window.addEventListener("load", () => {
    if (!screenState.acked) syncScreenContent(role);
    if (autoFullscreen) requestProjectorFullscreen(screenState.window);
    updateScreenButtonsState();
  }, { once: true });
  for (const delay of [250, 650, 1300]) {
    setTimeout(() => {
      if (!screenState.acked && screenState.window && !screenState.window.closed) {
        syncScreenContent(role);
      }
      updateScreenButtonsState();
    }, delay);
  }
  screenState.window.focus();
  updateScreenButtonsState();
  projectorHint.textContent = `${screenState.label} opened. Move it to its target display and choose Enter full screen.`;
  projectorHint.classList.remove("hidden");
}

function openProjectorWindow(options = {}) {
  openScreenWindow("main", options);
}

projectorButton.addEventListener("click", () => openScreenWindow("main"));
wingLeftButton.addEventListener("click", () => openScreenWindow("left"));
wingRightButton.addEventListener("click", () => openScreenWindow("right"));
wingLeftButton.addEventListener("dblclick", (event) => {
  event.preventDefault();
  closeScreenWindow("left");
});
wingRightButton.addEventListener("dblclick", (event) => {
  event.preventDefault();
  closeScreenWindow("right");
});

for (const eventName of ["play", "pause", "seeking", "seeked", "timeupdate"]) {
  videoPlayer.addEventListener(eventName, () => {
    if (!isVideoActive()) return;
    if (eventName === "play" && musicPlaying) {
      fadeOutMusic(1400);
    }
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
    if (["pptx", "mp4", "pdf", "png", "jpg", "jpeg", "webp", "gif", "mp3", "wav", "ogg", "m4a", "aac", "flac"].includes(extension)) {
      mediaFiles.push({ entry, extension });
    }
  }
  mediaFiles.sort((left, right) => left.entry.name.localeCompare(right.entry.name));
  const folderQueueItems = mediaFiles
    .filter(({ extension }) => ["pptx", "mp4", "pdf", "png", "jpg", "jpeg", "webp", "gif"].includes(extension))
    .map(({ entry }) => ({
      id: `folder-${entry.name}`,
      name: entry.name,
      size: null,
      kind: getFileKind(entry.name),
      getFile: () => entry.getFile()
    }));
  if (folderQueueItems.length > 0) {
    if (savedQueueOrder.length > 0) {
      const orderMap = new Map(savedQueueOrder.map((name, idx) => [name, idx]));
      folderQueueItems.sort((a, b) => {
        const ia = orderMap.has(a.name) ? orderMap.get(a.name) : 99999;
        const ib = orderMap.has(b.name) ? orderMap.get(b.name) : 99999;
        return ia !== ib ? ia - ib : a.name.localeCompare(b.name);
      });
    }
    const activeName = mediaQueue[activeQueueIndex]?.name;
    mediaQueue = folderQueueItems;
    activeQueueIndex = activeName ? mediaQueue.findIndex((item) => item.name === activeName) : -1;
    renderMediaQueue();
    if (!currentContentFile && savedActiveFileName) {
      const restoreIdx = mediaQueue.findIndex((item) => item.name === savedActiveFileName);
      if (restoreIdx >= 0) {
        const targetSlide = savedActiveSlideIndex;
        savedActiveSlideIndex = 0;
        openContentFile(await mediaQueue[restoreIdx].getFile(), { queueIndex: restoreIdx })
          .then(() => {
            if (targetSlide > 0 && slideCount > 0) {
              jumpToSlide(Math.min(slideCount - 1, targetSlide));
            }
          })
          .catch(() => {});
      }
    }
  }
  if (!mediaFiles.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "folder-empty";
    emptyMessage.textContent = "No PPTX, PDF, image, MP4, or audio files found in this folder.";
    folderFiles.append(emptyMessage);
    return;
  }
  for (const { entry, extension } of mediaFiles) {
    const button = document.createElement("button");
    const kind = document.createElement("span");
    const name = document.createElement("span");
    button.type = "button";
    button.className = "folder-file";
    const isMedia = ["pptx", "mp4", "pdf", "png", "jpg", "jpeg", "webp", "gif"].includes(extension);
    kind.className = `folder-file-kind${isMedia ? "" : " audio-kind"}`;
    const itemKind = getFileKind(entry.name);
    kind.textContent = itemKind ? itemKind.toUpperCase() : "AUDIO";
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

const folderFallbackInput = document.createElement("input");
folderFallbackInput.type = "file";
folderFallbackInput.webkitdirectory = true;
folderFallbackInput.multiple = true;
folderFallbackInput.className = "hidden";
document.body.append(folderFallbackInput);

folderFallbackInput.addEventListener("change", async () => {
  const allFiles = Array.from(folderFallbackInput.files ?? []);
  folderFallbackInput.value = "";
  if (allFiles.length === 0) return;
  const firstRel = allFiles[0].webkitRelativePath || "";
  const rootName = firstRel.split("/")[0] || "Selected folder";
  folderBrowser.classList.remove("hidden");
  folderName.textContent = rootName;
  folderFiles.replaceChildren();

  const mediaExts = new Set(["pptx", "mp4", "pdf", "png", "jpg", "jpeg", "webp", "gif"]);
  const audioExts = new Set(["mp3", "wav", "ogg", "m4a", "aac", "flac"]);
  const matched = allFiles
    .filter((f) => {
      const ext = f.name.split(".").pop().toLowerCase();
      return mediaExts.has(ext) || audioExts.has(ext);
    })
    .sort((a, b) => a.name.localeCompare(b.name));

  const queueItems = matched
    .filter((f) => mediaExts.has(f.name.split(".").pop().toLowerCase()))
    .map((f) => ({
      id: `folder-${f.name}`,
      name: f.name,
      size: f.size,
      kind: getFileKind(f.name),
      getFile: async () => f
    }));
  if (queueItems.length > 0) {
    mediaQueue = queueItems;
    activeQueueIndex = -1;
    renderMediaQueue();
  }
  if (!matched.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "folder-empty";
    emptyMessage.textContent = "No PPTX, PDF, image, MP4, or audio files found in this folder.";
    folderFiles.append(emptyMessage);
    return;
  }
  for (const file of matched) {
    const ext = file.name.split(".").pop().toLowerCase();
    const button = document.createElement("button");
    const kind = document.createElement("span");
    const name = document.createElement("span");
    button.type = "button";
    button.className = "folder-file";
    const isMedia = mediaExts.has(ext);
    kind.className = `folder-file-kind${isMedia ? "" : " audio-kind"}`;
    const itemKind = getFileKind(file.name);
    kind.textContent = itemKind ? itemKind.toUpperCase() : "AUDIO";
    name.className = "folder-file-name";
    name.textContent = file.name;
    button.append(kind, name);
    button.addEventListener("click", async () => {
      if (audioExts.has(ext)) {
        loadAudioFile(file);
      } else {
        const queueIndex = mediaQueue.findIndex((item) => item.name === file.name);
        await openContentFile(file, queueIndex >= 0 ? { queueIndex } : {});
      }
    });
    folderFiles.append(button);
  }
});

connectFolderButton.addEventListener("click", async () => {
  if (!window.showDirectoryPicker) {
    folderFallbackInput.click();
    return;
  }
  try {
    connectedDirectory = await window.showDirectoryPicker({ mode: "read" });
    await saveFolderHandle("content", connectedDirectory);
    folderBrowser.classList.remove("hidden");
    await loadConnectedFolder();
  } catch (error) {
    if (error.name === "AbortError") return;
    console.error("Could not connect to the selected folder.", error);
    if (error.name === "SecurityError") {
      folderFallbackInput.click();
      return;
    }
    alert(`Could not open that folder: ${error?.message || error}`);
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
  if (hdSlideUrls.length > 0) {
    renderHdSlide(slideIndex);
  } else if (pptxPreviewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  }
  sendToProjector({ type: "aspect-ratio", mode: aspectRatioSelect.value });
});

wingAspectSelect.addEventListener("change", () => {
  sendToScreen("left", { type: "aspect-ratio", mode: wingAspectSelect.value });
  sendToScreen("right", { type: "aspect-ratio", mode: wingAspectSelect.value });
});

function setupWingModeControl(role, modeSelect, fileInput) {
  modeSelect.addEventListener("change", () => {
    const mode = modeSelect.value;
    if (mode === "custom") {
      fileInput.click();
      return;
    }
    stageScreens[role].mode = mode;
    syncScreenContent(role);
    syncRemoteState();
  });
  fileInput.addEventListener("change", () => {
    const file = fileInput.files?.[0];
    fileInput.value = "";
    if (!file) {
      modeSelect.value = stageScreens[role].mode;
      return;
    }
    stageScreens[role].customFile = file;
    stageScreens[role].mode = "custom";
    syncScreenContent(role);
    syncRemoteState();
  });
}

setupWingModeControl("left", wingLeftModeSelect, wingLeftFileInput);
setupWingModeControl("right", wingRightModeSelect, wingRightFileInput);

detectScreensButton.addEventListener("click", async () => {
  if (typeof window.getScreenDetails !== "function") {
    displayRoutingStatus.textContent = "Use Chrome/Edge multi-screen or drag windows manually";
    return;
  }
  try {
    const details = await window.getScreenDetails();
    detectedDisplays = details.screens || [];
    displayRoutingStatus.textContent = `${detectedDisplays.length} display${detectedDisplays.length === 1 ? "" : "s"} detected`;
    displayRoutingList.classList.remove("hidden");
    for (const [role, select] of Object.entries(screenTargetSelects)) {
      select.replaceChildren();
      const autoOpt = document.createElement("option");
      autoOpt.value = "";
      autoOpt.textContent = "Auto";
      select.append(autoOpt);
      detectedDisplays.forEach((disp, idx) => {
        const opt = document.createElement("option");
        opt.value = String(idx);
        opt.textContent = `${disp.label || `Display ${idx + 1}`} (${disp.width}×${disp.height})`;
        select.append(opt);
      });
      if (detectedDisplays.length >= 3) {
        const defaultIdx = role === "left" ? 0 : role === "main" ? 1 : 2;
        select.value = String(defaultIdx);
        stageScreens[role].targetDisplayIndex = defaultIdx;
      } else if (detectedDisplays.length === 2 && role === "main") {
        select.value = "1";
        stageScreens[role].targetDisplayIndex = 1;
      }
      select.onchange = () => {
        stageScreens[role].targetDisplayIndex = select.value === "" ? null : Number(select.value);
      };
    }
  } catch {
    displayRoutingStatus.textContent = "Permission denied · drag windows manually";
  }
});

renderEngineSelect.addEventListener("change", () => {
  if (currentContentFile && currentContentFile.name.toLowerCase().endsWith(".pptx")) {
    openContentFile(currentContentFile, Number.isInteger(activeQueueIndex) && activeQueueIndex >= 0 ? { queueIndex: activeQueueIndex } : {});
  }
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

function cancelAudioFade() {
  if (audioFadeRaf) {
    cancelAnimationFrame(audioFadeRaf);
    audioFadeRaf = 0;
  }
  if (audioFadeTimer) {
    clearTimeout(audioFadeTimer);
    audioFadeTimer = null;
  }
  fadeOutButton.disabled = false;
  fadeOutButton.textContent = "Fade";
}

function fadeOutMusic(durationMs = 1500) {
  if (!musicPlaying || musicTrack !== "upload") return;
  cancelAudioFade();
  fadeOutButton.disabled = true;
  fadeOutButton.textContent = "Fading…";

  const startVol = uploadedAudio.volume;
  const startTime = performance.now();
  const step = (now) => {
    const progress = Math.min(1, (now - startTime) / durationMs);
    uploadedAudio.volume = Math.max(0, startVol * (1 - progress));
    if (progress < 1 && musicPlaying && musicTrack === "upload") {
      audioFadeRaf = requestAnimationFrame(step);
    } else {
      audioFadeRaf = 0;
      pauseMusic();
      uploadedAudio.volume = 1;
      fadeOutButton.disabled = false;
      fadeOutButton.textContent = "Fade";
      syncRemoteState();
    }
  };
  audioFadeRaf = requestAnimationFrame(step);
}

async function playMusic() {
  if (musicTrack !== "upload") return;
  cancelAudioFade();
  uploadedAudio.volume = 0;
  await uploadedAudio.play();
  musicPlaying = true;
  audioToggle.textContent = "Ⅱ";
  audioToggle.setAttribute("aria-label", "Pause music");
  const startTime = performance.now();
  const fadeIn = (now) => {
    const progress = Math.min(1, (now - startTime) / 450);
    uploadedAudio.volume = progress;
    if (progress < 1 && musicPlaying && musicTrack === "upload") {
      audioFadeRaf = requestAnimationFrame(fadeIn);
    } else {
      audioFadeRaf = 0;
    }
  };
  audioFadeRaf = requestAnimationFrame(fadeIn);
  syncRemoteState();
}

function pauseMusic() {
  cancelAudioFade();
  musicPlaying = false;
  audioToggle.textContent = "▶";
  audioToggle.setAttribute("aria-label", "Play music");
  uploadedAudio.pause();
  uploadedAudio.volume = 1;
  syncRemoteState();
}

async function loadAudioFolder() {
  if (!audioDirectory) return;
  audioFolderName.textContent = audioDirectory.name;
  audioFolderFiles.replaceChildren();
  const soundFiles = [];
  for await (const entry of audioDirectory.values()) {
    if (entry.kind !== "file") continue;
    const extension = entry.name.split(".").pop().toLowerCase();
    if (["mp3", "wav", "ogg", "m4a", "aac", "flac"].includes(extension)) {
      soundFiles.push({ entry, extension });
    }
  }
  soundFiles.sort((left, right) => left.entry.name.localeCompare(right.entry.name));
  audioFolderTrackNames = soundFiles.map(({ entry }) => entry.name);
  syncRemoteState();
  if (!soundFiles.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "folder-empty";
    emptyMessage.textContent = "No audio files found in this folder.";
    audioFolderFiles.append(emptyMessage);
    return;
  }
  for (const { entry } of soundFiles) {
    const button = document.createElement("button");
    const kind = document.createElement("span");
    const name = document.createElement("span");
    button.type = "button";
    button.className = "folder-file";
    kind.className = "folder-file-kind audio-kind";
    kind.textContent = "AUDIO";
    name.className = "folder-file-name";
    name.textContent = entry.name;
    button.append(kind, name);
    button.addEventListener("click", async () => {
      try {
        const file = await entry.getFile();
        loadAudioFile(file);
        await playMusic();
      } catch (error) {
        alert(error.message || `Could not open ${entry.name}.`);
      }
    });
    audioFolderFiles.append(button);
  }
}

connectAudioFolderButton.addEventListener("click", async () => {
  if (!window.showDirectoryPicker) {
    alert("Folder access requires a recent version of Microsoft Edge or Google Chrome. You can still choose individual audio files.");
    return;
  }
  try {
    audioDirectory = await window.showDirectoryPicker({ mode: "read" });
    await saveFolderHandle("audio", audioDirectory);
    audioFolderBrowser.classList.remove("hidden");
    await loadAudioFolder();
  } catch (error) {
    if (error.name !== "AbortError") {
      alert("Could not open that audio folder. Check your browser permissions and try again.");
    }
  }
});

document.querySelector("#refresh-audio-folder").addEventListener("click", () => {
  loadAudioFolder().catch(() => {
    alert("Could not refresh the audio folder. Reconnect it and try again.");
  });
});

async function playAudioFromFolderByName(name) {
  if (!audioDirectory) return;
  try {
    const handle = await audioDirectory.getFileHandle(name);
    const file = await handle.getFile();
    loadAudioFile(file);
    await playMusic();
  } catch (error) {
    console.error("Could not play audio track from folder.", error);
  }
}

function loadAudioFile(file) {
  if (!file.type.startsWith("audio/") && !/\.(mp3|wav|ogg|m4a|aac|flac)$/i.test(file.name)) {
    throw new Error("Choose a supported audio file.");
  }
  pauseMusic();
  revokeUrl(audioUrl);
  audioUrl = URL.createObjectURL(file);
  uploadedAudio.src = audioUrl;
  uploadedAudio.muted = muted;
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

fadeOutButton.addEventListener("click", () => {
  fadeOutMusic(1500);
});

muteButton.addEventListener("click", () => {
  muted = !muted;
  muteButton.textContent = muted ? "♩" : "♫";
  muteButton.setAttribute("aria-label", muted ? "Unmute music" : "Mute music");
  uploadedAudio.muted = muted;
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

presentButton.addEventListener("click", () => {
  openScreenWindow("main", { autoFullscreen: true });
  for (const wingRole of ["left", "right"]) {
    const wing = stageScreens[wingRole];
    if (wing.window && !wing.window.closed) {
      openScreenWindow(wingRole, { autoFullscreen: true });
    }
  }
  updateMusicOnEnter();
  if (autoplayToggle.checked) startAutoplay();
});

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
      fitCurrentSlide();
    });
  }
});

document.querySelector("#fullscreen-button").addEventListener("click", togglePresentation);

document.addEventListener("keydown", (event) => {
  if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
  const isSelect = event.target instanceof HTMLSelectElement;
  if (isSelect && event.key !== "PageDown" && event.key !== "PageUp") return;

  if (event.key === "ArrowRight" || event.key === "ArrowDown" || event.key === "PageDown" || event.key === " ") {
    if (isVideoActive()) {
      event.preventDefault();
      toggleVideoPlayback();
    } else if (slideCount) {
      event.preventDefault();
      nextPresentationStep();
    }
  } else if (event.key === "ArrowLeft" || event.key === "ArrowUp" || event.key === "PageUp") {
    if (isVideoActive()) {
      event.preventDefault();
      toggleVideoPlayback();
    } else if (slideCount) {
      event.preventDefault();
      previousPresentationStep();
    }
  } else if (event.key === "Escape") {
    document.body.classList.remove("is-presenting");
  }
});

window.addEventListener("beforeunload", () => {
  revokeUrl(currentFileUrl);
  revokeUrl(audioUrl);
  for (const role of Object.keys(stageScreens)) {
    sendToScreen(role, { type: "presenter-closed" });
    stageScreens[role].channel?.close();
  }
  remoteEventSource?.close();
});

function syncRemoteState() {
  const effectCount = slideAnimations[slideIndex]?.length ?? 0;
  const activeKind = getFileKind(currentContentFile);
  const hasDur = Number.isFinite(videoPlayer.duration) && videoPlayer.duration > 0;
  const remaining = hasDur ? Math.max(0, videoPlayer.duration - (videoPlayer.currentTime || 0)) : 0;
  fetch("/api/remote/state", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      session: remoteSessionId,
      state: {
        title: title.textContent || "Untitled presentation",
        kind: activeKind || (slideCount > 0 ? "pptx" : "none"),
        slideCount,
        slideIndex,
        animationStep,
        effectCount,
        hiddenSlides: Array.from(hiddenSlides),
        videoPaused: videoPlayer.paused,
        videoTime: Math.floor(videoPlayer.currentTime || 0),
        videoDuration: Math.floor(videoPlayer.duration || 0),
        videoRemaining: Math.floor(remaining),
        videoLoop,
        freezeActive,
        standbyActive,
        autoplay: Boolean(autoplayToggle.checked),
        musicPlaying: Boolean(musicPlaying),
        musicMuted: Boolean(muted),
        activeAudioName: customAudioName.classList.contains("hidden") ? "" : (customAudioName.textContent || ""),
        audioTracks: audioFolderTrackNames,
        aspectMode: aspectRatioSelect.value,
        wingAspectMode: wingAspectSelect.value,
        screens: {
          main: { open: Boolean(stageScreens.main.window && !stageScreens.main.window.closed) },
          left: { open: Boolean(stageScreens.left.window && !stageScreens.left.window.closed), mode: stageScreens.left.mode },
          right: { open: Boolean(stageScreens.right.window && !stageScreens.right.window.closed), mode: stageScreens.right.mode }
        },
        hasContent: Boolean(currentContentFile),
        activeQueueIndex,
        queue: mediaQueue.map((item, index) => ({
          index,
          name: getBaseTitle(item.name),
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
  if (action === "skip-effects") {
    skipSlideEffects();
    return;
  }
  if (action === "audio-fade") {
    fadeOutMusic(1500);
    return;
  }
  if (action === "audio-mute") {
    muteButton.click();
    syncRemoteState();
    return;
  }
  if (action === "audio-play-track" && payload?.name) {
    playAudioFromFolderByName(payload.name);
    return;
  }
  if (action === "screen-open" && payload?.role && stageScreens[payload.role]) {
    openScreenWindow(payload.role, { autoFullscreen: Boolean(payload.fullscreen) });
    return;
  }
  if (action === "screen-close" && (payload?.role === "left" || payload?.role === "right")) {
    closeScreenWindow(payload.role);
    return;
  }
  if (action === "present-all") {
    presentButton.click();
    return;
  }
  if (action === "toggle-freeze") {
    toggleFreeze();
    return;
  }
  if (action === "toggle-standby") {
    toggleStandby();
    return;
  }
  if (action === "toggle-video-loop") {
    toggleVideoLoop();
    return;
  }
  if (action === "wing-mode" && (payload?.role === "left" || payload?.role === "right") && ["mirror", "brand", "title"].includes(payload?.mode)) {
    stageScreens[payload.role].mode = payload.mode;
    const select = payload.role === "left" ? wingLeftModeSelect : wingRightModeSelect;
    select.value = payload.mode;
    syncScreenContent(payload.role);
    syncRemoteState();
    return;
  }
  if (action === "aspect-main" && payload?.mode) {
    aspectRatioSelect.value = payload.mode;
    aspectRatioSelect.dispatchEvent(new Event("change"));
    syncRemoteState();
    return;
  }
  if (action === "aspect-wing" && payload?.mode) {
    wingAspectSelect.value = payload.mode;
    wingAspectSelect.dispatchEvent(new Event("change"));
    syncRemoteState();
    return;
  }
  if (action === "slide-jump" && Number.isInteger(payload?.index)) {
    if (!hiddenSlides.has(payload.index)) jumpToSlide(payload.index);
    return;
  }
  if (action === "slide-toggle-hide" && Number.isInteger(payload?.index)) {
    toggleSlideHidden(payload.index);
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
  return `${protocol}//${host}/remote.html?session=${encodeURIComponent(remoteSessionId)}&token=${encodeURIComponent(remoteToken)}`;
}

async function openRemoteModal() {
  remoteModal.classList.remove("hidden");
  let ips = [];
  try {
    const response = await fetch("/api/remote/info");
    if (response.ok) {
      const info = await response.json();
      ips = Array.isArray(info.ips) ? info.ips : [];
      if (info.token) remoteToken = info.token;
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
    const kindClass = item.kind === "mp4" ? " is-video" : item.kind === "pdf" ? " is-pdf" : item.kind === "image" ? " is-img" : "";
    kind.className = `queue-item-kind${kindClass}`;
    kind.textContent = item.kind === "mp4" ? "VIDEO" : item.kind === "pdf" ? "PDF" : item.kind === "image" ? "IMG" : "SLIDE";
    top.append(idx, kind);

    const name = document.createElement("div");
    name.className = "queue-item-name";
    name.title = item.name;
    name.textContent = getBaseTitle(item.name);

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


}

queueFilesInput.addEventListener("change", async () => {
  const files = Array.from(queueFilesInput.files ?? []);
  queueFilesInput.value = "";
  if (files.length === 0) return;
  const validFiles = files.filter((file) => Boolean(getFileKind(file)));
  if (validFiles.length === 0) {
    alert("Choose .pptx, .pdf, .mp4, or image (.png, .jpg, .webp) files.");
    return;
  }
  const firstNewIndex = mediaQueue.length;
  for (const file of validFiles) {
    mediaQueue.push({
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      name: file.name,
      size: file.size,
      kind: getFileKind(file),
      getFile: async () => file
    });
  }
  renderMediaQueue();
  persistShowToLocalStorage();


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
  if (pptxPreviewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  }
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

function toggleSlideHidden(index) {
  if (index < 0 || index >= slideCount) return;
  const willHide = !hiddenSlides.has(index);
  if (willHide) {
    hiddenSlides.add(index);
  } else {
    hiddenSlides.delete(index);
  }
  const card = slideStrip.querySelector(`.slide-thumb-card[data-slide-index="${index}"]`);
  if (card) {
    card.classList.toggle("is-hidden-slide", willHide);
    card.querySelector(".slide-thumb-hidden-tag")?.classList.toggle("hidden", !willHide);
  }
  if (willHide && index === slideIndex) {
    const nextVisible = findNextVisibleSlide(index, 1);
    const prevVisible = findNextVisibleSlide(index, -1);
    const target = nextVisible !== -1 ? nextVisible : prevVisible;
    if (target !== -1) jumpToSlide(target);
  }
  if (currentContentFile) {
    savedHiddenByFile[currentContentFile.name] = Array.from(hiddenSlides);
    persistShowToLocalStorage();
  }
  updateSlideControls();
}

function buildHdSlideStrip(urls, ratio) {
  clearSlideStrip();
  if (!urls.length) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${urls.length} slide${urls.length === 1 ? "" : "s"}`;

  const thumbW = 148;
  const thumbH = Math.max(66, Math.min(110, Math.round(thumbW / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < urls.length; i += 1) {
    const isHidden = hiddenSlides.has(i);
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}${isHidden ? " is-hidden-slide" : ""}`;
    card.dataset.slideIndex = String(i);
    card.title = "Click to jump · Double-click to hide/show";
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const img = document.createElement("img");
    img.className = "slide-thumb-img";
    img.loading = "lazy";
    img.src = urls[i];
    img.alt = `Slide ${i + 1}`;
    frame.append(img);

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    const numText = document.createElement("span");
    numText.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;
    const hiddenTag = document.createElement("span");
    hiddenTag.className = `slide-thumb-hidden-tag${isHidden ? "" : " hidden"}`;
    hiddenTag.textContent = "HIDDEN";
    label.append(numText, hiddenTag);

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (!hiddenSlides.has(i) && i !== slideIndex) {
        jumpToSlide(i);
      }
    });
    card.addEventListener("dblclick", (event) => {
      event.preventDefault();
      toggleSlideHidden(i);
    });
    fragment.append(card);
  }
  slideStrip.append(fragment);
}

function buildSlideStrip(previewer) {
  clearSlideStrip();
  if (!previewer || !slideCount) return;
  slideStripDock.classList.remove("hidden");
  slideStripCount.textContent = `${slideCount} slide${slideCount === 1 ? "" : "s"}`;

  const ratio = previewer.pptx.width / previewer.pptx.height;
  const thumbW = 148;
  const thumbH = Math.max(66, Math.min(110, Math.round(thumbW / (ratio || 16 / 9))));

  const fragment = document.createDocumentFragment();
  for (let i = 0; i < slideCount; i += 1) {
    const isHidden = hiddenSlides.has(i);
    const card = document.createElement("button");
    card.type = "button";
    card.className = `slide-thumb-card${i === slideIndex ? " is-active" : ""}${isHidden ? " is-hidden-slide" : ""}`;
    card.dataset.slideIndex = String(i);
    card.title = "Click to jump · Double-click to hide/show";
    card.setAttribute("aria-label", `Go to slide ${i + 1}`);

    const frame = document.createElement("div");
    frame.className = "slide-thumb-frame";
    frame.style.height = `${thumbH}px`;

    const label = document.createElement("span");
    label.className = "slide-thumb-num";
    const numText = document.createElement("span");
    numText.textContent = `Slide ${String(i + 1).padStart(2, "0")}`;
    const hiddenTag = document.createElement("span");
    hiddenTag.className = `slide-thumb-hidden-tag${isHidden ? "" : " hidden"}`;
    hiddenTag.textContent = "HIDDEN";
    label.append(numText, hiddenTag);

    card.append(frame, label);
    card.addEventListener("click", () => {
      if (!hiddenSlides.has(i) && i !== slideIndex) {
        jumpToSlide(i);
      }
    });
    card.addEventListener("dblclick", (event) => {
      event.preventDefault();
      toggleSlideHidden(i);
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
  slideStripCollapseButton.textContent = collapsed ? "▸" : "◂";
  slideStripCollapseButton.setAttribute("aria-expanded", String(!collapsed));
  if (pptxPreviewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  }
});

if (typeof ResizeObserver === "function") {
  let resizeRaf = 0;
  const viewportResizeObserver = new ResizeObserver(() => {
    if (!pptxPreviewer) return;
    cancelAnimationFrame(resizeRaf);
    resizeRaf = requestAnimationFrame(() => {
      if (!pptxPreviewer) return;
      fitPreviewerToViewport(pptxPreviewer, pptxViewport);
      restoreSlideAnimationProgress(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? [], animationStep);
      fitCurrentSlide();
    });
  });
  viewportResizeObserver.observe(pptxViewport);
}

if (typeof requestIdleCallback === "function") {
  requestIdleCallback(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, { timeout: 2500 });
} else {
  setTimeout(() => {
    pptxModulePromise ??= import("pptx-preview");
  }, 1500);
}

function toggleFreeze() {
  freezeActive = !freezeActive;
  freezeButton.classList.toggle("is-active", freezeActive);
  freezeButton.setAttribute("aria-pressed", String(freezeActive));
  if (!freezeActive) {
    syncScreenContent("main");
  }
  syncRemoteState();
}

function toggleStandby() {
  standbyActive = !standbyActive;
  standbyButton.classList.toggle("is-active", standbyActive);
  standbyButton.setAttribute("aria-pressed", String(standbyActive));
  sendToScreen("main", { type: "standby", active: standbyActive, logoUrl: standbyLogoUrl });
  syncRemoteState();
}

function toggleVideoLoop() {
  videoLoop = !videoLoop;
  videoPlayer.loop = videoLoop;
  videoLoopButton.classList.toggle("is-active", videoLoop);
  videoLoopButton.setAttribute("aria-pressed", String(videoLoop));
  sendToProjector({ type: "video-loop", loop: videoLoop });
  persistShowToLocalStorage();
  syncRemoteState();
}

freezeButton.addEventListener("click", toggleFreeze);
standbyButton.addEventListener("click", toggleStandby);
videoLoopButton.addEventListener("click", toggleVideoLoop);

standbyLogoInput.addEventListener("change", () => {
  const file = standbyLogoInput.files?.[0];
  standbyLogoInput.value = "";
  if (!file) return;
  const reader = new FileReader();
  reader.onload = () => {
    if (typeof reader.result !== "string") return;
    standbyLogoUrl = reader.result;
    try {
      localStorage.setItem("stage-standby-logo", standbyLogoUrl);
    } catch {
      // Ignore quota errors for very large images
    }
    if (standbyActive) {
      sendToScreen("main", { type: "standby", active: true, logoUrl: standbyLogoUrl });
    }
    syncScreenContent("left");
    syncScreenContent("right");
    persistShowToLocalStorage();
  };
  reader.readAsDataURL(file);
});

standbyLogoReset.addEventListener("click", () => {
  standbyLogoUrl = "/brand-logo.jpg";
  localStorage.removeItem("stage-standby-logo");
  if (standbyActive) {
    sendToScreen("main", { type: "standby", active: true, logoUrl: standbyLogoUrl });
  }
  syncScreenContent("left");
  syncScreenContent("right");
  persistShowToLocalStorage();
});

function buildShowSnapshot() {
  const hiddenMap = { ...savedHiddenByFile };
  if (currentContentFile) {
    hiddenMap[currentContentFile.name] = Array.from(hiddenSlides);
  }
  return {
    version: 1,
    savedAt: new Date().toISOString(),
    queueOrder: mediaQueue.map((item) => item.name),
    hiddenSlidesByFile: hiddenMap,
    aspectMode: aspectRatioSelect.value,
    wingAspectMode: wingAspectSelect.value,
    wingLeftMode: wingLeftModeSelect.value,
    wingRightMode: wingRightModeSelect.value,
    renderEngine: renderEngineSelect.value,
    videoLoop,
    audioTracks: audioFolderTrackNames,
    activeFileName: currentContentFile?.name || savedActiveFileName || "",
    activeSlideIndex: currentContentFile ? slideIndex : savedActiveSlideIndex
  };
}

function persistShowToLocalStorage() {
  try {
    localStorage.setItem("stage-show-autosave", JSON.stringify(buildShowSnapshot()));
  } catch {
    // Ignore storage quota errors
  }
}

function applyShowSnapshot(snapshot) {
  if (!snapshot || typeof snapshot !== "object") return;
  if (Array.isArray(snapshot.queueOrder)) {
    savedQueueOrder = snapshot.queueOrder.filter((name) => typeof name === "string");
    if (mediaQueue.length > 0 && savedQueueOrder.length > 0) {
      const orderMap = new Map(savedQueueOrder.map((name, idx) => [name, idx]));
      const activeName = mediaQueue[activeQueueIndex]?.name;
      mediaQueue.sort((a, b) => {
        const ia = orderMap.has(a.name) ? orderMap.get(a.name) : 99999;
        const ib = orderMap.has(b.name) ? orderMap.get(b.name) : 99999;
        return ia !== ib ? ia - ib : a.name.localeCompare(b.name);
      });
      activeQueueIndex = activeName ? mediaQueue.findIndex((item) => item.name === activeName) : -1;
      renderMediaQueue();
    }
  }
  if (snapshot.hiddenSlidesByFile && typeof snapshot.hiddenSlidesByFile === "object") {
    savedHiddenByFile = { ...snapshot.hiddenSlidesByFile };
    if (currentContentFile && Array.isArray(savedHiddenByFile[currentContentFile.name])) {
      hiddenSlides = new Set(savedHiddenByFile[currentContentFile.name]);
      slideStrip.querySelectorAll(".slide-thumb-card").forEach((card) => {
        const idx = Number(card.dataset.slideIndex);
        const hidden = hiddenSlides.has(idx);
        card.classList.toggle("is-hidden-slide", hidden);
        card.querySelector(".slide-thumb-hidden-tag")?.classList.toggle("hidden", !hidden);
      });
      updateSlideControls();
    }
  }
  if (snapshot.aspectMode) {
    aspectRatioSelect.value = snapshot.aspectMode;
    aspectRatioSelect.dispatchEvent(new Event("change"));
  }
  if (snapshot.wingAspectMode) {
    wingAspectSelect.value = snapshot.wingAspectMode;
    wingAspectSelect.dispatchEvent(new Event("change"));
  }
  if (snapshot.wingLeftMode && ["mirror", "brand", "title"].includes(snapshot.wingLeftMode)) {
    wingLeftModeSelect.value = snapshot.wingLeftMode;
    stageScreens.left.mode = snapshot.wingLeftMode;
    syncScreenContent("left");
  }
  if (snapshot.wingRightMode && ["mirror", "brand", "title"].includes(snapshot.wingRightMode)) {
    wingRightModeSelect.value = snapshot.wingRightMode;
    stageScreens.right.mode = snapshot.wingRightMode;
    syncScreenContent("right");
  }
  if (snapshot.renderEngine && ["powerpoint", "web"].includes(snapshot.renderEngine)) {
    renderEngineSelect.value = snapshot.renderEngine;
  }
  if (typeof snapshot.videoLoop === "boolean") {
    videoLoop = snapshot.videoLoop;
    videoPlayer.loop = videoLoop;
    videoLoopButton.classList.toggle("is-active", videoLoop);
    videoLoopButton.setAttribute("aria-pressed", String(videoLoop));
    sendToProjector({ type: "video-loop", loop: videoLoop });
  }
  if (typeof snapshot.activeFileName === "string") {
    savedActiveFileName = snapshot.activeFileName;
  }
  if (Number.isInteger(snapshot.activeSlideIndex) && snapshot.activeSlideIndex >= 0) {
    savedActiveSlideIndex = snapshot.activeSlideIndex;
  }
  syncRemoteState();
}

saveShowBtn.addEventListener("click", () => {
  const snapshot = buildShowSnapshot();
  const blob = new Blob([JSON.stringify(snapshot, null, 2)], { type: "application/json" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `stage-show-${new Date().toISOString().slice(0, 10)}.json`;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

loadShowInput.addEventListener("change", async () => {
  const file = loadShowInput.files?.[0];
  loadShowInput.value = "";
  if (!file) return;
  try {
    const text = await file.text();
    const snapshot = JSON.parse(text);
    applyShowSnapshot(snapshot);
    persistShowToLocalStorage();
  } catch (error) {
    console.error("Could not load show file.", error);
    alert("Could not read this show .json file.");
  }
});

for (const ctrl of [aspectRatioSelect, wingAspectSelect, wingLeftModeSelect, wingRightModeSelect, renderEngineSelect]) {
  ctrl?.addEventListener("change", persistShowToLocalStorage);
}

try {
  const savedShow = localStorage.getItem("stage-show-autosave");
  if (savedShow) applyShowSnapshot(JSON.parse(savedShow));
} catch {
  // Ignore invalid autosave
}

function openHandleDb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === "undefined") return reject(new Error("IndexedDB unavailable"));
    const request = indexedDB.open("stage-studio-handles", 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains("handles")) {
        db.createObjectStore("handles");
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function saveFolderHandle(key, handle) {
  try {
    const db = await openHandleDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction("handles", "readwrite");
      tx.objectStore("handles").put(handle, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // Best-effort persistence
  }
}

async function loadFolderHandle(key) {
  try {
    const db = await openHandleDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction("handles", "readonly");
      const req = tx.objectStore("handles").get(key);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
  } catch {
    return null;
  }
}

async function restoreFolderSlot({ key, browserEl, nameEl, listEl, assignHandle, loadFn }) {
  const handle = await loadFolderHandle(key);
  if (!handle) return;
  try {
    const perm = await handle.queryPermission?.({ mode: "read" });
    assignHandle(handle);
    browserEl.classList.remove("hidden");
    nameEl.textContent = handle.name;
    if (perm === "granted") {
      await loadFn();
      return;
    }
    listEl.replaceChildren();
    const reconnectBtn = document.createElement("button");
    reconnectBtn.type = "button";
    reconnectBtn.className = "folder-file";
    const kind = document.createElement("span");
    kind.className = "folder-file-kind";
    kind.textContent = "RECONNECT";
    const label = document.createElement("span");
    label.className = "folder-file-name";
    label.textContent = `Click to restore "${handle.name}"`;
    reconnectBtn.append(kind, label);
    reconnectBtn.addEventListener("click", async () => {
      try {
        const granted = await handle.requestPermission?.({ mode: "read" });
        if (granted === "granted") {
          await loadFn();
        }
      } catch (error) {
        console.error("Could not restore folder permission.", error);
      }
    });
    listEl.append(reconnectBtn);
  } catch {
    // Saved handle may no longer be valid
  }
}

restoreFolderSlot({
  key: "content",
  browserEl: folderBrowser,
  nameEl: folderName,
  listEl: folderFiles,
  assignHandle: (h) => { connectedDirectory = h; },
  loadFn: loadConnectedFolder
}).then(async () => {
  if (currentContentFile || !savedActiveFileName) return;
  const lastFile = await loadFolderHandle("last-file");
  if (lastFile instanceof File && lastFile.name === savedActiveFileName) {
    const targetSlide = savedActiveSlideIndex;
    savedActiveSlideIndex = 0;
    try {
      await openContentFile(lastFile);
      if (targetSlide > 0 && slideCount > 0) {
        jumpToSlide(Math.min(slideCount - 1, targetSlide));
      }
    } catch {
      // Ignore if file cannot be restored
    }
  }
});

restoreFolderSlot({
  key: "audio",
  browserEl: audioFolderBrowser,
  nameEl: audioFolderName,
  listEl: audioFolderFiles,
  assignHandle: (h) => { audioDirectory = h; },
  loadFn: loadAudioFolder
});
