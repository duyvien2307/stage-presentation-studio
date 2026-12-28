import { playSlideTransition, readSlideTransition } from "./presentation-effects.js";
import {
  applySlideAnimation,
  readSlideAnimationsForSlide,
  resetSlideAnimations,
  restoreSlideAnimationProgress
} from "./slide-animations.js";

const query = new URLSearchParams(location.search);
const channelId = query.get("channel");
const stage = document.querySelector("#projection-stage");
const waiting = document.querySelector("#projection-waiting");
const pptxViewport = document.querySelector("#projection-pptx");
const pptxContainer = document.querySelector("#projection-pptx-container");
const video = document.querySelector("#projection-video");
const errorMessage = document.querySelector("#projection-error");
const statusText = document.querySelector("#projection-status-text");
const notice = document.querySelector("#projection-notice");
const fullscreenButton = document.querySelector("#fullscreen-toggle");

let channel = null;
let previewer = null;
let mediaUrl = null;
let currentKind = null;
let renderGeneration = 0;
let slideTransitions = [];
let slideAnimations = [];
let noticeTimer = null;
let stageRatio = 16 / 9;
let naturalStageRatio = 16 / 9;
let aspectMode = "auto";
let currentSlide = 0;
let animationStep = 0;
const PPTX_CACHE_LIMIT = 3;
const pptxDeckCache = new Map();

function getDeckCacheKey(file) {
  return `${file.name}:${file.size}:${file.lastModified || 0}`;
}

function detachActivePreviewer() {
  if (!previewer) return;
  const cached = Array.from(pptxDeckCache.values()).find((entry) => entry.previewer === previewer);
  if (cached) {
    cached.slot.remove();
  } else {
    previewer.destroy();
  }
  previewer = null;
}

function cacheDeckEntry(key, entry) {
  if (pptxDeckCache.has(key)) pptxDeckCache.delete(key);
  pptxDeckCache.set(key, entry);
  while (pptxDeckCache.size > PPTX_CACHE_LIMIT) {
    const oldestKey = pptxDeckCache.keys().next().value;
    const oldest = pptxDeckCache.get(oldestKey);
    if (oldest && oldest.previewer === previewer) break;
    pptxDeckCache.delete(oldestKey);
    oldest?.previewer?.destroy();
    oldest?.slot?.remove();
  }
}

function send(message) {
  channel?.postMessage(message);
}

function updateFullscreenButton() {
  fullscreenButton.textContent = document.fullscreenElement ? "Exit full screen" : "Enter full screen";
}

fullscreenButton.addEventListener("click", async () => {
  try {
    if (document.fullscreenElement) await document.exitFullscreen();
    else await document.documentElement.requestFullscreen();
  } catch (error) {
    console.error("Could not change projector full-screen mode.", error);
    statusText.textContent = "FULL-SCREEN MODE UNAVAILABLE";
  }
});

document.addEventListener("fullscreenchange", updateFullscreenButton);

function notifyPresenterOffline() {
  notice.classList.add("visible");
  clearTimeout(noticeTimer);
  noticeTimer = setTimeout(() => notice.classList.remove("visible"), 3500);
}

function fitStage(ratio = 16 / 9) {
  naturalStageRatio = ratio > 0 ? ratio : 16 / 9;
  stageRatio = (aspectMode === "4:3" || aspectMode === "4:3-squeeze") ? 4 / 3 : aspectMode === "16:9" ? 16 / 9 : naturalStageRatio;
  video.style.objectFit = aspectMode === "4:3-squeeze" ? "fill" : "";
  const availableHeight = document.fullscreenElement ? window.innerHeight : Math.max(180, window.innerHeight - 43);
  stage.style.width = `${Math.min(window.innerWidth, availableHeight * stageRatio)}px`;
  stage.style.aspectRatio = `${stageRatio}`;
}

function clearMedia() {
  renderGeneration += 1;
  detachActivePreviewer();
  video.pause();
  video.removeAttribute("src");
  video.load();
  pptxContainer.replaceChildren();
  waiting.classList.remove("hidden");
  pptxViewport.classList.add("hidden");
  video.classList.add("hidden");
  errorMessage.classList.add("hidden");
  currentKind = null;
  currentSlide = 0;
  animationStep = 0;
  slideTransitions = [];
  slideAnimations = [];
  if (mediaUrl) URL.revokeObjectURL(mediaUrl);
  mediaUrl = null;
  fitStage();
  statusText.textContent = "WAITING FOR PRESENTER";
}

async function loadRemainingEffects(presentation, generation, skipIndex, cacheEntry = null) {
  const total = presentation?.slides?.length ?? 0;
  for (let i = 0; i < total; i += 1) {
    if (i === skipIndex) continue;
    if (generation !== renderGeneration) return;
    const [transition, animations] = await Promise.all([
      readSlideTransition(presentation, i),
      readSlideAnimationsForSlide(presentation, i)
    ]);
    if (generation !== renderGeneration) return;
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

async function showPowerPoint(file, generation, requestedSlide = 0, requestedAnimationStep = 0) {
  statusText.textContent = "OPENING SLIDES";
  pptxViewport.classList.remove("hidden");
  const cacheKey = getDeckCacheKey(file);
  const cached = pptxDeckCache.get(cacheKey);
  if (cached) {
    cacheDeckEntry(cacheKey, cached);
    previewer = cached.previewer;
    pptxContainer.replaceChildren(cached.slot);
    slideTransitions = cached.slideTransitions;
    slideAnimations = cached.slideAnimations;
    fitStage(cached.stageRatio);
    currentSlide = cached.slideCount > 0 ? Math.max(0, Math.min(cached.slideCount - 1, requestedSlide)) : 0;
    animationStep = Math.max(0, Math.min(slideAnimations[currentSlide]?.length ?? 0, requestedAnimationStep));
    fitPreviewerToViewport(cached.previewer);
    resetSlideAnimations(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? []);
    restoreSlideAnimationProgress(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? [], animationStep);
    playSlideTransition(pptxContainer, currentSlide, slideTransitions[currentSlide]);
    fitCurrentSlide();
    waiting.classList.add("hidden");
    statusText.textContent = "CONNECTED TO PRESENTER";
    if (!cached.effectsLoaded) {
      loadRemainingEffects(cached.previewer.pptx, generation, currentSlide, cached);
    }
    return;
  }

  const slot = document.createElement("div");
  slot.style.width = "100%";
  slot.style.height = "100%";
  pptxContainer.replaceChildren(slot);
  try {
    const { init } = await import("pptx-preview");
    if (generation !== renderGeneration) return;
    const width = Math.max(320, pptxViewport.clientWidth);
    const height = Math.max(180, pptxViewport.clientHeight);
    const activePreviewer = init(slot, { width, height, mode: "slide" });
    previewer = activePreviewer;
    const buffer = await file.arrayBuffer();
    if (generation !== renderGeneration) {
      activePreviewer.destroy();
      return;
    }
    await activePreviewer.load(buffer);
    if (generation !== renderGeneration) {
      activePreviewer.destroy();
      return;
    }
    const presentation = activePreviewer.pptx;
    const totalSlides = activePreviewer.slideCount || 0;
    slideTransitions = new Array(totalSlides).fill(null);
    slideAnimations = new Array(totalSlides).fill([]);
    currentSlide = totalSlides > 0 ? Math.max(0, Math.min(totalSlides - 1, requestedSlide)) : 0;
    if (totalSlides > 0) {
      const [currentTransition, currentAnimations] = await Promise.all([
        readSlideTransition(presentation, currentSlide),
        readSlideAnimationsForSlide(presentation, currentSlide)
      ]);
      if (generation !== renderGeneration) return;
      slideTransitions[currentSlide] = currentTransition;
      slideAnimations[currentSlide] = currentAnimations;
    }
    const ratio = presentation.width / presentation.height;
    fitStage(ratio);
    animationStep = Math.max(0, Math.min(slideAnimations[currentSlide]?.length ?? 0, requestedAnimationStep));
    fitPreviewerToViewport(activePreviewer);
    resetSlideAnimations(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? []);
    restoreSlideAnimationProgress(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? [], animationStep);
    playSlideTransition(pptxContainer, currentSlide, slideTransitions[currentSlide]);
    fitCurrentSlide();
    const cacheEntry = {
      slot,
      previewer: activePreviewer,
      slideTransitions,
      slideAnimations,
      stageRatio: ratio,
      slideCount: totalSlides,
      effectsLoaded: false
    };
    cacheDeckEntry(cacheKey, cacheEntry);
    waiting.classList.add("hidden");
    statusText.textContent = "CONNECTED TO PRESENTER";
    loadRemainingEffects(presentation, generation, currentSlide, cacheEntry);
  } catch (error) {
    console.error("Could not render the presentation on the projector.", error);
    pptxViewport.classList.add("hidden");
    errorMessage.textContent = "This presentation could not be displayed. Check the presenter screen and try reopening it.";
    errorMessage.classList.remove("hidden");
    statusText.textContent = "COULD NOT OPEN PRESENTATION";
  }
}

function fitCurrentSlide() {
  const rendererWrapper = pptxContainer.querySelector(".pptx-preview-wrapper");
  const slide = rendererWrapper?.querySelector(`.pptx-preview-slide-wrapper-${currentSlide}`);
  if (!rendererWrapper || !slide) return;
  slide.style.top = `${Math.max(0, Math.round((rendererWrapper.clientHeight - slide.offsetHeight) / 2))}px`;
  if (aspectMode === "4:3-squeeze" && slide.offsetWidth > 0) {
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

function fitPreviewerToViewport(activePreviewer) {
  const width = Math.max(1, pptxViewport.clientWidth);
  const height = Math.max(1, pptxViewport.clientHeight);
  const scale = aspectMode === "4:3-squeeze"
    ? height / activePreviewer.pptx.height
    : Math.min(width / activePreviewer.pptx.width, height / activePreviewer.pptx.height);
  activePreviewer.htmlRender.scale = scale;
  activePreviewer.htmlRender.renderPort = {
    width: activePreviewer.pptx.width * scale,
    height: activePreviewer.pptx.height * scale,
    left: 0,
    top: 0
  };
  activePreviewer.htmlRender.options.viewPort = { width, height };
  const rendererWrapper = pptxContainer.querySelector(".pptx-preview-wrapper");
  if (rendererWrapper) {
    rendererWrapper.style.width = `${width}px`;
    rendererWrapper.style.height = `${height}px`;
  }
  activePreviewer.renderSingleSlide(currentSlide);
}

async function showContent(message) {
  const generation = ++renderGeneration;
  detachActivePreviewer();
  video.pause();
  if (mediaUrl) URL.revokeObjectURL(mediaUrl);
  mediaUrl = URL.createObjectURL(message.file);
  currentKind = message.kind;
  aspectMode = message.aspectMode ?? aspectMode;
  currentSlide = message.slideIndex ?? 0;
  animationStep = message.animationStep ?? 0;
  waiting.classList.add("hidden");
  errorMessage.classList.add("hidden");
  if (message.kind === "pptx") {
    video.classList.add("hidden");
    video.removeAttribute("src");
    video.load();
    await showPowerPoint(message.file, generation, currentSlide, animationStep);
    return;
  }
  pptxViewport.classList.add("hidden");
  video.classList.remove("hidden");
  video.muted = true;
  video.src = mediaUrl;
  fitStage();
  video.addEventListener("loadedmetadata", () => {
    if (generation !== renderGeneration) return;
    fitStage(video.videoWidth / video.videoHeight);
    video.currentTime = message.videoTime ?? 0;
    statusText.textContent = "CONNECTED TO PRESENTER";
    if (!message.videoPaused) video.play().catch((error) => {
      console.error("Could not start projected video playback.", error);
    });
  }, { once: true });
  video.addEventListener("error", () => {
    if (generation !== renderGeneration) return;
    statusText.textContent = "VIDEO COULD NOT BE PLAYED";
  }, { once: true });
}

function syncVideo(message) {
  if (currentKind !== "mp4" || video.readyState < HTMLMediaElement.HAVE_METADATA) return;
  if (Number.isFinite(message.currentTime) && Math.abs(video.currentTime - message.currentTime) > 0.6) {
    video.currentTime = message.currentTime;
  }
  if (message.paused && !video.paused) video.pause();
  else if (!message.paused && video.paused) {
    video.play().catch((error) => console.error("Could not sync projected video playback.", error));
  }
}

function handleMessage({ data }) {
  if (data?.type === "content") {
    showContent(data);
  } else if (data?.type === "reset") {
    clearMedia();
  } else if (data?.type === "slide" && currentKind === "pptx" && previewer) {
    currentSlide = Math.max(0, Math.min(previewer.slideCount - 1, data.index));
    animationStep = data.animationStep ?? 0;
    previewer.renderSingleSlide(currentSlide);
    resetSlideAnimations(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? []);
    restoreSlideAnimationProgress(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? [], animationStep);
    playSlideTransition(pptxContainer, currentSlide, data.transition ?? slideTransitions[currentSlide]);
    fitCurrentSlide();
  } else if (data?.type === "animation-step" && currentKind === "pptx" && data.index === currentSlide) {
    const currentAnimations = slideAnimations[currentSlide] ?? [];
    const nextStep = Math.max(0, Math.min(currentAnimations.length, data.step));
    if (nextStep === animationStep + 1) {
      applySlideAnimation(pptxContainer, currentAnimations, animationStep);
    } else if (nextStep !== animationStep) {
      restoreSlideAnimationProgress(pptxContainer, currentSlide, currentAnimations, nextStep);
    }
    animationStep = nextStep;
  } else if (data?.type === "video-sync") {
    syncVideo(data);
  } else if (data?.type === "blackout") {
    stage.classList.toggle("is-blackout", Boolean(data.active));
  } else if (data?.type === "aspect-ratio") {
    aspectMode = data.mode ?? "auto";
    fitStage(naturalStageRatio);
    if (previewer) {
      requestAnimationFrame(() => {
        fitPreviewerToViewport(previewer);
        restoreSlideAnimationProgress(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? [], animationStep);
        fitCurrentSlide();
      });
    }
  } else if (data?.type === "presenter-closed") {
    notifyPresenterOffline();
  }
}

if (!channelId || typeof BroadcastChannel === "undefined") {
  statusText.textContent = "OPEN THIS WINDOW FROM THE PRESENTER SCREEN";
} else {
  channel = new BroadcastChannel(`stage-projector-${channelId}`);
  channel.addEventListener("message", handleMessage);
  send({ type: "projector-ready" });
  send({ type: "projector-visible" });
}

window.addEventListener("resize", () => {
  fitStage(stageRatio);
  if (previewer) {
    requestAnimationFrame(() => {
      fitPreviewerToViewport(previewer);
      restoreSlideAnimationProgress(pptxContainer, currentSlide, slideAnimations[currentSlide] ?? [], animationStep);
      fitCurrentSlide();
    });
  }
});

window.addEventListener("pagehide", () => {
  send({ type: "projector-closed" });
  channel?.close();
  if (mediaUrl) URL.revokeObjectURL(mediaUrl);
});

fitStage();
updateFullscreenButton();

document.addEventListener("keydown", (event) => {
  if (event.key === "PageDown" || event.key === "ArrowRight" || event.key === "ArrowDown" || event.key === "Enter") {
    event.preventDefault();
    send({ type: "projector-key", action: "next" });
  } else if (event.key === "PageUp" || event.key === "ArrowLeft" || event.key === "ArrowUp" || event.key === "Backspace") {
    event.preventDefault();
    send({ type: "projector-key", action: "prev" });
  } else if (event.key === " ") {
    event.preventDefault();
    send({ type: "projector-key", action: currentKind === "mp4" ? "toggle-video" : "next" });
  } else if (event.key === "." || event.key === "b" || event.key === "B") {
    event.preventDefault();
    send({ type: "projector-key", action: "blackout" });
  }
});
