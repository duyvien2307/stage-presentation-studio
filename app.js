import { playSlideTransition, readSlideTransitions } from "./presentation-effects.js";
import {
  applySlideAnimation,
  readSlideAnimations,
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
const intervalRow = document.querySelector("#interval-row");
const intervalSelect = document.querySelector("#slide-interval");
const presentButton = document.querySelector("#present-button");
const projectorButton = document.querySelector("#projector-button");
const projectorHint = document.querySelector("#projector-hint");

let currentFileUrl = null;
let currentContentFile = null;
let audioUrl = null;
let connectedDirectory = null;
let projectorChannel = null;
let projectorWindow = null;
let lastVideoSync = 0;
let pptxModulePromise = null;
let pptxPreviewer = null;
let slideCount = 0;
let slideIndex = 0;
let slideTransitions = [];
let slideAnimations = [];
let animationStep = 0;
let stageRatio = 16 / 9;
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
    transition: slideTransitions[slideIndex] ?? null,
    videoTime: videoPlayer.currentTime || 0,
    videoPaused: videoPlayer.paused
  });
}

function resetMedia() {
  stopAutoplay();
  pptxPreviewer?.destroy();
  pptxPreviewer = null;
  videoPlayer.pause();
  videoPlayer.removeAttribute("src");
  videoPlayer.load();
  pptxContainer.replaceChildren();
  welcomeCard.classList.remove("hidden");
  pptxViewport.classList.add("hidden");
  videoPlayer.classList.add("hidden");
  stage.style.aspectRatio = "";
  document.querySelector(".stage-resolution").textContent = "16:9";
  stageRatio = 16 / 9;
  stageLabel.textContent = "READY TO CREATE";
  slideCount = 0;
  slideIndex = 0;
  slideTransitions = [];
  slideAnimations = [];
  animationStep = 0;
  updateSlideControls();
  revokeUrl(currentFileUrl);
  currentFileUrl = null;
  currentContentFile = null;
  fileChip.classList.add("hidden");
  title.textContent = "Untitled presentation";
  syncContentToProjector();
}

function updateSlideControls() {
  const isSlides = slideCount > 0;
  const effectCount = slideAnimations[slideIndex]?.length ?? 0;
  previousButton.disabled = !isSlides || (slideIndex <= 0 && animationStep === 0);
  nextButton.disabled = !isSlides || (slideIndex >= slideCount - 1 && animationStep >= effectCount);
  previousButton.setAttribute("aria-label", animationStep > 0 ? "Previous effect" : "Previous slide");
  nextButton.setAttribute("aria-label", animationStep < effectCount ? "Play next effect" : "Next slide");
  slideCounter.textContent = isSlides ? `${slideIndex + 1} / ${slideCount}` : "— / —";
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
}

function fitPreviewerToViewport(previewer, viewport) {
  const width = Math.max(1, viewport.clientWidth);
  const height = Math.max(1, viewport.clientHeight);
  const scale = Math.min(width / previewer.pptx.width, height / previewer.pptx.height);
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

async function openPowerPoint(file) {
  welcomeCard.classList.add("hidden");
  pptxViewport.classList.remove("hidden");
  stageLabel.textContent = "LOADING SLIDES";
  setLoading(true, "Opening your PowerPoint…");
  try {
    pptxModulePromise ??= import("pptx-preview");
    const { init: initPowerPointPreview } = await pptxModulePromise;
    const width = Math.max(320, Math.round(pptxViewport.clientWidth));
    const height = Math.max(180, Math.round(pptxViewport.clientHeight));
    pptxPreviewer = initPowerPointPreview(pptxContainer, { width, height, mode: "slide" });
    await pptxPreviewer.preview(await file.arrayBuffer());
    const presentation = pptxPreviewer.pptx;
    slideTransitions = await readSlideTransitions(presentation);
    slideAnimations = await readSlideAnimations(presentation);
    stageRatio = presentation.width / presentation.height;
    stage.style.aspectRatio = `${presentation.width} / ${presentation.height}`;
    const standardRatio = Math.abs(stageRatio - 16 / 9) < 0.02 ? "16:9"
      : Math.abs(stageRatio - 4 / 3) < 0.02 ? "4:3"
        : `${stageRatio.toFixed(2)}:1`;
    document.querySelector(".stage-resolution").textContent = standardRatio;
    slideCount = pptxPreviewer.slideCount;
    slideIndex = 0;
    animationStep = 0;
    fitPreviewerToViewport(pptxPreviewer, pptxViewport);
    resetSlideAnimations(pptxContainer, slideIndex, slideAnimations[slideIndex] ?? []);
    fitCurrentSlide();
    pptxContainer.scrollTop = 0;
    stageLabel.textContent = "POWERPOINT READY";
    updateSlideControls();
    syncContentToProjector();
    if (autoplayToggle.checked) startAutoplay();
  } catch (error) {
    console.error("Could not preview this PowerPoint file.", error);
    pptxViewport.classList.add("hidden");
    welcomeCard.classList.remove("hidden");
    stageLabel.textContent = "COULD NOT OPEN FILE";
    alert("This PowerPoint could not be previewed. Try another .pptx file or check your internet connection.");
    resetMedia();
    return;
  } finally {
    setLoading(false);
  }
}

async function openContentFile(file) {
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
  currentFileUrl = URL.createObjectURL(file);
  currentContentFile = file;
  fileChip.classList.remove("hidden");
  fileType.textContent = isPptx ? "PPTX" : "MP4";
  fileName.textContent = file.name;
  title.textContent = file.name.replace(/\.(pptx|mp4)$/i, "");
  if (isPptx) {
    await openPowerPoint(file);
  } else {
    welcomeCard.classList.add("hidden");
    videoPlayer.classList.remove("hidden");
    videoPlayer.src = currentFileUrl;
    stageLabel.textContent = "VIDEO READY";
    videoPlayer.addEventListener("loadedmetadata", () => {
      slideCounter.textContent = "VIDEO";
      sendToProjector({
        type: "video-sync",
        currentTime: videoPlayer.currentTime,
        paused: videoPlayer.paused
      });
    }, { once: true });
    syncContentToProjector();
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
  resetMedia();
  title.textContent = "Untitled presentation";
});

document.querySelector("#welcome-upload").addEventListener("click", () => contentInput.click());
previousButton.addEventListener("click", previousPresentationStep);
nextButton.addEventListener("click", nextPresentationStep);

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
    if (!currentContentFile || !currentContentFile.name.toLowerCase().endsWith(".mp4")) return;
    const now = performance.now();
    if (eventName === "timeupdate" && now - lastVideoSync < 400) return;
    lastVideoSync = now;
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
          await openContentFile(file);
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
}

autoplayToggle.addEventListener("change", () => {
  intervalRow.classList.toggle("hidden", !autoplayToggle.checked);
  if (autoplayToggle.checked) startAutoplay();
  else stopAutoplay();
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
  if (audioContext) audioContext.close();
});
