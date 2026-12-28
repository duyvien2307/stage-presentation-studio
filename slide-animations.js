const presentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
const visualShapeNames = new Set(["sp", "pic", "graphicFrame", "cxnSp", "grpSp"]);
const nonVisualShapeNames = new Set(["nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr", "nvGrpSpPr"]);
const animationEndHandlers = new WeakMap();

function directShapeId(shape) {
  const nonVisual = Array.from(shape.children).find((child) => nonVisualShapeNames.has(child.localName));
  const properties = Array.from(nonVisual?.children ?? []).find((child) => child.localName === "cNvPr");
  return properties?.getAttribute("id") ?? null;
}

function collectShapeTargets(shapeTree, path, targets) {
  const shapes = Array.from(shapeTree.children).filter((child) => visualShapeNames.has(child.localName));
  shapes.forEach((shape, index) => {
    const elementPath = [...path, index];
    const id = directShapeId(shape);
    if (id) targets.set(id, elementPath);
    if (shape.localName === "grpSp") {
      const nestedTree = Array.from(shape.children).find((child) => child.localName === "spTree");
      if (nestedTree) collectShapeTargets(nestedTree, elementPath, targets);
    }
  });
}

function animationTarget(animationElement) {
  return animationElement.getElementsByTagNameNS(presentationNamespace, "spTgt")[0]?.getAttribute("spid") ?? null;
}

function animationDuration(animationElement) {
  const behavior = animationElement.getElementsByTagNameNS(presentationNamespace, "cTn")[0];
  const duration = Number(behavior?.getAttribute("dur"));
  return Number.isFinite(duration) && duration > 0 ? Math.min(duration, 10000) : 500;
}

function normalizeFilter(filter = "fade") {
  const normalized = filter.toLowerCase();
  const argument = normalized.match(/\(([^)]*)\)/)?.[1] ?? "";
  const direction = argument.includes("left") ? "left"
    : argument.includes("right") ? "right"
      : argument.includes("top") || argument === "up" ? "up"
        : argument.includes("bottom") || argument === "down" ? "down"
          : "right";
  if (normalized.startsWith("wipe")) return { effect: "wipe", direction };
  if (normalized.startsWith("fly")) return { effect: "fly", direction };
  if (normalized.startsWith("zoom") || normalized.startsWith("box")) return { effect: "zoom", direction: argument };
  if (normalized.startsWith("wheel") || normalized.startsWith("spin")) return { effect: "spin", direction };
  if (normalized.startsWith("fade")) return { effect: "fade", direction };
  return { effect: "fade", direction };
}

function getAnimationElement(container, animation) {
  let parent = container.querySelector(`.pptx-preview-slide-wrapper-${animation.slideIndex} .slide-wrapper`);
  for (const index of animation.targetPath) {
    parent = parent?.children[index];
    if (!parent) return null;
  }
  return parent;
}

function clearElementAnimation(element) {
  const handler = animationEndHandlers.get(element);
  if (handler) element.removeEventListener("animationend", handler);
  animationEndHandlers.delete(element);
  element.classList.remove("pptx-object-animating");
  element.style.removeProperty("--object-animation-duration");
  delete element.dataset.objectEffect;
  delete element.dataset.objectPhase;
  delete element.dataset.objectDirection;
}

export async function readSlideAnimations(presentation) {
  return Promise.all(presentation.slides.map(async (slide, slideIndex) => {
    const slideFile = presentation._zipContents.file(slide.name);
    if (!slideFile) return [];
    const xml = await slideFile.async("text");
    const document = new DOMParser().parseFromString(xml, "application/xml");
    const shapeTree = document.getElementsByTagNameNS(presentationNamespace, "spTree")[0];
    if (!shapeTree) return [];
    const targets = new Map();
    collectShapeTargets(shapeTree, [], targets);
    const timing = document.getElementsByTagNameNS(presentationNamespace, "timing")[0];
    if (!timing) return [];
    const animations = [];
    const animatedShapeIds = new Set();
    for (const effectNode of timing.getElementsByTagNameNS(presentationNamespace, "animEffect")) {
      const shapeId = animationTarget(effectNode);
      const targetPath = shapeId && targets.get(shapeId);
      if (!targetPath) {
        if (shapeId) console.warn(`Animation target ${shapeId} on slide ${slideIndex + 1} could not be matched to a rendered shape.`);
        continue;
      }
      const normalized = normalizeFilter(effectNode.getAttribute("filter"));
      animatedShapeIds.add(shapeId);
      animations.push({
        slideIndex,
        targetPath,
        phase: effectNode.getAttribute("transition") === "out" ? "out" : "in",
        effect: normalized.effect,
        direction: normalized.direction,
        duration: animationDuration(effectNode)
      });
    }
    const initializedShapeIds = new Set();
    for (const setNode of timing.getElementsByTagNameNS(presentationNamespace, "set")) {
      const shapeId = animationTarget(setNode);
      const targetPath = shapeId && targets.get(shapeId);
      const attribute = setNode.getElementsByTagNameNS(presentationNamespace, "attrName")[0]?.textContent;
      const value = setNode.getElementsByTagNameNS(presentationNamespace, "strVal")[0]?.getAttribute("val");
      if (!targetPath || animatedShapeIds.has(shapeId) || initializedShapeIds.has(shapeId) || attribute !== "style.visibility") continue;
      initializedShapeIds.add(shapeId);
      animations.push({
        slideIndex,
        targetPath,
        phase: value === "hidden" ? "out" : "in",
        effect: "appear",
        direction: "right",
        duration: 0
      });
    }
    return animations;
  }));
}

export function resetSlideAnimations(container, slideIndex, animations) {
  const initialPhases = new Map();
  for (const animation of animations) {
    if (animation.slideIndex !== slideIndex) continue;
    const targetKey = animation.targetPath.join(".");
    if (!initialPhases.has(targetKey)) initialPhases.set(targetKey, animation.phase);
  }
  for (const animation of animations) {
    if (animation.slideIndex !== slideIndex) continue;
    const element = getAnimationElement(container, animation);
    if (!element) continue;
    clearElementAnimation(element);
    element.style.visibility = initialPhases.get(animation.targetPath.join(".")) === "in" ? "hidden" : "";
  }
}

export function applySlideAnimation(container, animations, animationIndex, animate = true) {
  const animation = animations[animationIndex];
  if (!animation) return false;
  const element = getAnimationElement(container, animation);
  if (!element) return false;
  clearElementAnimation(element);
  element.style.visibility = "visible";
  if (!animate || animation.duration === 0 || animation.effect === "appear") {
    element.style.visibility = animation.phase === "out" ? "hidden" : "visible";
    return true;
  }
  element.dataset.objectEffect = animation.effect;
  element.dataset.objectPhase = animation.phase;
  element.dataset.objectDirection = ["left", "right", "up", "down"].includes(animation.direction)
    ? animation.direction
    : "right";
  element.style.setProperty("--object-animation-duration", `${animation.duration}ms`);
  const handleAnimationEnd = () => {
    if (animationEndHandlers.get(element) !== handleAnimationEnd) return;
    animationEndHandlers.delete(element);
    element.classList.remove("pptx-object-animating");
    element.style.removeProperty("--object-animation-duration");
    if (animation.phase === "out") element.style.visibility = "hidden";
  };
  animationEndHandlers.set(element, handleAnimationEnd);
  element.addEventListener("animationend", handleAnimationEnd, { once: true });
  void element.offsetWidth;
  element.classList.add("pptx-object-animating");
  return true;
}

export function restoreSlideAnimationProgress(container, slideIndex, animations, completedCount) {
  resetSlideAnimations(container, slideIndex, animations);
  const indices = animations
    .map((animation, index) => animation.slideIndex === slideIndex ? index : -1)
    .filter((index) => index >= 0);
  for (const index of indices.slice(0, completedCount)) {
    applySlideAnimation(container, animations, index, false);
  }
}
