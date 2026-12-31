const presentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
const visualShapeNames = new Set(["sp", "pic", "graphicFrame", "cxnSp", "grpSp"]);
const nonVisualShapeNames = new Set(["nvSpPr", "nvPicPr", "nvGraphicFramePr", "nvCxnSpPr", "nvGrpSpPr"]);
const animationEndHandlers = new WeakMap();

const PRESET_EFFECT_MAP = {
  1: "appear",   // Appear / Disappear
  2: "fly",      // Fly In / Fly Out
  3: "wipe",     // Blinds
  4: "zoom",     // Box
  5: "wipe",     // Checkerboard
  6: "zoom",     // Circle
  8: "zoom",     // Diamond
  9: "fade",     // Dissolve In
  10: "fade",    // Fade
  12: "fly",     // Peek In
  14: "wipe",    // Random Bars
  16: "wipe",    // Split -> fallback wipe
  17: "wipe",    // Strips
  19: "wipe",    // Wedge
  21: "spin",    // Wheel
  22: "wipe",    // Wipe
  23: "zoom",    // Zoom
  24: "fade",    // Random
  26: "zoom",    // Bounce
  28: "spin",    // Swivel
  31: "spin",    // Pinwheel
  35: "spin",    // Flip
  37: "fly",     // Whip
  42: "fly",     // Float In / Float Out
  47: "zoom",    // Stretch / Compress
  49: "fly",     // Rise Up / Sink Down
  50: "zoom",    // Expand
  52: "spin",    // Spinner
  53: "zoom"     // Grow & Turn
};
const nonVisualSourceKeys = ["p:nvSpPr", "p:nvPicPr", "p:nvGraphicFramePr", "p:nvCxnSpPr", "p:nvGrpSpPr"];
const DURATION_BEHAVIOR_NAMES = ["animEffect", "anim", "animScale", "animRot", "animMotion", "animClr"];

function renderedNodeId(node) {
  const source = node?.source;
  if (!source) return null;
  for (const key of nonVisualSourceKeys) {
    const id = source[key]?.["p:cNvPr"]?.attrs?.id;
    if (id !== undefined && id !== null) return String(id);
  }
  return null;
}

function collectTargetsFromRenderedNodes(nodes, path, targets, sortByOrder = false) {
  if (!Array.isArray(nodes) || nodes.length === 0) return 0;
  const ordered = sortByOrder ? [...nodes].sort((a, b) => (a.order > b.order ? 1 : -1)) : nodes;
  ordered.forEach((node, index) => {
    const elementPath = [...path, index];
    const id = renderedNodeId(node);
    if (id) targets.set(id, elementPath);
    if (Array.isArray(node.nodes) && node.nodes.length > 0) {
      collectTargetsFromRenderedNodes(node.nodes, elementPath, targets, true);
    }
  });
  return ordered.length;
}

function directShapeId(shape) {
  const nonVisual = Array.from(shape.children).find((child) => nonVisualShapeNames.has(child.localName));
  const properties = Array.from(nonVisual?.children ?? []).find((child) => child.localName === "cNvPr");
  return properties?.getAttribute("id") ?? null;
}

function collectShapeTargets(containerNode, path, targets) {
  const shapes = Array.from(containerNode.children).filter((child) => visualShapeNames.has(child.localName));
  shapes.forEach((shape, index) => {
    const elementPath = [...path, index];
    const id = directShapeId(shape);
    if (id) targets.set(id, elementPath);
    if (shape.localName === "grpSp") {
      // <p:grpSp> chứa trực tiếp các shape con, không có <p:spTree> lồng bên trong
      collectShapeTargets(shape, elementPath, targets);
    }
  });
  return shapes.length;
}

function animationTarget(node) {
  return node.getElementsByTagNameNS(presentationNamespace, "spTgt")[0]?.getAttribute("spid") ?? null;
}

function animationDuration(node) {
  for (const tagName of DURATION_BEHAVIOR_NAMES) {
    const behaviors = Array.from(node.getElementsByTagNameNS(presentationNamespace, tagName));
    for (const behavior of behaviors) {
      for (const cTn of behavior.getElementsByTagNameNS(presentationNamespace, "cTn")) {
        const duration = Number(cTn.getAttribute("dur"));
        if (Number.isFinite(duration) && duration > 10 && duration <= 10000) {
          return duration;
        }
      }
    }
  }
  const cTnNodes = Array.from(node.getElementsByTagNameNS(presentationNamespace, "cTn"));
  let maxDuration = 0;
  for (const cTn of cTnNodes) {
    const duration = Number(cTn.getAttribute("dur"));
    if (Number.isFinite(duration) && duration > 10 && duration <= 10000 && duration > maxDuration) {
      maxDuration = duration;
    }
  }
  return maxDuration > 0 ? maxDuration : 500;
}

function directionFromPresetSubtype(subtype) {
  switch (Number(subtype)) {
    case 1: return "down";   // From Top -> moves down
    case 2: return "left";   // From Right -> moves left
    case 4: return "up";     // From Bottom -> moves up
    case 8: return "right";  // From Left -> moves right
    default: return "right";
  }
}

function normalizeFilter(filter = "fade") {
  const normalized = filter.toLowerCase();
  const argument = normalized.match(/\(([^)]*)\)/)?.[1] ?? "";
  const direction = argument.includes("left") ? "left"
    : argument.includes("right") ? "right"
      : argument.includes("top") || argument === "up" ? "up"
        : argument.includes("bottom") || argument === "down" ? "down"
          : "right";
  if (
    normalized.startsWith("wipe") ||
    normalized.startsWith("blinds") ||
    normalized.startsWith("strips") ||
    normalized.startsWith("checkerboard") ||
    normalized.startsWith("barn") ||
    normalized.startsWith("wedge") ||
    normalized.startsWith("randombars")
  ) return { effect: "wipe", direction };
  if (normalized.startsWith("fly") || normalized.startsWith("slide")) return { effect: "fly", direction };
  if (
    normalized.startsWith("zoom") ||
    normalized.startsWith("box") ||
    normalized.startsWith("circle") ||
    normalized.startsWith("diamond") ||
    normalized.startsWith("plus")
  ) return { effect: "zoom", direction: argument };
  if (normalized.startsWith("wheel") || normalized.startsWith("spin")) return { effect: "spin", direction };
  return { effect: "fade", direction };
}

function resolveEffectFromContainer(parNode, cTn) {
  const presetId = Number(cTn.getAttribute("presetID"));
  const presetSubtype = cTn.getAttribute("presetSubtype");
  const animEffect = parNode.getElementsByTagNameNS(presentationNamespace, "animEffect")[0];

  if (animEffect) {
    const normalized = normalizeFilter(animEffect.getAttribute("filter") || "fade");
    return {
      effect: normalized.effect,
      direction: normalized.direction,
      duration: animationDuration(parNode)
    };
  }

  if (PRESET_EFFECT_MAP[presetId]) {
    const effect = PRESET_EFFECT_MAP[presetId];
    return {
      effect,
      direction: directionFromPresetSubtype(presetSubtype),
      duration: effect === "appear" ? 0 : animationDuration(parNode)
    };
  }

  if (parNode.getElementsByTagNameNS(presentationNamespace, "animScale").length > 0) {
    return { effect: "zoom", direction: "right", duration: animationDuration(parNode) };
  }
  if (parNode.getElementsByTagNameNS(presentationNamespace, "animRot").length > 0) {
    return { effect: "spin", direction: "right", duration: animationDuration(parNode) };
  }
  if (parNode.getElementsByTagNameNS(presentationNamespace, "anim").length > 0) {
    return { effect: "fly", direction: directionFromPresetSubtype(presetSubtype), duration: animationDuration(parNode) };
  }

  return { effect: "appear", direction: "right", duration: 0 };
}

function getSlideContentRoot(container, slideIndex) {
  const slideWrapper = container.querySelector(`.pptx-preview-slide-wrapper-${slideIndex}`);
  if (!slideWrapper) return null;
  return (
    slideWrapper.querySelector(".slide-wrapper") ||
    slideWrapper.querySelector(".pptx-preview-slide-content") ||
    slideWrapper.firstElementChild ||
    slideWrapper
  );
}

function getAnimationElement(container, animation) {
  const root = getSlideContentRoot(container, animation.slideIndex);
  if (!root) return null;

  const [topIndex, ...nestedIndices] = animation.targetPath;
  const children = Array.from(root.children);

  // Nếu pptx-preview render thêm nền/master trước shape của slide, bù offset từ cuối danh sách
  const offset = animation.topLevelCount && children.length > animation.topLevelCount
    ? children.length - animation.topLevelCount
    : 0;

  let element = children[topIndex + offset];
  for (const index of nestedIndices) {
    element = element?.children[index];
    if (!element) return null;
  }
  return element ?? null;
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

function getAnimationTrigger(cTn) {
  let cursor = cTn;
  for (let depth = 0; depth < 8 && cursor; depth += 1) {
    if (cursor.localName === "seq") break;
    const targetCTn = cursor.localName === "cTn"
      ? cursor
      : cursor.localName === "par"
        ? Array.from(cursor.children ?? []).find((el) => el.localName === "cTn")
        : null;
    const nodeType = targetCTn?.getAttribute("nodeType");
    if (nodeType === "withEffect") return "withPrevious";
    if (nodeType === "afterEffect") return "afterPrevious";
    if (nodeType === "clickEffect") return "click";
    cursor = cursor.parentElement;
  }
  return "click";
}

function resolveAnimationItems(entry) {
  return Array.isArray(entry?.items) ? entry.items : (entry ? [entry] : []);
}

export async function readSlideAnimationsForSlide(presentation, slideIndex) {
  try {
    const slide = presentation?.slides?.[slideIndex];
    const slideFile = slide && presentation?._zipContents?.file(slide.name);
    if (!slideFile) return [];

    const xml = await slideFile.async("text");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const shapeTree = doc.getElementsByTagNameNS(presentationNamespace, "spTree")[0];
    if (!shapeTree) return [];

    const targets = new Map();
    const topLevelCount = Array.isArray(slide.nodes) && slide.nodes.length > 0
      ? collectTargetsFromRenderedNodes(slide.nodes, [], targets, true)
      : collectShapeTargets(shapeTree, [], targets);
    const timing = doc.getElementsByTagNameNS(presentationNamespace, "timing")[0];
    if (!timing) return [];

    const rawAnimations = [];
    const seenEffectKeys = new Set();

    // Đọc theo đúng thứ tự xuất hiện của các khối hiệu ứng <p:cTn presetClass="entr|exit">
    const allCTn = Array.from(timing.getElementsByTagNameNS(presentationNamespace, "cTn"));
    for (const cTn of allCTn) {
      const presetClass = cTn.getAttribute("presetClass");
      if (presetClass !== "entr" && presetClass !== "exit") continue;

      const parNode = cTn.parentElement;
      if (!parNode) continue;

      const shapeId = animationTarget(parNode);
      const targetPath = shapeId && targets.get(shapeId);
      if (!targetPath) {
        if (shapeId) console.warn(`[Slide ${slideIndex + 1}] Không khớp được shapeId=${shapeId} trên DOM`);
        continue;
      }

      const phase = presetClass === "exit" ? "out" : "in";
      const effectKey = `${shapeId}:${phase}:${cTn.getAttribute("id") ?? rawAnimations.length}`;
      if (seenEffectKeys.has(effectKey)) continue;
      seenEffectKeys.add(effectKey);

      const resolved = resolveEffectFromContainer(parNode, cTn);
      rawAnimations.push({
        slideIndex,
        shapeId,
        targetPath,
        topLevelCount,
        phase,
        trigger: getAnimationTrigger(cTn),
        order: rawAnimations.length + 1,
        effect: resolved.effect,
        direction: resolved.direction,
        duration: resolved.duration
      });
    }

    // Fallback nếu file PPTX tạo từ công cụ khác (Google Slides/Keynote) không có presetClass
    if (rawAnimations.length === 0) {
      for (const effectNode of timing.getElementsByTagNameNS(presentationNamespace, "animEffect")) {
        const shapeId = animationTarget(effectNode);
        const targetPath = shapeId && targets.get(shapeId);
        if (!targetPath) continue;
        const normalized = normalizeFilter(effectNode.getAttribute("filter"));
        rawAnimations.push({
          slideIndex,
          shapeId,
          targetPath,
          topLevelCount,
          phase: effectNode.getAttribute("transition") === "out" ? "out" : "in",
          trigger: "click",
          order: rawAnimations.length + 1,
          effect: normalized.effect,
          direction: normalized.direction,
          duration: animationDuration(effectNode)
        });
      }
    }

    if (rawAnimations.length > 0 && typeof console?.table === "function") {
      console.groupCollapsed(`[Slide ${slideIndex + 1}] Animations (${rawAnimations.length})`);
      console.table(rawAnimations.map((a) => ({
        order: a.order,
        shapeId: a.shapeId,
        effect: a.effect,
        phase: a.phase,
        trigger: a.trigger,
        targetPath: a.targetPath.join(".")
      })));
      console.groupEnd();
    }

    // Gom nhóm theo từng lần click: withPrevious / afterPrevious đi kèm nhóm click hiện tại.
    // Các hiệu ứng withPrevious / afterPrevious đứng trước lần click đầu tiên sẽ hiện sẵn (không ẩn).
    const groupedSteps = [];
    for (const anim of rawAnimations) {
      if (anim.trigger === "click") {
        groupedSteps.push({
          ...anim,
          items: [anim]
        });
      } else if (groupedSteps.length > 0) {
        groupedSteps[groupedSteps.length - 1].items.push(anim);
      }
    }

    return groupedSteps;
  } catch {
    return [];
  }
}

export async function readSlideAnimations(presentation) {
  const slides = presentation?.slides ?? [];
  return Promise.all(slides.map((_, index) => readSlideAnimationsForSlide(presentation, index)));
}

export function resetSlideAnimations(container, slideIndex, animations) {
  const initialPhases = new Map();
  const allItems = [];
  for (const entry of animations) {
    for (const animation of resolveAnimationItems(entry)) {
      if (animation.slideIndex !== slideIndex) continue;
      allItems.push(animation);
      const targetKey = animation.targetPath.join(".");
      if (!initialPhases.has(targetKey)) initialPhases.set(targetKey, animation.phase);
    }
  }
  for (const animation of allItems) {
    const element = getAnimationElement(container, animation);
    if (!element) {
      console.warn(`[Slide ${slideIndex + 1}] Không tìm thấy phần tử DOM cho shapeId=${animation.shapeId ?? "?"} (path=${animation.targetPath.join(".")}) — giữ nguyên hiển thị.`);
      continue;
    }
    clearElementAnimation(element);
    element.style.visibility = initialPhases.get(animation.targetPath.join(".")) === "in" ? "hidden" : "";
  }
}

function applySingleAnimation(container, animation, animate = true) {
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

export function applySlideAnimation(container, animations, animationIndex, animate = true) {
  const entry = animations[animationIndex];
  if (!entry) return false;
  let applied = false;
  for (const item of resolveAnimationItems(entry)) {
    if (applySingleAnimation(container, item, animate)) {
      applied = true;
    }
  }
  return applied;
}

export function restoreSlideAnimationProgress(container, slideIndex, animations, completedCount) {
  resetSlideAnimations(container, slideIndex, animations);
  const indices = animations
    .map((animation, index) => (animation.slideIndex === slideIndex ? index : -1))
    .filter((index) => index >= 0);
  for (const index of indices.slice(0, completedCount)) {
    applySlideAnimation(container, animations, index, false);
  }
  // Đảm bảo ở bước cuối luôn hiện đầy đủ nội dung giống thumbnail (trừ đối tượng có hiệu ứng exit cuối cùng)
  if (completedCount >= indices.length) {
    const finalPhases = new Map();
    for (const index of indices) {
      for (const item of resolveAnimationItems(animations[index])) {
        finalPhases.set(item.targetPath.join("."), item.phase);
      }
    }
    for (const index of indices) {
      for (const item of resolveAnimationItems(animations[index])) {
        const el = getAnimationElement(container, item);
        if (!el) continue;
        if (finalPhases.get(item.targetPath.join(".")) !== "out") {
          clearElementAnimation(el);
          el.style.visibility = "visible";
        }
      }
    }
  }
}
