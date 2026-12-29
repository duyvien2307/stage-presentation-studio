const presentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
const p14Namespace = "http://schemas.microsoft.com/office/powerpoint/2010/main";
const supportedTransitions = new Set([
  "fade", "push", "wipe", "cover", "pull", "split", "wheel", "zoom",
  "dissolve", "blinds", "checker", "strips", "comb", "plus", "wedge",
  "circle", "diamond", "newsflash"
]);

function transitionDuration(transition) {
  const rawDur = transition.getAttributeNS(p14Namespace, "dur") || transition.getAttribute("dur");
  const numericDur = Number(rawDur);
  if (Number.isFinite(numericDur) && numericDur > 0 && numericDur <= 10000) {
    return numericDur;
  }
  const speed = transition.getAttribute("spd");
  return speed === "fast" ? 300 : speed === "slow" ? 1000 : 600;
}

export async function readSlideTransition(presentation, slideIndex) {
  try {
    const slide = presentation?.slides?.[slideIndex];
    const slideFile = slide && presentation?._zipContents?.file(slide.name);
    if (!slideFile) return null;
    const xml = await slideFile.async("text");
    const document = new DOMParser().parseFromString(xml, "application/xml");
    const transitions = Array.from(document.getElementsByTagNameNS(presentationNamespace, "transition"));
    if (transitions.length === 0) return null;

    let fallbackTransition = null;
    for (const transition of transitions) {
      const children = Array.from(transition.children).filter((child) => child.localName !== "sndAc");
      if (children.length === 0) continue;
      const effect = children.find((child) => supportedTransitions.has(child.localName));
      if (effect) {
        return {
          effect: effect.localName,
          direction: effect.getAttribute("dir") || "r",
          orientation: effect.getAttribute("orient") || "horz",
          duration: transitionDuration(transition)
        };
      }
      if (!fallbackTransition) {
        fallbackTransition = {
          effect: "fade",
          direction: "r",
          orientation: "horz",
          duration: transitionDuration(transition)
        };
      }
    }

    return fallbackTransition;
  } catch {
    return null;
  }
}

export async function readSlideTransitions(presentation) {
  const slides = presentation?.slides ?? [];
  return Promise.all(slides.map((_, index) => readSlideTransition(presentation, index)));
}

export function playSlideTransition(container, slideIndex, transition) {
  if (!transition) return;
  const slide = container.querySelector(`.pptx-preview-slide-wrapper-${slideIndex}`);
  if (!slide) return;
  const direction = ["l", "r", "u", "d"].includes(transition.direction)
    ? transition.direction
    : "r";
  slide.dataset.transition = transition.effect;
  slide.dataset.direction = direction;
  slide.dataset.orientation = transition.orientation;
  slide.style.setProperty("--transition-duration", `${transition.duration}ms`);
  slide.classList.remove("pptx-transition-enter");
  void slide.offsetWidth;
  slide.classList.add("pptx-transition-enter");
}
