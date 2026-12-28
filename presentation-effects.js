const presentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
const supportedTransitions = new Set([
  "fade", "push", "wipe", "cover", "pull", "split", "wheel", "zoom",
  "dissolve", "blinds", "checker", "strips", "comb", "plus", "wedge",
  "circle", "diamond", "newsflash"
]);

export async function readSlideTransitions(presentation) {
  return Promise.all(presentation.slides.map(async (slide) => {
    const slideFile = presentation._zipContents.file(slide.name);
    if (!slideFile) return null;
    const xml = await slideFile.async("text");
    const document = new DOMParser().parseFromString(xml, "application/xml");
    const transition = document.getElementsByTagNameNS(presentationNamespace, "transition")[0];
    const effect = transition && Array.from(transition.children)
      .find((child) => supportedTransitions.has(child.localName));
    if (!effect) return null;
    const speed = transition.getAttribute("spd");
    return {
      effect: supportedTransitions.has(effect.localName) ? effect.localName : "fade",
      direction: effect.getAttribute("dir") || "r",
      orientation: effect.getAttribute("orient") || "horz",
      duration: speed === "fast" ? 300 : speed === "slow" ? 1000 : 600
    };
  }));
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
