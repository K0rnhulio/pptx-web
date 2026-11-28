// Presentation mode for hosted links (/p/<slug>).
//
// - The viewer fills the whole screen: no toolbar, no thumbnail sidebar.
// - An optional cover page (one wide image for desktop, one tall image for
//   phones) is shown first. Scrolling or swiping zooms into the cover and the
//   slides appear behind it.
// - On phones the first tap switches to real fullscreen where the browser
//   allows it (browsers never allow fullscreen without a tap).

export function readHostedSettings(doc = document) {
  const element = doc.getElementById('pptx-hosted');
  if (!element) return null;
  try {
    return JSON.parse(element.textContent);
  } catch {
    return null;
  }
}

/** Chooses which cover to use for each screen shape (either one may be missing). */
export function pickCovers(covers = {}) {
  const desktop = covers.desktop || covers.mobile || null;
  const mobile = covers.mobile || covers.desktop || null;
  return desktop ? { desktop, mobile } : null;
}

/** Progress of the cover animation, 0 (cover fully visible) to 1 (gone). */
export function coverProgress(scrollTop, coverHeight) {
  if (!(coverHeight > 0)) return 1;
  return Math.min(1, Math.max(0, scrollTop / coverHeight));
}

export function setupHosted({ app, stage, settings, toggleFullscreen }) {
  app.classList.add('is-hosted', 'sidebar-closed');
  const coarse = window.matchMedia('(pointer: coarse)').matches;
  const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const canFullscreen = Boolean(document.fullscreenEnabled && app.requestFullscreen);

  // Floating counter and fullscreen button.
  const controls = document.createElement('div');
  controls.className = 'hosted-controls';
  const counter = document.createElement('span');
  counter.className = 'hosted-counter';
  controls.append(counter);
  if (canFullscreen) {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'hosted-fullscreen';
    button.setAttribute('aria-label', 'Fullscreen');
    button.innerHTML =
      '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5" /></svg>';
    button.addEventListener('click', (event) => {
      event.stopPropagation();
      toggleFullscreen();
    });
    controls.append(button);
  }
  app.append(controls);

  // Phones: the first tap anywhere goes fullscreen (Android; iPhones do not
  // support fullscreen for web pages, there the layout already fills the screen).
  if (coarse && canFullscreen) {
    const enter = () => {
      if (!document.fullscreenElement) app.requestFullscreen({ navigationUI: 'hide' }).catch(() => {});
    };
    app.addEventListener('click', enter, { once: true });
  }

  const covers = pickCovers(settings?.covers);
  let spacer = null;
  let overlay = null;
  let progress = 1;

  if (covers) {
    app.classList.add('has-cover');
    spacer = document.createElement('div');
    spacer.className = 'cover-spacer';
    spacer.setAttribute('aria-hidden', 'true');
    stage.prepend(spacer);

    overlay = document.createElement('div');
    overlay.className = 'cover';
    const picture = document.createElement('picture');
    const source = document.createElement('source');
    source.media = '(orientation: portrait)';
    source.srcset = covers.mobile;
    const img = document.createElement('img');
    img.src = covers.desktop;
    img.alt = settings?.title ?? '';
    img.decoding = 'async';
    img.fetchPriority = 'high';
    picture.append(source, img);
    const hint = document.createElement('div');
    hint.className = 'cover-hint';
    hint.innerHTML = `<span>${coarse ? 'Swipe up' : 'Scroll'}</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6" /></svg>`;
    overlay.append(picture, hint);
    app.append(overlay);

    // The overlay ignores the pointer so touches and the wheel reach the
    // scrolling stage underneath. A tap on the cover area jumps to the slides.
    spacer.addEventListener('click', () => showSlides());

    let frame = 0;
    const update = () => {
      frame = 0;
      progress = coverProgress(stage.scrollTop, spacer.offsetHeight);
      overlay.style.setProperty('--p', progress.toFixed(4));
      overlay.classList.toggle('is-gone', progress >= 0.999);
      app.classList.toggle('on-cover', progress < 0.9);
    };
    stage.addEventListener(
      'scroll',
      () => {
        if (!frame) frame = requestAnimationFrame(update);
      },
      { passive: true },
    );
    window.addEventListener('resize', update);
    update();
  }

  function showSlides() {
    if (!spacer) return;
    stage.scrollTo({ top: spacer.offsetHeight, behavior: reducedMotion ? 'auto' : 'smooth' });
  }

  return {
    hasCover: Boolean(covers),
    isOnCover: () => Boolean(covers) && progress < 0.5,
    showSlides,
    updateCounter(index, count) {
      counter.textContent = count ? `${index + 1} / ${count}` : '';
    },
    /** Called after the presentation renders: keep the cover in view. */
    afterRender() {
      if (spacer && progress < 0.05) stage.scrollTop = 0;
    },
  };
}
