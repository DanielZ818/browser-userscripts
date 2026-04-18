// ==UserScript==
// @name         SharePoint Stream Hotkeys
// @namespace    https://sharepoint.com/
// @version      1.1.1
// @description  Adds keyboard shortcuts to SharePoint Stream videos.
// @match        https://*.sharepoint.com/*/_layouts/15/stream.aspx*
// @run-at       document-idle
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  const config = {
    seekBackSeconds: 5,
    seekForwardSeconds: 15,
    jumpBackSeconds: 10,
    jumpForwardSeconds: 10,
    volumeStep: 0.1,
    fallbackPlaybackRates: [0.5, 0.8, 1, 1.2, 1.5, 1.8, 2],
    speedMenuTimeoutMs: 600,
  };

  function installStyleOverrides() {
    const styleId = 'sharepoint-stream-hotkeys-style-overrides';

    if (document.getElementById(styleId)) {
      return;
    }

    const style = document.createElement('style');
    style.id = styleId;
    style.textContent = `
      .oneplayer-root .fluent-critical-ui-container,
      .oneplayer-root .fluent-mtc-container,
      .oneplayer-root .critical-playback-container--top-gradient-fix,
      .oneplayer-root .fluent-critical-ui-container::before,
      .oneplayer-root .fluent-critical-ui-container::after,
      .oneplayer-root .fluent-mtc-container::before,
      .oneplayer-root .fluent-mtc-container::after,
      .oneplayer-root .critical-playback-container--top-gradient-fix::before,
      .oneplayer-root .critical-playback-container--top-gradient-fix::after {
        background: transparent !important;
        background-image: none !important;
      }
    `;

    document.head.appendChild(style);
  }

  const toggleKeys = new Set([' ', 'k', 'K', 'm', 'M', 'f', 'F']);
  const stepKeys = new Set(['[', ']']);
  const editableSelectors = [
    'input',
    'textarea',
    'select',
    '[contenteditable="true"]',
    '[role="textbox"]',
  ].join(',');

  function isEditableElement(element) {
    if (!(element instanceof Element)) {
      return false;
    }

    if (element.matches(editableSelectors)) {
      return true;
    }

    if (element.closest(editableSelectors)) {
      return true;
    }

    return element.isContentEditable;
  }

  function shouldIgnoreShortcut(event) {
    if (event.defaultPrevented) {
      return true;
    }

    if (event.ctrlKey || event.metaKey || event.altKey) {
      return true;
    }

    if (event.repeat && (toggleKeys.has(event.key) || stepKeys.has(event.key))) {
      return true;
    }

    if (isEditableElement(event.target)) {
      return true;
    }

    if (isEditableElement(document.activeElement)) {
      return true;
    }

    return false;
  }

  function isVisibleVideo(video) {
    if (!(video instanceof HTMLVideoElement)) {
      return false;
    }

    if (!video.isConnected) {
      return false;
    }

    const rect = video.getBoundingClientRect();
    const style = window.getComputedStyle(video);

    if (rect.width <= 0 || rect.height <= 0) {
      return false;
    }

    if (style.display === 'none' || style.visibility === 'hidden') {
      return false;
    }

    return true;
  }

  function getVisibleVideos() {
    return Array.from(document.querySelectorAll('video')).filter(isVisibleVideo);
  }

  function getLargestVisibleVideo(videos) {
    let bestVideo = null;
    let bestArea = -1;

    for (const video of videos) {
      const rect = video.getBoundingClientRect();
      const area = rect.width * rect.height;

      if (area > bestArea) {
        bestArea = area;
        bestVideo = video;
      }
    }

    return bestVideo;
  }

  function getActiveVideo() {
    const videos = getVisibleVideos();

    if (videos.length === 0) {
      return null;
    }

    const playingVideo = videos.find((video) => {
      return !video.paused && !video.ended && video.readyState > 0;
    });

    return playingVideo || getLargestVisibleVideo(videos);
  }

  function clampTime(video, nextTime) {
    if (!Number.isFinite(nextTime)) {
      return video.currentTime;
    }

    if (Number.isFinite(video.duration) && video.duration >= 0) {
      return Math.min(Math.max(nextTime, 0), video.duration);
    }

    return Math.max(nextTime, 0);
  }

  function seekVideo(video, deltaSeconds) {
    if (!video) {
      return false;
    }

    const nextTime = clampTime(video, video.currentTime + deltaSeconds);
    video.currentTime = nextTime;
    return true;
  }

  function adjustVolume(video, delta) {
    if (!video) {
      return false;
    }

    const nextVolume = Math.min(Math.max(video.volume + delta, 0), 1);
    video.volume = nextVolume;

    if (delta > 0) {
      video.muted = false;
    }

    return true;
  }

  async function togglePlayPause(video) {
    if (!video) {
      return false;
    }

    try {
      if (video.paused || video.ended) {
        await video.play();
      } else {
        video.pause();
      }
    } catch (error) {
      console.debug('SharePoint Stream Hotkeys: play/pause failed.', error);
    }

    return true;
  }

  function toggleMute(video) {
    if (!video) {
      return false;
    }

    video.muted = !video.muted;
    return true;
  }

  function sleep(milliseconds) {
    return new Promise((resolve) => window.setTimeout(resolve, milliseconds));
  }

  async function waitFor(callback, timeoutMs, intervalMs = 50) {
    const deadline = Date.now() + timeoutMs;

    while (Date.now() < deadline) {
      const value = callback();

      if (value) {
        return value;
      }

      await sleep(intervalMs);
    }

    return callback();
  }

  function isVisibleElement(element) {
    if (!(element instanceof HTMLElement)) {
      return false;
    }

    if (!element.isConnected) {
      return false;
    }

    const rect = element.getBoundingClientRect();
    const style = window.getComputedStyle(element);

    if (rect.width <= 0 || rect.height <= 0) {
      return false;
    }

    if (style.display === 'none' || style.visibility === 'hidden') {
      return false;
    }

    return true;
  }

  function getElementLabel(element) {
    return [
      element.getAttribute('aria-label'),
      element.getAttribute('title'),
      element.textContent,
    ]
      .filter(Boolean)
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function parsePlaybackRate(text, allowBareNumber = false) {
    const normalizedText = String(text || '').replace(/\s+/g, ' ').trim();
    const rateMatch =
      normalizedText.match(/\b([0-9]+(?:\.[0-9]+)?)\s*(?:x|×)\b/i) ||
      (allowBareNumber
        ? normalizedText.match(/^(?:playback\s+speed\s*)?([0-9]+(?:\.[0-9]+)?)$/i)
        : null);

    if (!rateMatch) {
      return null;
    }

    const rate = Number(rateMatch[1]);

    if (!Number.isFinite(rate) || rate < 0.1 || rate > 4) {
      return null;
    }

    return Number(rate.toFixed(2));
  }

  function getPlaybackScope(video) {
    return video.closest('.oneplayer-root') || document;
  }

  function revealPlayerControls(video) {
    const scope = getPlaybackScope(video);
    const target = scope instanceof Element ? scope : video;
    const rect = target.getBoundingClientRect();
    const eventOptions = {
      bubbles: true,
      cancelable: true,
      clientX: rect.left + rect.width / 2,
      clientY: rect.top + rect.height / 2,
    };

    target.dispatchEvent(new MouseEvent('mousemove', eventOptions));
    video.dispatchEvent(new MouseEvent('mousemove', eventOptions));
  }

  function getPlaybackSpeedButton(video) {
    const scope = getPlaybackScope(video);
    const selectors = [
      'button[aria-label*="Playback speed" i]',
      'button[title*="Playback speed" i]',
      'button[aria-label*="Playback rate" i]',
      'button[title*="Playback rate" i]',
      'button[aria-label*="Speed" i]',
      'button[title*="Speed" i]',
      '[role="button"][aria-label*="Playback speed" i]',
      '[role="button"][aria-label*="Playback rate" i]',
      '[role="button"][aria-label*="Speed" i]',
    ];

    const candidates = Array.from(scope.querySelectorAll(selectors.join(',')));

    return (
      candidates.find((candidate) => {
        if (!isVisibleElement(candidate)) {
          return false;
        }

        return /playback\s+(speed|rate)|\bspeed\b/i.test(getElementLabel(candidate));
      }) || null
    );
  }

  function getPlaybackRateOptions() {
    const candidates = Array.from(
      document.querySelectorAll(
        '[role="menuitemradio"], [role="menuitem"], [role="option"], [aria-checked]'
      )
    );
    const options = [];
    const seenRates = new Set();

    for (const candidate of candidates) {
      if (!isVisibleElement(candidate)) {
        continue;
      }

      if (candidate.getAttribute('aria-disabled') === 'true' || candidate.hasAttribute('disabled')) {
        continue;
      }

      const role = candidate.getAttribute('role') || '';
      const parentMenu = candidate.closest('[role="menu"], [role="listbox"]');
      const isMenuOption =
        role === 'menuitemradio' ||
        role === 'menuitem' ||
        role === 'option' ||
        candidate.hasAttribute('aria-checked');

      if (!parentMenu && !isMenuOption) {
        continue;
      }

      const rate = parsePlaybackRate(getElementLabel(candidate), true);

      if (rate === null || seenRates.has(rate)) {
        continue;
      }

      seenRates.add(rate);
      options.push({ element: candidate, rate });
    }

    return options.sort((first, second) => first.rate - second.rate);
  }

  function normalizeRates(rates) {
    const sortedRates = rates
      .filter((rate) => Number.isFinite(rate) && rate >= 0.1 && rate <= 4)
      .map((rate) => Number(rate.toFixed(2)))
      .sort((first, second) => first - second);
    const uniqueRates = [];

    for (const rate of sortedRates) {
      if (!uniqueRates.some((existingRate) => isSameRate(existingRate, rate))) {
        uniqueRates.push(rate);
      }
    }

    return uniqueRates;
  }

  function isSameRate(firstRate, secondRate) {
    return Math.abs(firstRate - secondRate) < 0.01;
  }

  function getSteppedPlaybackRate(rates, currentRate, direction) {
    const sortedRates = normalizeRates(rates);

    if (sortedRates.length === 0) {
      return null;
    }

    if (direction > 0) {
      return sortedRates.find((rate) => rate > currentRate + 0.01) || sortedRates.at(-1);
    }

    return (
      sortedRates
        .slice()
        .reverse()
        .find((rate) => rate < currentRate - 0.01) || sortedRates[0]
    );
  }

  function setPlaybackRate(video, rate) {
    video.playbackRate = rate;
    video.defaultPlaybackRate = rate;
    video.dispatchEvent(new Event('ratechange', { bubbles: true }));
  }

  async function stepPlaybackRateViaMenu(video, direction) {
    revealPlayerControls(video);

    let options = getPlaybackRateOptions();

    if (options.length === 0) {
      const speedButton = getPlaybackSpeedButton(video);

      if (!speedButton) {
        return false;
      }

      speedButton.click();
      options = await waitFor(() => {
        const nextOptions = getPlaybackRateOptions();
        return nextOptions.length > 0 ? nextOptions : null;
      }, config.speedMenuTimeoutMs);
    }

    if (!options || options.length < 2) {
      return false;
    }

    const nextRate = getSteppedPlaybackRate(
      options.map((option) => option.rate),
      video.playbackRate,
      direction
    );

    if (nextRate === null) {
      return false;
    }

    const nextOption = options.find((option) => isSameRate(option.rate, nextRate));

    if (!nextOption) {
      return false;
    }

    nextOption.element.click();
    await waitFor(() => isSameRate(video.playbackRate, nextRate), config.speedMenuTimeoutMs);
    return true;
  }

  async function stepPlaybackRate(video, direction) {
    if (!video) {
      return false;
    }

    if (await stepPlaybackRateViaMenu(video, direction)) {
      return true;
    }

    const fallbackRate = getSteppedPlaybackRate(
      config.fallbackPlaybackRates,
      video.playbackRate,
      direction
    );

    if (fallbackRate === null) {
      return false;
    }

    setPlaybackRate(video, fallbackRate);
    return true;
  }

  function getFullscreenButton() {
    const candidateSelectors = [
      'button[aria-label*="Full screen" i]',
      'button[aria-label*="Fullscreen" i]',
      'button[title*="Full screen" i]',
      'button[title*="Fullscreen" i]',
      '[role="button"][aria-label*="Full screen" i]',
      '[role="button"][aria-label*="Fullscreen" i]',
    ];

    const candidates = document.querySelectorAll(candidateSelectors.join(','));

    for (const candidate of candidates) {
      if (!(candidate instanceof HTMLElement)) {
        continue;
      }

      const rect = candidate.getBoundingClientRect();
      const style = window.getComputedStyle(candidate);

      if (rect.width <= 0 || rect.height <= 0) {
        continue;
      }

      if (style.display === 'none' || style.visibility === 'hidden') {
        continue;
      }

      return candidate;
    }

    return null;
  }

  async function toggleFullscreen(video) {
    const fullscreenButton = getFullscreenButton();

    if (fullscreenButton) {
      fullscreenButton.click();
      return true;
    }

    if (!video) {
      return false;
    }

    try {
      if (document.fullscreenElement) {
        await document.exitFullscreen();
      } else {
        const target = video.parentElement || video;
        await target.requestFullscreen();
      }
    } catch (error) {
      console.debug('SharePoint Stream Hotkeys: fullscreen failed.', error);
    }

    return true;
  }

  async function handleShortcut(event) {
    if (shouldIgnoreShortcut(event)) {
      return;
    }

    const video = getActiveVideo();
    if (!video) {
      return;
    }

    let handled = false;

    switch (event.key) {
      case 'ArrowLeft':
        handled = seekVideo(video, -config.seekBackSeconds);
        break;
      case 'ArrowRight':
        handled = seekVideo(video, config.seekForwardSeconds);
        break;
      case 'ArrowUp':
        handled = adjustVolume(video, config.volumeStep);
        break;
      case 'ArrowDown':
        handled = adjustVolume(video, -config.volumeStep);
        break;
      case '[':
        handled = await stepPlaybackRate(video, -1);
        break;
      case ']':
        handled = await stepPlaybackRate(video, 1);
        break;
      case ' ':
      case 'k':
      case 'K':
        handled = await togglePlayPause(video);
        break;
      case 'j':
      case 'J':
        handled = seekVideo(video, -config.jumpBackSeconds);
        break;
      case 'l':
      case 'L':
        handled = seekVideo(video, config.jumpForwardSeconds);
        break;
      case 'm':
      case 'M':
        handled = toggleMute(video);
        break;
      case 'f':
      case 'F':
        handled = await toggleFullscreen(video);
        break;
      default:
        handled = false;
        break;
    }

    if (!handled) {
      return;
    }

    event.preventDefault();
    event.stopPropagation();
  }

  document.addEventListener(
    'keydown',
    (event) => {
      void handleShortcut(event);
    },
    true
  );

  installStyleOverrides();
})();
