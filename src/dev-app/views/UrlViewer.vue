<template>
  <div class="url-viewer-page">
    <nav class="nav-bar hidden-ui">
      <span class="nav-label">Pages</span>
      <a href="/test/pages/e2e-compare.html">E2E Evaluation</a>
      <a href="/test/pages/index.html">Basic Preview</a>
      <a href="/test/pages/render-slide.html">Single Slide</a>
      <a href="/test/pages/export.html">Model Export</a>
      <RouterLink to="/url-viewer" class="active">URL Viewer</RouterLink>
    </nav>

    <div class="header hidden-ui"><h1>URL Viewer</h1></div>

    <div class="url-bar hidden-ui">
      <input
        v-model="urlInput"
        type="url"
        placeholder="Paste a .pptx URL and press Load..."
        spellcheck="false"
        autocomplete="off"
        @keydown.enter="loadUrl(urlInput.trim())"
      />
      <span class="cache-badge" :class="{ visible: Boolean(cacheEntry) }">
        <span class="cache-dot"></span>
        <span>{{ cacheLabel }}</span>
      </span>
      <button
        v-show="cacheEntry"
        class="ghost"
        title="Clear cache and re-download"
        @click="loadUrl(urlInput.trim(), true)"
      >
        ⟳
      </button>
      <button :disabled="isLoading" @click="loadUrl(urlInput.trim())">Load</button>
    </div>

    <div v-show="errorMessage" class="error-banner">{{ errorMessage }}</div>

    <div ref="stageEl" class="stage">
      <button class="nav-arrow btn-prev" :disabled="prevDisabled" @click="goPrev">&#8592;</button>
      <div ref="containerEl" class="pptx-container" @click="handleContainerClick">
        <div v-if="status.kind === 'empty'" class="empty-state"><p>加载中</p></div>
        <div v-else-if="status.kind === 'loading'" class="loading-state">
          <div class="spinner"></div>
          <p>{{ status.message }}</p>
        </div>
        <div v-else-if="status.kind === 'progress'" class="loading-state">
          <div class="spinner"></div>
          <div class="progress-wrap">
            <p class="phase-label">{{ status.phase }}</p>
            <div class="progress-track">
              <div class="progress-bar" :style="{ width: status.percent + '%' }"></div>
            </div>
            <span class="progress-label">{{ status.label }}</span>
          </div>
        </div>
      </div>
      <button class="nav-arrow btn-next" :disabled="nextDisabled" @click="goNext">&#8594;</button>
      <div v-show="showCounter" class="slide-counter">{{ counterText }}</div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue';
import { useRoute, useRouter } from 'vue-router';
import { PptxViewer, RECOMMENDED_ZIP_LIMITS } from '../../index';

const DEFAULT_URL = 'https://qiniu2.xuandou.vip/sssssssss.pptx';

const URL_VIEWER_ZIP_LIMITS = {
  ...RECOMMENDED_ZIP_LIMITS,
  maxTotalUncompressedBytes: 2 * 1024 * 1024 * 1024,
  maxMediaBytes: 2 * 1024 * 1024 * 1024,
  skipOversizedMedia: true,
};

const ENABLE_ANIMATIONS = true;
const DB_NAME = 'pptx-url-cache';
const STORE = 'files';

type ViewerInstance = Awaited<ReturnType<typeof PptxViewer.open>>;
type CacheEntry = {
  url: string;
  buffer: ArrayBuffer;
  cachedAt: number;
  size: number;
};
type Status =
  | { kind: 'empty' }
  | { kind: 'loading'; message: string }
  | { kind: 'progress'; phase: string; label: string; percent: number };

const route = useRoute();
const router = useRouter();

const stageEl = ref<HTMLElement | null>(null);
const containerEl = ref<HTMLElement | null>(null);
const urlInput = ref(String(route.query.url || DEFAULT_URL));
const cacheEntry = ref<CacheEntry | null>(null);
const errorMessage = ref('');
const isLoading = ref(false);
const status = ref<Status>({ kind: 'empty' });
const viewer = ref<ViewerInstance | null>(null);
const currentSlideIndex = ref(0);
const slideCount = ref(0);
const animationStepCount = ref(0);
const currentAnimationStep = ref(0);
const hasNextAnimation = ref(false);

let fitRafId: number | null = null;
let touchStartX = 0;

const pdfjs = {
  moduleUrl: new URL('pdfjs-dist/build/pdf.min.mjs', import.meta.url).toString(),
  workerUrl: new URL('pdfjs-dist/build/pdf.worker.min.mjs', import.meta.url).toString(),
};

const cacheLabel = computed(() => {
  const entry = cacheEntry.value;
  return entry ? `Cached · ${fmt(entry.size)} · ${ago(entry.cachedAt)}` : 'Cached';
});
const showCounter = computed(() => Boolean(viewer.value));
const counterText = computed(() => {
  const stepLabel =
    animationStepCount.value > 0
      ? `  ·  build ${currentAnimationStep.value} / ${animationStepCount.value}`
      : '';
  return `${currentSlideIndex.value + 1} / ${slideCount.value || 1}${stepLabel}`;
});
const prevDisabled = computed(() => !viewer.value || currentSlideIndex.value === 0);
const nextDisabled = computed(
  () =>
    !viewer.value ||
    (currentSlideIndex.value === slideCount.value - 1 && !hasNextAnimation.value),
);

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = (event) => {
      (event.target as IDBOpenDBRequest).result.createObjectStore(STORE, { keyPath: 'url' });
    };
    req.onsuccess = (event) => resolve((event.target as IDBOpenDBRequest).result);
    req.onerror = (event) => reject((event.target as IDBOpenDBRequest).error);
  });
}

async function getCached(url: string): Promise<CacheEntry | null> {
  try {
    const db = await openDb();
    return await new Promise((resolve, reject) => {
      const req = db.transaction(STORE, 'readonly').objectStore(STORE).get(url);
      req.onsuccess = (event) => resolve((event.target as IDBRequest<CacheEntry>).result ?? null);
      req.onerror = (event) => reject((event.target as IDBRequest).error);
    });
  } catch {
    return null;
  }
}

async function setCached(url: string, buffer: ArrayBuffer) {
  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).put({ url, buffer, cachedAt: Date.now(), size: buffer.byteLength });
      tx.oncomplete = () => resolve();
      tx.onerror = (event) => reject((event.target as IDBTransaction).error);
    });
  } catch (error) {
    console.warn('Cache write failed:', error);
  }
}

async function deleteCached(url: string) {
  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE, 'readwrite');
      tx.objectStore(STORE).delete(url);
      tx.oncomplete = () => resolve();
      tx.onerror = (event) => reject((event.target as IDBTransaction).error);
    });
  } catch {
    // Ignore cache cleanup failures.
  }
}

const fmt = (bytes: number) =>
  bytes < 1048576 ? `${(bytes / 1024).toFixed(0)} KB` : `${(bytes / 1048576).toFixed(1)} MB`;

function ago(timestamp: number) {
  const seconds = Math.floor((Date.now() - timestamp) / 1000);
  if (seconds < 60) return 'just now';
  if (seconds < 3600) return `${Math.floor(seconds / 60)}m ago`;
  if (seconds < 86400) return `${Math.floor(seconds / 3600)}h ago`;
  return `${Math.floor(seconds / 86400)}d ago`;
}

function syncViewerState() {
  const instance = viewer.value;
  if (!instance) {
    currentSlideIndex.value = 0;
    slideCount.value = 0;
    animationStepCount.value = 0;
    currentAnimationStep.value = 0;
    hasNextAnimation.value = false;
    return;
  }

  currentSlideIndex.value = instance.currentSlideIndex;
  slideCount.value = instance.slideCount;
  animationStepCount.value = instance.animationStepCount;
  currentAnimationStep.value = instance.currentAnimationStep;
  hasNextAnimation.value = instance.hasNextAnimation;
}

function getContainerFitBox(container: HTMLElement) {
  const style = getComputedStyle(container);
  const paddingX = parseFloat(style.paddingLeft) + parseFloat(style.paddingRight);
  const paddingY = parseFloat(style.paddingTop) + parseFloat(style.paddingBottom);

  return {
    width: Math.max(0, container.clientWidth - paddingX),
    height: Math.max(0, container.clientHeight - paddingY),
  };
}

async function fitSlideToStage() {
  const instance = viewer.value;
  const container = containerEl.value;
  if (!instance || !container || !instance.slideWidth || !instance.slideHeight) return;

  const { width: availableWidth, height: availableHeight } = getContainerFitBox(container);
  if (!availableWidth || !availableHeight) return;

  const viewerWidthScale = container.clientWidth / instance.slideWidth;
  const contentWidthScale = availableWidth / instance.slideWidth;
  const heightScale = availableHeight / instance.slideHeight;
  if (!viewerWidthScale || !contentWidthScale || !heightScale) return;

  const targetScale = Math.min(contentWidthScale, heightScale);
  const targetZoom = Math.min(100, (targetScale / viewerWidthScale) * 100);
  await instance.setZoom(targetZoom);
}

function scheduleFitSlideToStage() {
  if (fitRafId !== null) cancelAnimationFrame(fitRafId);
  fitRafId = requestAnimationFrame(() => {
    fitRafId = null;
    void fitSlideToStage();
  });
}

function goNext() {
  const instance = viewer.value;
  if (!instance) return;
  if (instance.hasNextAnimation) {
    instance.advanceAnimation();
    syncViewerState();
    return;
  }
  instance.goToSlide(instance.currentSlideIndex + 1);
}

function goPrev() {
  const instance = viewer.value;
  if (instance) instance.goToSlide(instance.currentSlideIndex - 1);
}

function handleContainerClick(event: MouseEvent) {
  if (!viewer.value) return;
  if ((event.target as HTMLElement).closest('a')) return;
  goNext();
}

function handleKeydown(event: KeyboardEvent) {
  if (document.activeElement?.tagName === 'INPUT') return;
  if (event.key === 'ArrowRight' || event.key === 'ArrowDown' || event.key === ' ') {
    event.preventDefault();
    goNext();
  } else if (event.key === 'ArrowLeft' || event.key === 'ArrowUp') {
    event.preventDefault();
    goPrev();
  }
}

async function fetchWithProgress(
  url: string,
  onProgress: (received: number, total: number) => void,
) {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`HTTP ${response.status} ${response.statusText}`);
  if (!response.body) throw new Error('ReadableStream is not available for this response');

  const total = Number(response.headers.get('content-length')) || 0;
  const reader = response.body.getReader();
  const chunks: Uint8Array[] = [];
  let received = 0;

  while (true) {
    const { done, value } = await reader.read();
    if (done) break;
    chunks.push(value);
    received += value.length;
    onProgress(received, total);
  }

  const out = new Uint8Array(received);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.length;
  }
  return out.buffer;
}

async function loadUrl(url: string, forceRefresh = false) {
  if (!url || !containerEl.value) return;
  errorMessage.value = '';
  isLoading.value = true;
  cacheEntry.value = null;
  syncViewerState();

  let buffer: ArrayBuffer | undefined;

  if (!forceRefresh) {
    const cached = await getCached(url);
    if (cached) {
      status.value = { kind: 'loading', message: '加载中' };
      buffer = cached.buffer;
      cacheEntry.value = cached;
    }
  } else {
    await deleteCached(url);
  }

  if (!buffer) {
    status.value = { kind: 'progress', phase: 'Downloading...', label: '0 KB', percent: 0 };
    try {
      buffer = await fetchWithProgress(url, (received, total) => {
        status.value = {
          kind: 'progress',
          phase: 'Downloading...',
          label: total ? `${fmt(received)} / ${fmt(total)}` : fmt(received),
          percent: total ? Math.min(100, (received / total) * 100) : 0,
        };
      });
      status.value = { kind: 'progress', phase: 'Saving to cache...', label: '100%', percent: 100 };
      await setCached(url, buffer);
      cacheEntry.value = await getCached(url);
      status.value = { kind: 'progress', phase: 'Rendering...', label: '100%', percent: 100 };
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      const hint = error instanceof TypeError && message.includes('fetch') ? ' (CORS may be blocking this URL)' : '';
      errorMessage.value = `Failed to load: ${message}${hint}`;
      status.value = { kind: 'empty' };
      if (containerEl.value) {
        containerEl.value.innerHTML =
          '<div class="empty-state"><p style="color:#e94560">Could not load the presentation</p></div>';
      }
      isLoading.value = false;
      return;
    }
  }

  try {
    if (viewer.value) {
      viewer.value.destroy();
      viewer.value = null;
    }

    await nextTick();
    const container = containerEl.value;
    if (!container) return;
    container.innerHTML = '';

    viewer.value = await PptxViewer.open(buffer, container, {
      renderMode: 'slide',
      animations: ENABLE_ANIMATIONS,
      zipLimits: URL_VIEWER_ZIP_LIMITS,
      pdfjs,
      onSlideError: (index, error) => console.error(`Slide ${index + 1} error:`, error),
      onNodeError: (id, error) => console.warn(`Node ${id} error:`, error),
    });

    viewer.value.on('slidechange', syncViewerState);
    syncViewerState();
    await fitSlideToStage();
    await router.replace({ path: '/url-viewer', query: { ...route.query, url } });
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    errorMessage.value = `Render failed: ${message}`;
    if (containerEl.value) {
      containerEl.value.innerHTML =
        '<div class="empty-state"><p style="color:#e94560">Failed to render PPTX</p></div>';
    }
  } finally {
    isLoading.value = false;
  }
}

watch(urlInput, async (url) => {
  cacheEntry.value = await getCached(url.trim());
});

watch(
  () => route.query.url,
  (url) => {
    const nextUrl = String(url || DEFAULT_URL);
    if (nextUrl !== urlInput.value) {
      urlInput.value = nextUrl;
      void loadUrl(nextUrl);
    }
  },
);

onMounted(() => {
  window.addEventListener('resize', scheduleFitSlideToStage);
  document.addEventListener('keydown', handleKeydown);

  const stage = stageEl.value;
  stage?.addEventListener(
    'touchstart',
    (event) => {
      touchStartX = event.touches[0].clientX;
    },
    { passive: true },
  );
  stage?.addEventListener(
    'touchend',
    (event) => {
      const dx = event.changedTouches[0].clientX - touchStartX;
      if (Math.abs(dx) > 50) {
        if (dx < 0) goNext();
        else goPrev();
      }
    },
    { passive: true },
  );

  void loadUrl(urlInput.value.trim());
});

onBeforeUnmount(() => {
  window.removeEventListener('resize', scheduleFitSlideToStage);
  document.removeEventListener('keydown', handleKeydown);
  if (fitRafId !== null) cancelAnimationFrame(fitRafId);
  viewer.value?.destroy();
});
</script>

<style scoped>
.url-viewer-page,
:global(html),
:global(body),
:global(#app) {
  width: 100%;
  height: 100%;
  overflow: hidden;
}

.hidden-ui {
  display: none;
}

.url-bar {
  align-items: center;
  gap: 8px;
  padding: 10px 16px;
  background: var(--bg-surface);
  border-bottom: 1px solid var(--border);
}

.url-bar input {
  flex: 1;
  min-width: 0;
  padding: 8px 12px;
  border: 1px solid var(--border);
  border-radius: 8px;
  background: var(--bg-raised);
  color: #e8e8f0;
  font-family: inherit;
  font-size: 13px;
}

.url-bar input:focus {
  outline: none;
  border-color: var(--accent);
}

.url-bar button {
  padding: 8px 18px;
  border: none;
  border-radius: 8px;
  background: var(--accent);
  color: #fff;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  white-space: nowrap;
  transition: opacity 0.15s;
}

.url-bar button:hover:not(:disabled) {
  opacity: 0.85;
}

.url-bar button:disabled {
  opacity: 0.45;
  cursor: not-allowed;
}

.url-bar button.ghost {
  padding: 7px 12px;
  border: 1px solid var(--border);
  background: transparent;
  color: var(--text-muted);
  font-size: 15px;
}

.url-bar button.ghost:hover:not(:disabled) {
  border-color: var(--accent);
  color: var(--accent);
  opacity: 1;
}

.cache-badge {
  display: none;
  align-items: center;
  gap: 5px;
  padding: 4px 10px;
  border: 1px solid rgba(52, 211, 153, 0.35);
  border-radius: 20px;
  background: rgba(52, 211, 153, 0.12);
  color: #34d399;
  font-size: 11px;
  font-weight: 600;
  white-space: nowrap;
  cursor: default;
}

.cache-badge.visible {
  display: flex;
}

.cache-dot {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: #34d399;
}

.stage {
  position: relative;
  width: 100vw;
  height: 100vh;
  overflow: hidden;
  user-select: none;
  touch-action: pan-y;
  background-color: #ffd2b7;
  background-image:
    radial-gradient(circle at 18% 18%, rgba(255, 255, 255, 0.55) 0 46px, transparent 47px),
    radial-gradient(circle at 82% 16%, rgba(255, 247, 184, 0.75) 0 62px, transparent 63px),
    radial-gradient(circle at 78% 82%, rgba(98, 210, 190, 0.45) 0 120px, transparent 121px),
    radial-gradient(circle at 12% 78%, rgba(255, 139, 132, 0.42) 0 130px, transparent 131px),
    linear-gradient(135deg, #9fe7ff 0%, #ffd7b8 42%, #ffe59a 100%);
  background-size: cover;
}

.pptx-container {
  display: flex;
  align-items: center;
  justify-content: center;
  width: 100%;
  height: 100%;
  min-width: 0;
  min-height: 0;
  box-sizing: border-box;
  padding: 0 0 clamp(28px, 3vh, 40px);
  overflow: hidden;
  background: transparent;
}

.nav-arrow {
  position: absolute;
  top: 0;
  bottom: 0;
  z-index: 10;
  display: flex;
  align-items: center;
  justify-content: center;
  width: 56px;
  border: none;
  border-radius: 0;
  background: transparent;
  color: var(--text-muted);
  font-size: 24px;
  cursor: pointer;
  transition:
    color 0.15s,
    background 0.15s;
}

.nav-arrow:hover:not(:disabled) {
  color: #e8e8f0;
  background: rgba(255, 255, 255, 0.05);
}

.nav-arrow:disabled {
  opacity: 0.2;
  cursor: not-allowed;
}

.btn-prev {
  left: 0;
}

.btn-next {
  right: 0;
}

.slide-counter {
  position: absolute;
  left: 50%;
  bottom: 10px;
  z-index: 10;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 12px;
  color: var(--text-muted);
  font-size: 12px;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  transform: translateX(-50%);
}

.loading-state,
.empty-state {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  min-height: 260px;
  color: var(--text-muted);
}

.loading-state {
  gap: 16px;
}

.empty-state {
  gap: 8px;
}

.spinner {
  width: 36px;
  height: 36px;
  border: 3px solid var(--border);
  border-top-color: var(--accent);
  border-radius: 50%;
  animation: spin 0.8s linear infinite;
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

.progress-wrap {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  width: 260px;
}

.phase-label {
  margin: 0;
  font-size: 13px;
}

.progress-track {
  width: 100%;
  height: 4px;
  overflow: hidden;
  border-radius: 2px;
  background: var(--border);
}

.progress-bar {
  height: 100%;
  border-radius: 2px;
  background: var(--accent);
  transition: width 0.1s linear;
}

.progress-label {
  color: var(--text-muted);
  font-size: 12px;
  font-variant-numeric: tabular-nums;
}
</style>
