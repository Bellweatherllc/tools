// eslint.config.js — repo-wide no-undef check for a tool's extracted <script> block.
//
// CORE tools are single-file HTML with no bundler, so there's no static way to see
// across a page's own inline script and the external libraries (CDN, lib/*.js) it
// loads via <script src>. This config declares those as known globals so the check
// stays about catching real bugs in the page's own script — a variable referenced
// out of scope, a typo, a block-scoped const used after its block closed (the
// "openB is not defined" bug, Project Pipeline v1208) — not about libraries ESLint
// can't otherwise see.
//
// Run it against the EXTRACTED <script> block (the same .js file `node --check`
// already runs against), not the .html file itself — ESLint doesn't parse HTML here.
// See CLAUDE.md's "Delivery discipline" for the exact command.
//
// New shared lib in lib/*.js, or a new CDN library? Add its global name below —
// otherwise every tool that loads it will report false positives.

module.exports = [
  {
    files: ['**/*.js'],
    languageOptions: {
      ecmaVersion: 'latest',
      sourceType: 'script',
      globals: {
        // Browser / Web APIs
        window: 'readonly', document: 'readonly', navigator: 'readonly', location: 'readonly',
        history: 'readonly', screen: 'readonly', console: 'readonly', fetch: 'readonly',
        setTimeout: 'readonly', clearTimeout: 'readonly', setInterval: 'readonly', clearInterval: 'readonly',
        requestAnimationFrame: 'readonly', cancelAnimationFrame: 'readonly', queueMicrotask: 'readonly',
        localStorage: 'readonly', sessionStorage: 'readonly', indexedDB: 'readonly',
        alert: 'readonly', confirm: 'readonly', prompt: 'readonly',
        URL: 'readonly', URLSearchParams: 'readonly', Blob: 'readonly', File: 'readonly', FileReader: 'readonly', FormData: 'readonly',
        Event: 'readonly', CustomEvent: 'readonly', EventTarget: 'readonly',
        MutationObserver: 'readonly', ResizeObserver: 'readonly', IntersectionObserver: 'readonly',
        Node: 'readonly', Element: 'readonly', HTMLElement: 'readonly', SVGElement: 'readonly', DocumentFragment: 'readonly',
        DOMParser: 'readonly', XMLSerializer: 'readonly', DOMPoint: 'readonly', DOMRect: 'readonly', DOMMatrix: 'readonly',
        Image: 'readonly', Audio: 'readonly', Worker: 'readonly', WebSocket: 'readonly', Notification: 'readonly',
        AbortController: 'readonly', AbortSignal: 'readonly', ReadableStream: 'readonly',
        NodeFilter: 'readonly', BroadcastChannel: 'readonly', createImageBitmap: 'readonly', OffscreenCanvas: 'readonly',
        addEventListener: 'readonly', removeEventListener: 'readonly', dispatchEvent: 'readonly',
        CSS: 'readonly', CanvasRenderingContext2D: 'readonly',
        crypto: 'readonly', performance: 'readonly', structuredClone: 'readonly',
        getComputedStyle: 'readonly', matchMedia: 'readonly',
        innerWidth: 'readonly', innerHeight: 'readonly', devicePixelRatio: 'readonly',
        scrollX: 'readonly', scrollY: 'readonly', pageXOffset: 'readonly', pageYOffset: 'readonly',
        atob: 'readonly', btoa: 'readonly',
        TextEncoder: 'readonly', TextDecoder: 'readonly', Intl: 'readonly',
        self: 'readonly', top: 'readonly', parent: 'readonly', frames: 'readonly', opener: 'readonly', globalThis: 'readonly',
        customElements: 'readonly',
        // Repo-shared libs (lib/*.js) — loaded via <script src> before a tool's own inline script
        SherpaAuth: 'readonly', SherpaLookup: 'readonly', ProjectThread: 'readonly',
        ScopeAI: 'readonly', SelNav: 'readonly', SelProjects: 'readonly', SalesNav: 'readonly', SelBudget: 'readonly',
        // CDN libraries this repo loads
        msal: 'readonly', d3: 'readonly', html2pdf: 'readonly', jspdf: 'readonly',
        JSZip: 'readonly', marked: 'readonly', XLSX: 'readonly',
      },
    },
    rules: {
      'no-undef': 'error',
    },
  },
];
