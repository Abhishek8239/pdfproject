/* Offline support, and receiving files from Android's Share menu.
   Change VERSION whenever you change any file, so installed copies update. */
const VERSION = 'v3';
const FILES = [
 "./",
 "app.css",
 "app.js",
 "icons/192.png",
 "icons/512.png",
 "lib/codemirror/addon/search/searchcursor.js",
 "lib/codemirror/lib/codemirror.css",
 "lib/codemirror/lib/codemirror.js",
 "lib/codemirror/mode/clike/clike.js",
 "lib/codemirror/mode/css/css.js",
 "lib/codemirror/mode/htmlmixed/htmlmixed.js",
 "lib/codemirror/mode/javascript/javascript.js",
 "lib/codemirror/mode/markdown/markdown.js",
 "lib/codemirror/mode/meta.js",
 "lib/codemirror/mode/powershell/powershell.js",
 "lib/codemirror/mode/properties/properties.js",
 "lib/codemirror/mode/python/python.js",
 "lib/codemirror/mode/shell/shell.js",
 "lib/codemirror/mode/sql/sql.js",
 "lib/codemirror/mode/xml/xml.js",
 "lib/codemirror/mode/yaml/yaml.js",
 "lib/dompurify/dist/purify.min.js",
 "lib/fast-formula-parser/build/parser.min.js",
 "lib/jszip/dist/jszip.min.js",
 "lib/marked/marked.min.js",
 "lib/pdf-lib/dist/pdf-lib.min.js",
 "lib/pdfjs-dist/build/pdf.min.js",
 "lib/pdfjs-dist/build/pdf.worker.min.js",
 "lib/ssf/ssf.js",
 "manifest.webmanifest",
 "pdfedit.js",
 "sheet.js",
 "slides.js",
 "text.js",
 "word.js"
];
self.addEventListener('install', e => e.waitUntil(caches.open(VERSION).then(c => c.addAll(FILES.map(f => new Request(f, { cache: 'reload' })))).then(() => self.skipWaiting())));
self.addEventListener('activate', e => e.waitUntil(caches.keys().then(k => Promise.all(k.filter(n => n !== VERSION && n !== 'shared').map(n => caches.delete(n)))).then(() => self.clients.claim())));
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (u.origin !== location.origin) return;
  if (e.request.method === 'POST' && u.pathname.endsWith('/share')) {
    e.respondWith((async () => {
      const f = (await e.request.formData()).get('file');
      if (!f) return Response.redirect('./', 303);
      await (await caches.open('shared')).put('file', new Response(f, { headers: { 'x-name': encodeURIComponent(f.name) } }));
      return Response.redirect('./?shared=1', 303);
    })());
  } else if (e.request.method === 'GET') {
    e.respondWith(caches.open(VERSION).then(c => c.match(e.request, { ignoreSearch: true })).then(r => r || fetch(e.request)));
  }
});
