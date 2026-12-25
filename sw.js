// Games IMs offline support.
// When you change any file on the site, raise VERSION by 1 so phones download the new copy.
const VERSION = "games-ims-v13";
const FILES = [
  "./",
  "Great-Scientists-Reviewer.pdf",
  "IS4-Typed-Notes.pdf",
  "Integrated-Science-Reviewer.pdf",
  "assessment-grade2.html",
  "assessment-grade3.html",
  "classroom.css",
  "classroom.js",
  "icons/apple-touch-icon.png",
  "icons/icon-192.png",
  "icons/icon-512.png",
  "icons/icon-maskable-512.png",
  "index.html",
  "inventors.html",
  "language-worker.js",
  "language.css",
  "language.js",
  "let-challenge.html", "let-extra.js", "let-game.js", "music.js", "brand.js", "teacher.html", "class-quiz.html", "assessment-save.js", "tula.html", "let-majors.js", "grade-assessment.html", "assessment-math.js", "assessment-bank.js", "assessment-bank2.js", "science-games-collection.html", "setup.html", "demo-games.html", "demo-bank.js", "demo-math.js", "demo-sci.js",
  "manifest.json",
  "math-games-collection.html",
  "math.html",
  "mobile.css",
  "offline.js",
  "pinball.html",
  "practice.html",
  "quiz.html",
  "quizzes.json",
  "science.html",
  "scores-config.js",
  "tagalog.js",
  "tutorial-images/battle-1.webp",
  "tutorial-images/battle-2.webp",
  "tutorial-images/battle-3.webp",
  "tutorial-images/bridge-1.webp",
  "tutorial-images/bridge-2.webp",
  "tutorial-images/bridge-3.webp",
  "tutorial-images/cafe-1.webp",
  "tutorial-images/cafe-2.webp",
  "tutorial-images/cafe-3.webp",
  "tutorial-images/detective-1.webp",
  "tutorial-images/detective-2.webp",
  "tutorial-images/detective-3.webp",
  "tutorial-images/escape-1.webp",
  "tutorial-images/escape-2.webp",
  "tutorial-images/escape-3.webp",
  "tutorial-images/factory-1.webp",
  "tutorial-images/factory-2.webp",
  "tutorial-images/factory-3.webp",
  "tutorial-images/gravity-1.webp",
  "tutorial-images/gravity-2.webp",
  "tutorial-images/gravity-3.webp",
  "tutorial-images/racing-1.webp",
  "tutorial-images/racing-2.webp",
  "tutorial-images/racing-3.webp",
  "tutorial-images/tower-1.webp",
  "tutorial-images/tower-2.webp",
  "tutorial-images/tower-3.webp",
  "tutorial-images/world-1.webp",
  "tutorial-images/world-2.webp",
  "tutorial-images/world-3.webp",
];

self.addEventListener("install", event => {
  event.waitUntil(caches.open(VERSION).then(cache =>
    // Add one by one, so a single missing file does not stop the rest.
    Promise.all(FILES.map(f => cache.add(new Request(f, {cache: "reload"})).catch(() => {})))
  ).then(() => self.skipWaiting()));
});

self.addEventListener("activate", event => {
  event.waitUntil(caches.keys().then(keys =>
    Promise.all(keys.filter(k => k !== VERSION).map(k => caches.delete(k)))
  ).then(() => self.clients.claim()));
});

self.addEventListener("fetch", event => {
  const req = event.request;
  const url = new URL(req.url);
  // Only this site's own files. Google Sheets saving, Analytics and the AI model go straight to the internet.
  if (req.method !== "GET" || url.origin !== location.origin || url.pathname.endsWith(".gs")) return;
  const fresh = fetch(req).then(res => {
    if (res.ok) { const copy = res.clone(); caches.open(VERSION).then(c => c.put(req, copy)); }
    return res;
  });
  if (req.mode === "navigate") {
    // Pages: newest version when online, saved copy when offline.
    // If the signal is very slow, show the saved copy after 4 seconds.
    const saved = () => caches.match(req, {ignoreSearch: true}).then(r => r || caches.match("index.html"));
    const slow = new Promise(resolve => setTimeout(resolve, 4000)).then(saved);
    event.respondWith(Promise.race([fresh, slow.then(r => r || fresh)]).catch(saved));
  } else {
    // Files: saved copy right away, updated quietly in the background.
    event.respondWith(caches.match(req, {ignoreSearch: true}).then(hit => {
      if (hit) { fresh.catch(() => {}); return hit; }
      return fresh;
    }));
  }
});
