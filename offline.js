(function(){["music.js","brand.js"].forEach(function(f){var s=document.createElement("script");s.src=f;document.head.appendChild(s)})})(); // Games IMs: offline app + scores that wait for the internet. Also loads the background music and school branding.
(function () {
    const KEY = "gamesims.pendingScores";
    const read = () => { try { return JSON.parse(localStorage.getItem(KEY) || "[]"); } catch { return []; } };
    const write = list => { try { localStorage.setItem(KEY, JSON.stringify(list)); } catch {} };

    // Keep a score on this device until it reaches the teacher's sheet.
    window.queueScore = function (endpoint, result) {
        const list = read().filter(item => item.result.id !== result.id);
        list.push({endpoint, result});
        write(list);
        showBadge();
    };

    let sending = false;
    window.sendPendingScores = async function () {
        if (sending || !navigator.onLine) return;
        const list = read();
        if (!list.length) return;
        sending = true;
        const left = [];
        for (const item of list) {
            try {
                const res = await fetch(item.endpoint, {method: "POST", body: JSON.stringify(item.result), credentials: "omit"});
                const receipt = JSON.parse(await res.text());
                if (receipt.saved !== item.result.id) left.push(item);   // try again later
            } catch { left.push(item); }
        }
        // Keep anything added while we were sending.
        const sentIds = new Set(list.filter(i => !left.includes(i)).map(i => i.result.id));
        write(read().filter(i => !sentIds.has(i.result.id)));
        sending = false;
        const sent = sentIds.size;
        showBadge(sent ? sent + (sent === 1 ? " saved score was" : " saved scores were") + " sent to your teacher." : "");
    };

    // Small note at the bottom of the screen.
    let badge;
    function showBadge(message) {
        const waiting = read().length;
        const text = message || (waiting ? waiting + (waiting === 1 ? " score is" : " scores are") +
            " saved on this device and will be sent when there is internet." : "") ||
            (!navigator.onLine ? "Offline mode: you can still play." : "");
        if (!badge) {
            badge = document.createElement("div");
            badge.setAttribute("role", "status");
            badge.style.cssText = "position:fixed;left:50%;bottom:12px;transform:translateX(-50%);z-index:9999;" +
                "max-width:92vw;padding:8px 14px;border-radius:999px;font:600 13px/1.3 system-ui,sans-serif;" +
                "background:#1e293b;color:#fff;box-shadow:0 4px 14px rgba(0,0,0,.25);text-align:center";
            document.body.append(badge);
        }
        badge.textContent = text;
        badge.style.display = text ? "block" : "none";
        if (message) setTimeout(() => showBadge(), 5000);
    }

    // "Install app" button (Android Chrome / Edge / desktop Chrome).
    let installEvent;
    window.addEventListener("beforeinstallprompt", e => {
        e.preventDefault();
        installEvent = e;
        if (document.getElementById("installApp")) return;
        const btn = document.createElement("button");
        btn.id = "installApp";
        btn.textContent = "📲 Install app (works offline)";
        btn.style.cssText = "position:fixed;right:12px;top:12px;z-index:9999;padding:8px 14px;border:0;border-radius:999px;" +
            "background:#2563eb;color:#fff;font:600 13px system-ui,sans-serif;cursor:pointer;box-shadow:0 4px 14px rgba(0,0,0,.2)";
        btn.onclick = async () => { btn.remove(); installEvent.prompt(); installEvent = null; };
        document.body.append(btn);
    });
    window.addEventListener("appinstalled", () => document.getElementById("installApp")?.remove());

    window.addEventListener("online", () => { showBadge(); sendPendingScores(); });
    window.addEventListener("offline", () => showBadge());
    const start = () => {
        showBadge();
        sendPendingScores();
        if ("serviceWorker" in navigator && location.protocol.startsWith("http")) {
            navigator.serviceWorker.register("sw.js").catch(err => console.warn("Offline mode not available:", err));
        }
    };
    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start); else start();
})();
