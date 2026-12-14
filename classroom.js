const practiceMode = new URLSearchParams(location.search).get("practice") === "1";
const gameKey = location.pathname.split("/").pop().split(".")[0];
const session = practiceMode ? null : JSON.parse(sessionStorage.getItem("classroom.players") || "null");
const players = session?.game === gameKey ? session.roster : [];
if (!practiceMode && !players.length) location.replace("index.html?game=" + gameKey);
window.addEventListener("pageshow", event => {
    if (event.persisted && !practiceMode &&
        sessionStorage.getItem("classroom.players") !== JSON.stringify(session)) {
        location.replace("index.html?game=" + gameKey);
    }
});

const strip = document.getElementById("playerStrip");
strip.append(practiceMode ? "Practice round · Scores stay on this screen" :
    players.map(p => p.name + " · " + p.section).join(" / "));
const exitLink = document.createElement("a");
exitLink.href = practiceMode ? "practice.html" : "index.html";
exitLink.textContent = practiceMode ? "Practice instructions" : "Next player";
strip.append(exitLink);

function recordResult(container, player, score, total) {
    const ratio = score / total;
    const remark = ratio >= .9 ? "Outstanding!" : ratio >= .7 ? "Great job!" : ratio >= .5 ? "Good effort!" : "Keep practicing!";
    const summary = document.createElement("p");
    summary.textContent = (player ? player.name + " · " : "") + score + " / " + total +
        " (" + Math.round(ratio * 100) + "%) · " + remark;
    container.append(summary);
    if (practiceMode || !player) {
        const note = document.createElement("p");
        note.textContent = "Practice round: this score is NOT saved. To save it, go to Home, choose the game, and enter your name and section.";
        container.append(note);
        return;
    }
    const status = document.createElement("p");
    status.setAttribute("role", "status");
    container.append(status);
    if (!resultsEndpoint) {
        status.textContent = "Score appears here only. The class sheet still needs to be connected.";
        return;
    }
    const id = Array.from(crypto.getRandomValues(new Uint32Array(4)), n => n.toString(16).padStart(8,"0")).join("");
    const result = {id, game:gameKey, ...player, score, total};
    async function save() {
        status.textContent = "Saving score…";
        try {
            const response = await fetch(resultsEndpoint, {method:"POST", body:JSON.stringify(result), credentials:"omit"});
            const raw = await response.text();
            let receipt;
            try { receipt = JSON.parse(raw); } catch { throw Error("The class sheet did not answer. Check the Apps Script deployment."); }
            if (receipt.error) throw Error(receipt.error);
            if (!response.ok || receipt.saved !== id) throw Error("Missing receipt");
            status.textContent = "Score saved for your teacher.";
        } catch (err) {
            console.warn("Score not saved:", err);
            // No internet: keep the score on this device and send it later.
            if (window.queueScore && (!navigator.onLine || err instanceof TypeError)) {
                window.queueScore(resultsEndpoint, {...result, playedAt: new Date().toISOString()});
                status.textContent = "No internet right now. Your score is saved on this device and will be sent to your teacher automatically when there is internet.";
                return;
            }
            status.textContent = "Save could not be confirmed" + (err && err.message ? " (" + err.message + ")" : "") + ". ";
            const retry = document.createElement("button");
            retry.textContent = "Try saving again";
            retry.onclick = save;
            status.append(retry);
        }
    }
    save();
}
