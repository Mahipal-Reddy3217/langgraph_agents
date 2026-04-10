document.addEventListener("DOMContentLoaded", () => {
    const startBtn      = document.getElementById("startBtn");
    const topicInput    = document.getElementById("topicInput");
    const pageMinInput  = document.getElementById("pageMin");
    const pageMaxInput  = document.getElementById("pageMax");
    const agentBoard    = document.getElementById("agentBoard");
    const statusPill    = document.getElementById("statusPill");
    const reportContent = document.getElementById("reportContent");
    const historyList   = document.getElementById("historyList");
    const dlPdfBtn      = document.getElementById("downloadPdfBtn");
    const dlWordBtn     = document.getElementById("downloadWordBtn");
    const modelSelect   = document.getElementById("modelSelect");
    const pulseIndicator= document.getElementById("pulseIndicator");

    let eventSource = null;
    let finalReport = "";

    // ── Agent color mapping ──────────────────────────────────────────
    function badgeClass(agent) {
        const a = agent.toLowerCase();
        if (a.includes("research"))  return "researcher";
        if (a.includes("plan"))      return "planner";
        if (a.includes("writer") || a.startsWith("writer")) return "writer";
        if (a.includes("assembl"))   return "assembler";
        if (a.includes("review"))    return "reviewer";
        return "system";
    }

    // ── Models ───────────────────────────────────────────────────────
    function loadModels() {
        fetch("/models").then(r => r.json()).then(models => {
            modelSelect.innerHTML = "";
            models.forEach(m => {
                const opt = document.createElement("option");
                opt.value = m;
                opt.textContent = m;
                if (m.includes("phi3") || m.includes("qwen")) opt.selected = true;
                modelSelect.appendChild(opt);
            });
        }).catch(() => {});
    }

    // ── History ──────────────────────────────────────────────────────
    function loadHistory() {
        fetch("/history").then(r => r.json()).then(data => {
            historyList.innerHTML = "";
            if (!data.length) {
                historyList.innerHTML = '<li class="history__empty">No reports yet</li>';
                return;
            }
            data.forEach(item => {
                const li = document.createElement("li");
                li.innerHTML =
                    `<div>
                        <div class="hist-topic">${esc(item.topic)}</div>
                        <div class="hist-meta">${item.date} · ${item.page_range || ""} pages</div>
                    </div>` +
                    `<button class="hist-delete" title="Delete">&times;</button>`;
                li.querySelector(".hist-topic").addEventListener("click", () => loadReport(item.id, li));
                li.querySelector(".hist-delete").addEventListener("click", (e) => { e.stopPropagation(); deleteReport(item.id); });
                historyList.appendChild(li);
            });
        }).catch(() => {});
    }

    function loadReport(id, liEl) {
        document.querySelectorAll(".history li").forEach(n => n.classList.remove("active"));
        if (liEl) liEl.classList.add("active");
        fetch(`/history/${id}`).then(r => r.json()).then(data => {
            if (data.content) {
                finalReport = data.content;
                renderReport(finalReport);
                statusPill.textContent = "Done";
                statusPill.className = "pill pill--done";
                dlPdfBtn.classList.remove("hidden");
                dlWordBtn.classList.remove("hidden");
                agentBoard.innerHTML = `<div class="board__empty"><p>Showing saved report for: "${esc(data.topic)}"</p></div>`;
                if(pulseIndicator) pulseIndicator.classList.add("hidden");
            }
        });
    }

    function deleteReport(id) {
        fetch(`/history/${id}`, { method: "DELETE" }).then(() => loadHistory());
    }

    loadHistory();
    loadModels();

    // ── Run Workflow ──────────────────────────────────────────────────
    startBtn.addEventListener("click", startRun);
    topicInput.addEventListener("keypress", (e) => { if (e.key === "Enter") startRun(); });

    function startRun() {
        const topic   = topicInput.value.trim();
        const pageMin = parseInt(pageMinInput.value) || 5;
        const pageMax = parseInt(pageMaxInput.value) || 10;
        const model   = modelSelect.value || "mistral";
        
        if (!topic) {
            alert("Please type a research topic first!");
            return;
        }

        if (eventSource) eventSource.close();

        // Reset UI
        agentBoard.innerHTML = "";
        reportContent.innerHTML = `<div class="viewer__empty"><p>Generating report for:<br><strong>${esc(topic)}</strong></p></div>`;
        statusPill.textContent = "Running";
        statusPill.className = "pill pill--run";
        if(pulseIndicator) pulseIndicator.classList.remove("hidden");
        dlPdfBtn.classList.add("hidden");
        dlWordBtn.classList.add("hidden");
        finalReport = "";
        startBtn.disabled = true;

        const url = `/stream?topic=${encodeURIComponent(topic)}&model=${encodeURIComponent(model)}&page_min=${pageMin}&page_max=${pageMax}`;
        eventSource = new EventSource(url);

        // System messages
        eventSource.addEventListener("system", (e) => {
            const d = JSON.parse(e.data);
            createCard("System", "system", d.message, true);
        });

        // Section plan → pre-create Writer cards
        eventSource.addEventListener("plan", (e) => {
            const d = JSON.parse(e.data);
            d.sections.forEach(sec => {
                createCard(`Writer-${sec.index+1}`, "writer",
                    `Pending: ${sec.title} (~${sec.word_target} words)`, false, true);
            });
        });

        // Parallel Writer start event
        eventSource.addEventListener("writer_start", (e) => {
            const d = JSON.parse(e.data);
            const agent = d.agent;
            let existingCard = document.getElementById(`card-${agent}`);
            
            // If the card doesn't exist yet, spawn it dynamically
            if (!existingCard) {
                existingCard = createCard(agent, "writer", "Writing section...", false, true);
            }
            
            // Update to WORKING
            existingCard.classList.remove("pending");
            existingCard.classList.add("working");
            existingCard.querySelector(".card-status").textContent = "WORKING";
            existingCard.querySelector(".card-status").className = "card-status working";
            existingCard.querySelector(".card-body").textContent = "Writing chapter. Please wait...";
        });

        // Agent outputs
        eventSource.addEventListener("agent_output", (e) => {
            const d = JSON.parse(e.data);
            const agent = d.agent;
            const bc = badgeClass(agent);

            // For writers, update existing pending card
            const existingCard = document.getElementById(`card-${agent}`);
            if (existingCard) {
                existingCard.classList.remove("pending");
                existingCard.classList.add("working");
                existingCard.querySelector(".card-status").textContent = "WORKING";
                existingCard.querySelector(".card-status").className = "card-status working";
                const body = existingCard.querySelector(".card-body");
                body.textContent = d.content;
                body.scrollTop = body.scrollHeight;

                // Mark done after content received
                setTimeout(() => {
                    existingCard.classList.remove("working");
                    existingCard.classList.add("done");
                    existingCard.querySelector(".card-status").textContent = "DONE";
                    existingCard.querySelector(".card-status").className = "card-status done";
                }, 300);
            } else {
                createCard(agent, bc, d.content, true);
            }
        });

        // Final report
        eventSource.addEventListener("report", (e) => {
            const d = JSON.parse(e.data);
            if (d.content) {
                finalReport = d.content;
                renderReport(finalReport);
                dlPdfBtn.classList.remove("hidden");
                dlWordBtn.classList.remove("hidden");
            }
        });

        // Done
        eventSource.addEventListener("done", () => {
            statusPill.textContent = "Completed";
            statusPill.className = "pill pill--done";
            startBtn.disabled = false;
            if(pulseIndicator) pulseIndicator.classList.add("hidden");
            eventSource.close();
            loadHistory();
        });

        // Error
        eventSource.addEventListener("error", (e) => {
            const d = e.data ? JSON.parse(e.data) : { error: "Connection lost" };
            createCard("Error", "system", d.error, true);
            statusPill.textContent = "Error";
            statusPill.className = "pill pill--error";
            startBtn.disabled = false;
            if(pulseIndicator) pulseIndicator.classList.add("hidden");
            eventSource.close();
        });
    }

    // ── Card Factory ──────────────────────────────────────────────────
    function createCard(agent, type, content, markDone, isPending) {
        const card = document.createElement("div");
        card.className = `agent-card ${isPending ? "pending" : markDone ? "done" : "working"}`;
        card.id = `card-${agent}`;

        const statusText = isPending ? "PENDING" : markDone ? "DONE" : "WORKING";
        const statusCls  = isPending ? "" : markDone ? "done" : "working";

        card.innerHTML =
            `<div class="card-head">` +
            `  <span class="card-badge ${type}">${esc(agent).toUpperCase()}</span>` +
            `  <span class="card-status ${statusCls}">${statusText}</span>` +
            `</div>` +
            `<div class="card-body">${esc(content)}</div>`;

        agentBoard.appendChild(card);
        return card;
    }

    // ── Render Markdown Report ────────────────────────────────────────
    try { mermaid.initialize({ startOnLoad: false, theme: 'base' }); } catch(e) {}
    
    function renderReport(md) {
        reportContent.className = "viewer__body md";
        
        // Parse markdown to HTML
        let html = marked.parse(md);
        
        // Convert markdown codeblocks for mermaid into native mermaid divs
        html = html.replace(/<pre><code class="language-mermaid">([\s\S]*?)<\/code><\/pre>/gi, '<div class="mermaid">$1</div>');
        
        reportContent.innerHTML = html;
        reportContent.scrollTop = 0;
        
        // Render charts synchronously
        setTimeout(() => {
            try { mermaid.init(undefined, document.querySelectorAll('.mermaid')); } catch (e) { console.error("Mermaid parsing failed", e); }
        }, 100);
    }

    // ── Downloads ─────────────────────────────────────────────────────
    dlPdfBtn.addEventListener("click", () => {
        if (!finalReport) return;
        html2pdf().set({
            margin: [15, 15, 15, 15], 
            filename: "Autonomous_Report.pdf",
            image: { type: "jpeg", quality: 0.98 },
            html2canvas: { scale: 2, useCORS: true },
            jsPDF: { unit: "mm", format: "a4", orientation: "portrait" },
        }).from(reportContent).save();
    });

    dlWordBtn.addEventListener("click", () => {
        if (!finalReport) return;
        fetch("/download/docx", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ content: finalReport }),
        })
        .then(r => r.blob())
        .then(blob => {
            const a = document.createElement("a");
            a.href = URL.createObjectURL(blob);
            a.download = "Research_Report.docx";
            a.click();
        });
    });

    // ── Util ──────────────────────────────────────────────────────────
    function esc(s) {
        const d = document.createElement("div");
        d.textContent = s;
        return d.innerHTML;
    }
});
