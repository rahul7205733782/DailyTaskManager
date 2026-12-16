/* ============================================================
   SHREE - VOICEOC UNIVERSAL VOICE ASSISTANT
   Version 16.0 - Persistent chat across pages + auto-open panel
   + Push-to-Talk + Fast-Path + Full Data Tools + Ollama LLM
   ============================================================ */

(() => {
    "use strict";
    if (window.__SHREE_INITIALIZED__) return;
    window.__SHREE_INITIALIZED__ = true;

    const BACKEND_BASE = window.VOICEOC_BACKEND_BASE || "http://localhost:8080";
    const AI_PROXY_URL = BACKEND_BASE + "/api/ai/chat";
    const OLLAMA_DIRECT_URL = "http://localhost:11434/v1/chat/completions";
    const OLLAMA_MODEL = "qwen3:1.7b";

    const ROUTES = {
        "dashboard": "dashboard.html",
        "tasks": "tasks.html",
        "client details": "clientdetails.html",
        "clients": "clientdetails.html",
        "bug tracker": "bugtracker.html",
        "bugs": "bugtracker.html",
        "json sheets": "json-sheet.html",
        "json sheet": "json-sheet.html",
        "response sheet": "response-sheet.html",
        "journey map": "journey-map.html",
        "api doc": "api-doc.html",
        "api documentation": "api-doc.html",
        "dashboard monitor": "dashboard-monitor.html",
        "whatsapp bot monitor": "whatsapp-bot-monitor.html",
        "whatsapp monitor": "whatsapp-bot-monitor.html",
        "json diff": "json-diff.html",
        "reports": "reports.html",
        "settings": "settings.html",
        "login": "index.html",
        "register": "register.html",
        "forgot password": "forgot-password.html"
    };

    const CHAT_STORAGE_KEY = "shree_chat_log_v1";
    const OPEN_STORAGE_KEY = "shree_panel_open_v1";
    const HANDSFREE_STORAGE_KEY = "shree_handsfree_v1";

    const state = {
        enabled: false,
        speaking: false,
        commandMode: false,
        recognition: null,
        pendingAction: null,
        femaleVoice: null,
        restartTimer: null,
        lastCommand: "",
        lastResponse: "",
        recognitionStarting: false,
        generation: 0,
        ttsActive: false,
        ttsUtterance: null,
        ttsQueue: [],
        ttsIndex: 0,
        ttsToken: 0,
        finalBuffer: "",
        bufferTimer: null,
        mutedUntil: 0,
        _wakePromptSent: false,
        ollamaBusy: false,
        pttRecognition: null,
        pttActive: false,
        pttTranscript: "",
        chatLog: []
    };

    const $ = id => document.getElementById(id);

    // ---------- Persistence helpers ----------
    function loadChat() {
        try {
            const raw = sessionStorage.getItem(CHAT_STORAGE_KEY);
            if (!raw) return [];
            const arr = JSON.parse(raw);
            return Array.isArray(arr) ? arr.slice(-40) : [];
        } catch (_) { return []; }
    }
    function saveChat(log) {
        try { sessionStorage.setItem(CHAT_STORAGE_KEY, JSON.stringify(log.slice(-40))); } catch (_) {}
    }
    function savePanelOpen(open) {
        try { localStorage.setItem(OPEN_STORAGE_KEY, open ? "1" : "0"); } catch (_) {}
    }
    function wasPanelOpen() {
        try { return localStorage.getItem(OPEN_STORAGE_KEY) === "1"; } catch (_) { return false; }
    }
    function saveHandsFree(v) {
        try { localStorage.setItem(HANDSFREE_STORAGE_KEY, v ? "1" : "0"); } catch (_) {}
    }
    function wasHandsFree() {
        try { return localStorage.getItem(HANDSFREE_STORAGE_KEY) === "1"; } catch (_) { return false; }
    }
    function persistEnabled(v) { try { localStorage.setItem("shree_enabled_v1", v ? "1" : "0"); } catch (_) {} }

    // ---------- Normalization ----------
    function normalize(value) {
        return String(value || "").toLowerCase().normalize("NFD")
            .replace(/[\u0300-\u036f]/g, "").replace(/[^\w\s:+./-]/g, " ")
            .replace(/\s+/g, " ").trim();
    }
    function levenshtein(a, b) {
        a = normalize(a); b = normalize(b);
        if (a === b) return 0; if (!a.length) return b.length; if (!b.length) return a.length;
        const m = Array.from({ length: a.length + 1 }, () => Array(b.length + 1).fill(0));
        for (let i = 0; i <= a.length; i++) m[i][0] = i;
        for (let j = 0; j <= b.length; j++) m[0][j] = j;
        for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
            m[i][j] = Math.min(m[i-1][j]+1, m[i][j-1]+1, m[i-1][j-1] + (a[i-1] === b[j-1] ? 0 : 1));
        return m[a.length][b.length];
    }
    function similarity(a, b) {
        const x = normalize(a), y = normalize(b);
        if (!x || !y) return 0; if (x === y) return 1;
        return 1 - levenshtein(x, y) / Math.max(x.length, y.length);
    }
    function fuzzyContains(text, phrase, threshold = 0.75) {
        const source = normalize(text), target = normalize(phrase);
        if (!source || !target) return false;
        if (source.includes(target)) return true;
        const words = source.split(" "), tw = target.split(" ");
        for (let i = 0; i <= words.length - tw.length; i++)
            if (similarity(words.slice(i, i + tw.length).join(" "), target) >= threshold) return true;
        if (tw.length === 1) return words.some(w => similarity(w, target) >= threshold);
        return false;
    }
    function containsAny(text, phrases) { return phrases.some(p => fuzzyContains(text, p, 0.76)); }
    function correctSpeech(text) {
        let value = normalize(text);
        const corrections = [
            [/\bthree\b/g, "shree"], [/\btree\b/g, "shree"], [/\bsri\b/g, "shree"],
            [/\bshri\b/g, "shree"], [/\bsree\b/g, "shree"], [/\bdash board\b/g, "dashboard"],
            [/\bbug tracking\b/g, "bug tracker"], [/\bwhats app\b/g, "whatsapp"],
            [/\bjson sheet\b/g, "json sheets"]
        ];
        corrections.forEach(([p, r]) => { value = value.replace(p, r); });
        return value;
    }

    function selectFemaleVoice() {
        if (!window.speechSynthesis) return;
        const voices = speechSynthesis.getVoices();
        if (!voices.length) return;
        const fc = voices.filter(v => /female|zira|samantha|susan|karen|heera|aria|jenny|sonia|libby/i.test(v.name));
        state.femaleVoice = fc.find(v => /^en-IN/i.test(v.lang)) || fc.find(v => /^en-GB/i.test(v.lang)) ||
            fc.find(v => /^en-US/i.test(v.lang)) || fc[0] ||
            voices.find(v => /^en-IN/i.test(v.lang)) || voices.find(v => /^en-GB/i.test(v.lang)) ||
            voices.find(v => /^en-US/i.test(v.lang)) || null;
    }
    if (window.speechSynthesis) { selectFemaleVoice(); speechSynthesis.onvoiceschanged = selectFemaleVoice; }

    // ---------- UI ----------
    function buildInterface() {
        if ($("shreeWidget")) return;
        const style = document.createElement("style");
        style.textContent = `
            #shreeWidget { position:fixed; right:24px; bottom:24px; z-index:999999; font-family:Arial,sans-serif; }
            #shreeLauncher { width:60px; height:60px; border:0; border-radius:18px; background:linear-gradient(135deg,#0f766e,#0d9488); color:white; font-size:25px; cursor:pointer; box-shadow:0 7px 25px #0003; }
            #shreePanel { display:none; position:absolute; right:0; bottom:72px; width:365px; max-width:calc(100vw - 32px); height:510px; max-height:calc(100vh - 120px); background:white; color:#172033; border:1px solid #e2e8f0; border-radius:18px; overflow:hidden; box-shadow:0 15px 45px #0003; flex-direction:column; }
            #shreePanel.open { display:flex; }
            .shree-header { background:linear-gradient(120deg,#0f766e,#0d9488); color:white; padding:16px; display:flex; justify-content:space-between; align-items:center; }
            .shree-header strong { font-size:16px; }
            #shreeClose { border:0; background:transparent; color:white; font-size:22px; cursor:pointer; }
            #shreeStatus { padding:10px 13px; background:#f8fafc; border-bottom:1px solid #e2e8f0; color:#64748b; font-size:12px; }
            #shreeStatus[data-state="active"] { color:#0f766e; font-weight:bold; }
            #shreeStatus[data-state="error"] { color:#dc2626; }
            #shreeLog { flex:1; min-height:0; overflow-y:auto; padding:12px; background:#f8fafc; }
            .shree-message { max-width:90%; padding:10px; border-radius:12px; margin-bottom:9px; font-size:13px; line-height:1.5; overflow-wrap:anywhere; }
            .shree-message strong { display:block; font-size:11px; margin-bottom:4px; }
            .shree-message.assistant { background:white; border:1px solid #e2e8f0; margin-right:auto; }
            .shree-message.user { background:#ccfbf1; color:#134e4a; margin-left:auto; }
            .shree-input-area { background:white; border-top:1px solid #e2e8f0; padding:11px; }
            .shree-input-row { display:flex; gap:7px; }
            #shreeInput { flex:1; min-width:0; padding:10px; border:1px solid #cbd5e1; border-radius:9px; }
            .shree-button { border:0; border-radius:9px; padding:9px 12px; cursor:pointer; user-select:none; touch-action:none; }
            #shreeSend { background:#0f766e; color:white; }
            #shreeMic { background:#e0f2f1; color:#0f766e; font-weight:bold; }
            #shreeMic.holding { background:#fee2e2; color:#dc2626; animation:shreePulse 1s infinite; }
            .shree-footer { display:flex; justify-content:space-between; align-items:center; margin-top:9px; gap:5px; }
            .shree-footer small { font-size:10px; color:#64748b; }
            @keyframes shreePulse { 50% { box-shadow:0 0 0 9px #0d948833; } }
            body.dark-mode #shreePanel { background:#111827; color:white; border-color:#334155; }
            body.dark-mode #shreeLog { background:#0f172a; }
            body.dark-mode #shreeStatus, body.dark-mode .shree-input-area { background:#111827; border-color:#334155; }
            body.dark-mode .shree-message.assistant { background:#1e293b; color:white; border-color:#334155; }
        `;
        document.head.appendChild(style);

        const widget = document.createElement("div");
        widget.id = "shreeWidget";
        widget.innerHTML = `
            <section id="shreePanel">
                <div class="shree-header">
                    <div><strong>✦ Shree Assistant</strong><small>VoiceOC · Persistent</small></div>
                    <button id="shreeClose" type="button">×</button>
                </div>
                <div id="shreeStatus">Hold 🎙 or Spacebar to talk.</div>
                <div id="shreeLog" aria-live="polite"></div>
                <div class="shree-input-area">
                    <div class="shree-input-row">
                        <input id="shreeInput" placeholder="Ask or command Shree...">
                        <button id="shreeMic" class="shree-button" type="button">🎙</button>
                        <button id="shreeSend" class="shree-button" type="button">Send</button>
                    </div>
                    <div class="shree-footer">
                        <small>Push-to-Talk · Space = Hold</small>
                        <button id="shreeEnable" class="shree-button" type="button" style="background:#0f766e;color:white;">Hands-Free</button>
                    </div>
                </div>
            </section>
            <button id="shreeLauncher" type="button" title="Open Shree">✦</button>
        `;
        document.body.appendChild(widget);

        // Restore chat log from previous page
        const stored = loadChat();
        state.chatLog = stored.length ? stored : [
            { type: "assistant", text: "Hello! Hold 🎙 and speak. Release to send." }
        ];
        renderChat();

        // Open panel automatically if it was open on previous page
        if (wasPanelOpen()) {
            $("shreePanel").classList.add("open");
        }
        $("shreeLauncher").onclick = () => {
            const panel = $("shreePanel");
            panel.classList.toggle("open");
            savePanelOpen(panel.classList.contains("open"));
        };
        $("shreeClose").onclick = () => {
            $("shreePanel").classList.remove("open");
            savePanelOpen(false);
        };
        $("shreeSend").onclick = sendTyped;
        $("shreeInput").addEventListener("keydown", e => { if (e.key === "Enter") sendTyped(); });
        $("shreeEnable").onclick = () => { if (state.enabled) disableAssistant(); else enableAssistant(); };

        const micBtn = $("shreeMic");
        micBtn.addEventListener("mousedown", startPTT);
        micBtn.addEventListener("touchstart", startPTT, { passive: true });
        micBtn.addEventListener("mouseup", stopPTT);
        micBtn.addEventListener("mouseleave", stopPTT);
        micBtn.addEventListener("touchend", stopPTT);
        micBtn.addEventListener("touchcancel", stopPTT);

        document.addEventListener("keydown", e => {
            if (e.code === "Space" && $("shreePanel").classList.contains("open") &&
                document.activeElement !== $("shreeInput") && !state.pttActive && !e.repeat) {
                e.preventDefault(); startPTT();
            }
        });
        document.addEventListener("keyup", e => {
            if (e.code === "Space" && state.pttActive) { e.preventDefault(); stopPTT(); }
        });
    }

    function renderChat() {
        const log = $("shreeLog"); if (!log) return;
        log.innerHTML = "";
        state.chatLog.forEach(m => {
            const item = document.createElement("div");
            item.className = "shree-message " + m.type;
            const heading = document.createElement("strong");
            heading.textContent = m.type === "user" ? "You" : "Shree";
            const content = document.createElement("div");
            content.textContent = m.text;
            item.append(heading, content);
            log.appendChild(item);
        });
        log.scrollTop = log.scrollHeight;
    }

    function addMessage(type, message) {
        state.chatLog.push({ type, text: message });
        state.chatLog = state.chatLog.slice(-40);
        saveChat(state.chatLog);
        const log = $("shreeLog"); if (!log) return;
        const item = document.createElement("div");
        item.className = "shree-message " + type;
        const heading = document.createElement("strong");
        heading.textContent = type === "user" ? "You" : "Shree";
        const content = document.createElement("div");
        content.textContent = message;
        item.append(heading, content);
        log.appendChild(item); log.scrollTop = log.scrollHeight;
    }

    function setStatus(message, type = "normal") {
        const el = $("shreeStatus"); if (!el) return;
        el.textContent = message; el.dataset.state = type;
    }
    function respond(message, voice = true) {
        state.lastResponse = message;
        addMessage("assistant", message);
        setStatus(message);
        if (voice) speak(message);
    }

    function speak(message) {
        if (!message || !window.speechSynthesis) return;
        state.ttsToken++; const token = state.ttsToken;
        speechSynthesis.cancel();
        state.ttsQueue = []; state.ttsIndex = 0;
        const sentences = String(message).replace(/\s+/g, " ").match(/[^.!?]+[.!?]+|[^.!?]+$/g) || [String(message)];
        let chunk = "";
        sentences.forEach(s => {
            s = s.trim(); if (!s) return;
            if (chunk && (chunk + " " + s).trim().length > 180) { state.ttsQueue.push(chunk.trim()); chunk = s; }
            else { chunk += " " + s; }
        });
        if (chunk.trim()) state.ttsQueue.push(chunk.trim());
        state.ttsActive = true; state.speaking = true; state.mutedUntil = Date.now() + 999999;
        setStatus("Shree is speaking...");

        function next() {
            if (token !== state.ttsToken) return;
            if (state.ttsIndex >= state.ttsQueue.length) {
                state.ttsActive = false; state.speaking = false; state.ttsUtterance = null;
                state.mutedUntil = Date.now() + 600;
                if (state.enabled) { setStatus("Listening for Shree...", "active"); ensureRecognitionAlive(); }
                return;
            }
            const u = new SpeechSynthesisUtterance(state.ttsQueue[state.ttsIndex]);
            selectFemaleVoice();
            if (state.femaleVoice) { u.voice = state.femaleVoice; u.lang = state.femaleVoice.lang; } else u.lang = "en-IN";
            u.rate = 0.95; u.pitch = 1.08; state.ttsUtterance = u;
            u.onstart = () => { if (token !== state.ttsToken) return; state.ttsActive = true; state.speaking = true; };
            u.onend = () => { if (token !== state.ttsToken) return; state.ttsIndex++; next(); };
            u.onerror = () => { if (token !== state.ttsToken) return; state.ttsIndex++; next(); };
            speechSynthesis.speak(u);
        }
        next();
    }
    function stopSpeaking() {
        if (!window.speechSynthesis) return;
        state.ttsToken++; state.ttsQueue = []; state.ttsIndex = 0;
        state.speaking = false; state.ttsActive = false; state.ttsUtterance = null;
        state.mutedUntil = Date.now() + 100; speechSynthesis.cancel();
    }

    function getRecognitionClass() { return window.SpeechRecognition || window.webkitSpeechRecognition; }

    // ---------- PUSH-TO-TALK ----------
    async function startPTT(e) {
        if (e && e.preventDefault) e.preventDefault();
        if (state.pttActive) return;
        if (state.ttsActive) stopSpeaking();
        const Recognition = getRecognitionClass();
        if (!Recognition) { setStatus("Speech recognition not supported.", "error"); return; }

        state.pttActive = true;
        state.pttTranscript = "";
        $("shreeMic").classList.add("holding");
        $("shreeMic").textContent = "🔴";
        setStatus("Listening... release to send.", "active");

        try {
            if (navigator.mediaDevices && navigator.mediaDevices.getUserMedia) {
                const stream = await navigator.mediaDevices.getUserMedia({
                    audio: { echoCancellation: true, noiseSuppression: true, autoGainControl: true }
                });
                stream.getTracks().forEach(t => t.stop());
            }
            const rec = new Recognition();
            rec.lang = "en-IN";
            rec.continuous = true;
            rec.interimResults = true;
            rec.maxAlternatives = 3;
            state.pttRecognition = rec;

            rec.onresult = event => {
                let text = "";
                for (let i = event.resultIndex; i < event.results.length; i++) {
                    const r = event.results[i];
                    const t = (r[0].transcript || "").trim();
                    if (t) text += " " + t;
                }
                if (text.trim()) {
                    state.pttTranscript = text.trim();
                    setStatus("Listening: " + state.pttTranscript.slice(-60), "active");
                }
            };
            rec.onerror = event => {
                if (event.error === "not-allowed" || event.error === "service-not-allowed") {
                    setStatus("Microphone permission denied.", "error");
                    stopPTT();
                }
            };
            rec.onend = () => { state.pttRecognition = null; };
            rec.start();
        } catch (err) {
            setStatus("Microphone error: " + err.message, "error");
            stopPTT();
        }
    }

    function stopPTT(e) {
        if (e && e.preventDefault) e.preventDefault();
        if (!state.pttActive) return;
        state.pttActive = false;
        $("shreeMic").classList.remove("holding");
        $("shreeMic").textContent = "🎙";
        setStatus("Processing...", "active");

        const rec = state.pttRecognition;
        if (rec) { try { rec.stop(); } catch (_) {} }

        setTimeout(() => {
            const text = (state.pttTranscript || "").trim();
            state.pttTranscript = "";
            if (text) processCommand(text);
            else respond("I did not hear anything.");
        }, 250);
    }

    // ---------- HANDS-FREE ----------
    async function enableAssistant() {
        const Recognition = getRecognitionClass();
        if (!Recognition) { setStatus("Speech recognition not supported.", "error"); return; }
        if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) { setStatus("Mic requires localhost.", "error"); return; }
        if (state.enabled) return;
        try {
            const stream = await navigator.mediaDevices.getUserMedia({ audio: { echoCancellation: true, noiseSuppression: true, autoGainControl: true } });
            stream.getTracks().forEach(t => t.stop());
            const recognition = new Recognition();
            recognition.lang = "en-IN"; recognition.continuous = true; recognition.interimResults = true; recognition.maxAlternatives = 5;
            state.recognition = recognition; const myGeneration = ++state.generation;
            recognition.onstart = () => {
                if (myGeneration !== state.generation) return;
                state.enabled = true; state.recognitionStarting = false; persistEnabled(true); saveHandsFree(true);
                setStatus('Hands-Free active. Say "Shree" + command.', "active");
                $("shreeEnable").textContent = "Disable Hands-Free";
            };
            recognition.onresult = event => {
                if (myGeneration !== state.generation) return;
                if (state.pttActive || state.ttsActive || Date.now() < state.mutedUntil) return;
                let finalText = "", interimText = "";
                for (let i = event.resultIndex; i < event.results.length; i++) {
                    const r = event.results[i]; const t = (r[0].transcript || "").trim();
                    if (!t) continue;
                    if (r.isFinal) {
                        let best = r[0].transcript;
                        for (let j = 1; j < r.length; j++) if ((r[j].confidence || 0) > (r[0].confidence || 0)) best = r[j].transcript;
                        finalText += " " + best.trim();
                    } else interimText += " " + t;
                }
                if (!state.commandMode && interimText.trim() && containsAny(interimText, ["shree","sri","shri","sree"])) {
                    const rem = normalize(interimText).replace(/\b(hey |ok |okay |hi )?(shree|sri|shri|sree)\b/g, "").trim();
                    if (!rem || rem.length < 2) {
                        if (!state._wakePromptSent) { state._wakePromptSent = true; state.commandMode = true; speak("Yes, I am listening."); }
                    }
                }
                if (finalText.trim()) {
                    const transcript = finalText.trim();
                    state._wakePromptSent = false;
                    if (state.commandMode) {
                        state.commandMode = false;
                        processCommand(transcript.replace(/\bshree\b/gi, "").trim());
                    } else {
                        const clean = correctSpeech(transcript);
                        if (containsAny(clean, ["shree","sri","shri","sree"])) {
                            processCommand(removeWakeWord(transcript));
                        }
                    }
                }
            };
            recognition.onerror = event => {
                if (myGeneration !== state.generation) return;
                state.recognitionStarting = false;
                if (event.error === "not-allowed" || event.error === "service-not-allowed") {
                    state.enabled = false; persistEnabled(false); saveHandsFree(false);
                    setStatus("Microphone permission denied.", "error");
                    $("shreeEnable").textContent = "Hands-Free";
                }
            };
            recognition.onend = () => {
                if (myGeneration !== state.generation) return;
                state.recognitionStarting = false;
                if (state.enabled) ensureRecognitionAlive();
            };
            state.recognitionStarting = true; recognition.start();
        } catch (error) {
            state.enabled = false; state.recognitionStarting = false;
            setStatus("Mic initialization failed: " + error.message, "error");
        }
    }
    function removeWakeWord(text) {
        let value = normalize(text);
        value = value.replace(/^(?:(?:hey|ok|okay|hi)\s+)?(shree|sri|shri|sree|shre|shrey|three|tree|free|chree|shreee)\b/, "");
        value = value.replace(/\b(?:shree|sri|shri|sree|shre|shrey|three|tree|free|chree)\b/g, " ");
        return value.replace(/\s+/g, " ").trim();
    }
    function ensureRecognitionAlive() {
        if (!state.enabled || !state.recognition || state.ttsActive || state.speaking || state.pttActive) return;
        clearTimeout(state.restartTimer);
        state.restartTimer = setTimeout(() => {
            if (!state.enabled || !state.recognition || state.ttsActive || state.speaking || state.pttActive) return;
            try { state.recognition.start(); state.recognitionStarting = true; } catch (_) { state.recognitionStarting = false; }
        }, 300);
    }
    function disableAssistant() {
        state.enabled = false; state.commandMode = false; state.recognitionStarting = false;
        state._wakePromptSent = false; state.generation++;
        persistEnabled(false); saveHandsFree(false);
        clearTimeout(state.restartTimer); clearTimeout(state.bufferTimer);
        if (state.recognition) { try { state.recognition.stop(); } catch (_) {} }
        if (window.speechSynthesis) speechSynthesis.cancel();
        state.speaking = false; state.ttsActive = false;
        $("shreeEnable").textContent = "Hands-Free";
        setStatus("Hands-Free disabled. Hold 🎙 to talk.");
    }

    // ---------- API + Settings ----------
    async function apiGet(path) {
        const res = await fetch(BACKEND_BASE + path);
        if (!res.ok) throw new Error("HTTP " + res.status + " for " + path);
        return res.json();
    }
    async function apiPost(path, body) {
        const res = await fetch(BACKEND_BASE + path, {
            method: "POST", headers: { "Content-Type": "application/json" },
            body: body ? JSON.stringify(body) : undefined
        });
        if (!res.ok) throw new Error("HTTP " + res.status + " for " + path);
        return res.json();
    }
    function getSettings() { try { return JSON.parse(localStorage.getItem("voiceoc_settings") || "{}"); } catch (_) { return {}; } }
    function saveSettings(s) {
        localStorage.setItem("voiceoc_settings", JSON.stringify(s));
        try { window.dispatchEvent(new StorageEvent("storage", { key: "voiceoc_settings", newValue: JSON.stringify(s) })); } catch (_) {}
    }
    function applyDarkModeToPage(dark) {
        const s = getSettings(); s.darkMode = dark; saveSettings(s);
        document.body.classList.toggle("dark-mode", dark);
        if (typeof window.applyDarkMode === "function") { try { window.applyDarkMode(); } catch (_) {} }
        const toggle = document.getElementById("darkModeToggle"); if (toggle) toggle.checked = dark;
    }
    function getDarkMode() { return !!getSettings().darkMode; }
    function setSessionTimeout(enabled) {
        const s = getSettings(); s.sessionTimeout = !!enabled; saveSettings(s);
        const t = document.getElementById("sessionToggle"); if (t) t.checked = !!enabled;
        if (enabled) {
            if (typeof window.initAutoLogout === "function") { try { window.initAutoLogout(); } catch (_) {} }
            if (typeof window.resetInactivityTimer === "function") { try { window.resetInactivityTimer(); } catch (_) {} }
        } else {
            try { clearTimeout(window.inactivityTimer); clearTimeout(window.warningTimer); clearInterval(window.countdownInterval); } catch (_) {}
            try { clearTimeout(inactivityTimer); clearTimeout(warningTimer); clearInterval(countdownInterval); } catch (_) {}
        }
    }
    function clickFirst(selectors) {
        for (const sel of selectors) { const el = document.querySelector(sel); if (el) { el.click(); return true; } }
        return false;
    }
    function getTasks() {
        if (typeof window.getVoiceOCTasks === "function") {
            const r = window.getVoiceOCTasks();
            return Array.isArray(r) ? r : [];
        }
        return [];
    }

    // ---------- FAST-PATH ----------
    async function runFastPath(rawText) {
        const text = correctSpeech(rawText);
        const n = normalize(text);

        // 1. DARK MODE
        if (/\bdark mode\b|\bdark theme\b/.test(n)) {
            const wantOff = /\b(off|disable|turn off|stop|deactivate|remove)\b/.test(n);
            const wantOn = /\b(on|enable|turn on|activate|start)\b/.test(n);
            if (wantOff) { applyDarkModeToPage(false); respond("Dark mode is now off."); return true; }
            if (wantOn) { applyDarkModeToPage(true); respond("Dark mode is now on."); return true; }
            applyDarkModeToPage(!getDarkMode());
            respond(getDarkMode() ? "Dark mode is now on." : "Dark mode is now off.");
            return true;
        }
        if (/\blight mode\b|\blight theme\b/.test(n)) { applyDarkModeToPage(false); respond("Light mode is now on."); return true; }

        // 2. SESSION TIMEOUT
        if (/session timeout|\bauto logout\b|\binactivity\b/.test(n)) {
            const wantOff = /\b(off|disable|turn off|stop|deactivate)\b/.test(n);
            const wantOn = /\b(on|enable|turn on|activate|start)\b/.test(n);
            if (wantOff) { setSessionTimeout(false); respond("Session timeout is now disabled."); return true; }
            if (wantOn) { setSessionTimeout(true); respond("Session timeout is now enabled."); return true; }
            setSessionTimeout(!getSettings().sessionTimeout);
            respond(getSettings().sessionTimeout ? "Session timeout enabled." : "Session timeout disabled.");
            return true;
        }

        // 3. VIEW SWITCH
        if (/\b(table|meter|chart|graph)\s*view\b|\bswitch to\s+(table|meter|chart|graph)\b/.test(n)) {
            let view = "table";
            if (/meter/.test(n)) view = "meter";
            else if (/chart|graph/.test(n)) view = "chart";
            if (typeof window.switchView === "function") { window.switchView(view); respond("Switched to " + view + " view."); return true; }
        }

        // 4. FILTER
        if (/\b(filter|show)\b/.test(n) && /\b(dashboard|whatsapp|monitor|task)\b/.test(n)) {
            const filters = { "up": "UP", "down": "DOWN", "all": "all", "active": "ACTIVE", "no activity": "NO_ACTIVITY", "error": "ERROR", "pending": "pending", "completed": "completed" };
            for (const key in filters) {
                if (new RegExp("\\b" + key + "\\b").test(n)) {
                    if (typeof window.filterByStatus === "function") {
                        window.filterByStatus(filters[key]);
                        respond("Filtered by " + key + ".");
                        return true;
                    }
                }
            }
        }

        // 5. CHECK ALL
        if (/\bcheck all\b/.test(n)) {
            if (typeof window.checkAllDashboards === "function") { window.checkAllDashboards(); respond("Checking all dashboards."); return true; }
            if (typeof window.checkAllClients === "function") { window.checkAllClients(); respond("Checking all WhatsApp bots."); return true; }
        }

        // 6. REFRESH
        if (/\b(refresh|reload|update data|reload page)\b/.test(n)) {
            if (typeof window.refreshData === "function") { window.refreshData(); respond("Refreshing data."); return true; }
            respond("Reloading page."); window.location.reload(); return true;
        }

        // 7. SCROLL
        if (/\bscroll\b/.test(n)) {
            if (/bottom|down/.test(n)) { window.scrollTo({ top: document.body.scrollHeight, behavior: "smooth" }); respond("Scrolled to bottom."); return true; }
            if (/top|up/.test(n)) { window.scrollTo({ top: 0, behavior: "smooth" }); respond("Scrolled to top."); return true; }
        }

        // 8. CLOSE MODAL
        if (/\b(close|hide)\b/.test(n) && /\b(modal|popup|dialog|window)\b/.test(n)) {
            const ok = clickFirst([".modal.show .btn-close", ".modal.show .btn-secondary", ".modal.show [data-bs-dismiss='modal']", ".modal .btn-close"]);
            respond(ok ? "Modal closed." : "No open modal found."); return true;
        }

        // 9. OPEN ADD MODAL
        if (/\b(add|new)\b/.test(n) && /\b(dashboard|client|doc|json|bot|hospital|bug|journey)\b/.test(n)) {
            const ok = clickFirst(["#btnAddDashboard", "#btnAddClient", "#btnAddSheet", "#btnAddDoc"]);
            if (ok) { respond("Add modal opened."); return true; }
        }

        // 10. NAVIGATION
        const navWords = ["open","go to","navigate to","show me","show","take me to","switch to","visit","launch","go"];
        let matched = false;
        let target = " " + n + " ";
        navWords.forEach(w => {
            const re = new RegExp("(^|\\s)" + w.replace(/\s+/g,"\\s+") + "(\\s|$)", "i");
            if (re.test(target)) { matched = true; target = target.replace(re, " "); }
        });
        if (matched) {
            target = target.replace(/\b(please|for me|the|page|module|section|please open|open for me)\b/g, " ").replace(/\s+/g," ").trim();
            for (const name of Object.keys(ROUTES)) {
                if (normalize(target).includes(normalize(name)) || normalize(name).includes(normalize(target))) {
                    respond("Opening " + name + ".");
                    setTimeout(() => { window.location.href = ROUTES[name]; }, 400);
                    return true;
                }
            }
        }

        // 11. DIRECT SUMMARIES
        if (/\b(how many|how much|total|count|number of|list)\b/.test(n)) {
            if (/\bclients?\b/.test(n)) { await clientsSummary(); return true; }
            if (/\bdashboards?\b/.test(n)) { await dashSummary(); return true; }
            if (/\bwhatsapp\b/.test(n)) { await whatsappSummary(); return true; }
            if (/\btasks?\b/.test(n)) { await tasksSummary(); return true; }
            if (/\bbug\b|\bbugs\b|\bbug sheets?\b/.test(n)) { await bugsSummary(); return true; }
            if (/\bapi docs?\b|\bapi documentation\b/.test(n)) { await apiDocsSummary(); return true; }
            if (/\bjourney maps?\b/.test(n)) { await journeySummary(); return true; }
            if (/\bjson sheets?\b/.test(n)) { await jsonSheetsSummary(); return true; }
            if (/\bhospitals?\b/.test(n)) { await hospitalsSummary(); return true; }
            if (/\bresponses?\b/.test(n)) { await responseHistorySummary(); return true; }
        }
        if (/\b(project status|project health|full status|overall status)\b/.test(n)) { await fullProjectStatus(); return true; }
        if (/\bpending tasks?\b/.test(n)) { await tasksSummary(); return true; }
        if (/\bcompleted tasks?\b/.test(n)) { await tasksSummary(); return true; }

        return false;
    }

    // ---------- DATA FUNCTIONS ----------
    async function clientsSummary() {
        try {
            const clients = await apiGet("/api/clients");
            const active = clients.filter(c => normalize(c.status) === "active").length;
            respond("There are " + clients.length + " clients in total. " + active + " active and " + (clients.length - active) + " inactive.");
        } catch (e) { respond("Could not fetch clients: " + e.message); }
    }
    async function dashSummary() {
        try {
            const s = await apiGet("/api/dashboard-monitor/stats");
            respond("Dashboards: " + (s.total || 0) + " total, " + (s.up || 0) + " up, " + (s.down || 0) + " down.");
        } catch (e) { respond("Could not fetch dashboards: " + e.message); }
    }
    async function whatsappSummary() {
        try {
            const c = await apiGet("/api/whatsapp-monitor/clients");
            const active = c.filter(x => x.active === true || x.active === "true" || normalize(x.active) === "active").length;
            respond("WhatsApp bots: " + c.length + " clients, " + active + " active.");
        } catch (e) { respond("Could not fetch WhatsApp bots: " + e.message); }
    }
    async function tasksSummary() {
        const tasks = getTasks();
        if (!tasks.length) {
            try {
                const list = await apiGet("/api/tasks");
                if (!list.length) { respond("No tasks found."); return; }
                const completed = list.filter(t => normalize(t.uatStatus)==="completed" && normalize(t.prodStatus)==="completed").length;
                const progress = list.filter(t => normalize(t.uatStatus)==="in progress" || normalize(t.prodStatus)==="in progress").length;
                const pending = list.filter(t => normalize(t.uatStatus)==="pending" || normalize(t.prodStatus)==="pending" || !t.uatStatus || !t.prodStatus).length;
                respond("Total " + list.length + " tasks. " + completed + " completed, " + progress + " in progress, " + pending + " pending.");
            } catch (e) { respond("Could not fetch tasks: " + e.message); }
            return;
        }
        const completed = tasks.filter(t => normalize(t.uatStatus)==="completed" && normalize(t.prodStatus)==="completed").length;
        const progress = tasks.filter(t => normalize(t.uatStatus)==="in progress" || normalize(t.prodStatus)==="in progress").length;
        const pending = tasks.filter(t => normalize(t.uatStatus)==="pending" || normalize(t.prodStatus)==="pending" || !t.uatStatus || !t.prodStatus).length;
        respond("Total " + tasks.length + " tasks. " + completed + " completed, " + progress + " in progress, " + pending + " pending.");
    }
    async function bugsSummary() {
        try { const s = await apiGet("/api/bugsheets"); respond("There are " + s.length + " bug sheets."); }
        catch (e) { respond("Could not fetch bug sheets: " + e.message); }
    }
    async function apiDocsSummary() {
        try {
            const s = await apiGet("/api/api-docs/stats");
            respond("API docs: " + (s.totalDocs || 0) + " total across " + ((s.templateTypes && s.templateTypes.length) || 0) + " template types.");
        } catch (e) { respond("Could not fetch API docs: " + e.message); }
    }
    async function journeySummary() {
        try {
            const s = await apiGet("/api/journey-maps/stats");
            respond("Journey maps: " + (s.totalJourneys || 0) + " total, " + (s.completed || 0) + " completed, " + (s.inProgress || 0) + " in progress, avg progress " + (s.averageProgress || 0) + "%.");
        } catch (e) { respond("Could not fetch journey maps: " + e.message); }
    }
    async function jsonSheetsSummary() {
        try { const s = await apiGet("/api/json-sheets"); respond("There are " + s.length + " JSON sheets."); }
        catch (e) { respond("Could not fetch JSON sheets: " + e.message); }
    }
    async function hospitalsSummary() {
        try { const l = await apiGet("/api/hospitals"); respond("There are " + l.length + " hospitals registered."); }
        catch (e) { respond("Could not fetch hospitals: " + e.message); }
    }
    async function responseHistorySummary() {
        try { const l = await apiGet("/api/response-sheet/history"); respond("There are " + l.length + " response sheet history records."); }
        catch (e) { respond("Could not fetch response history: " + e.message); }
    }
    async function fullProjectStatus() {
        try {
            const [clients, dmStats, wb, tasks] = await Promise.all([
                apiGet("/api/clients").catch(() => []),
                apiGet("/api/dashboard-monitor/stats").catch(() => ({})),
                apiGet("/api/whatsapp-monitor/clients").catch(() => []),
                Promise.resolve(getTasks())
            ]);
            const wbActive = wb.filter(x => x.active === true || x.active === "true" || normalize(x.active) === "active").length;
            respond("Project status: " + clients.length + " clients, " + (dmStats.total || 0) + " dashboards (" + (dmStats.down || 0) + " down), " + wb.length + " WhatsApp bots (" + wbActive + " active), " + tasks.length + " tasks loaded.");
        } catch (e) { respond("Could not fetch project status: " + e.message); }
    }

    // ---------- OLLAMA TOOLS (full data set) ----------
    const SHREE_TOOLS = [
        { type: "function", function: { name: "open_settings_page", description: "Open Settings." } },
        { type: "function", function: { name: "open_dashboard_page", description: "Open Dashboard." } },
        { type: "function", function: { name: "open_tasks_page", description: "Open Tasks." } },
        { type: "function", function: { name: "open_clients_page", description: "Open Clients." } },
        { type: "function", function: { name: "open_dashboard_monitor_page", description: "Open Dashboard Monitor." } },
        { type: "function", function: { name: "open_whatsapp_monitor_page", description: "Open WhatsApp Monitor." } },
        { type: "function", function: { name: "open_bug_tracker_page", description: "Open Bug Tracker." } },
        { type: "function", function: { name: "open_json_sheets_page", description: "Open JSON Sheets." } },
        { type: "function", function: { name: "open_response_sheet_page", description: "Open Response Sheet." } },
        { type: "function", function: { name: "open_journey_map_page", description: "Open Journey Map." } },
        { type: "function", function: { name: "open_api_doc_page", description: "Open API Docs." } },
        { type: "function", function: { name: "open_reports_page", description: "Open Reports." } },
        { type: "function", function: { name: "open_json_diff_page", description: "Open JSON Diff." } },

        { type: "function", function: { name: "task_summary", description: "Summarize loaded task records." } },
        { type: "function", function: { name: "clients_summary", description: "Get total clients and status." } },
        { type: "function", function: { name: "search_client", description: "Search clients by name.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"] } } },
        { type: "function", function: { name: "dashboard_monitor_summary", description: "Get dashboard monitor stats (total/up/down)." } },
        { type: "function", function: { name: "dashboard_monitor_by_status", description: "List dashboards by status (UP/DOWN).", parameters: { type: "object", properties: { status: { type: "string" } }, required: ["status"] } } },
        { type: "function", function: { name: "search_dashboard_monitor", description: "Search dashboard monitor by keyword.", parameters: { type: "object", properties: { keyword: { type: "string" } }, required: ["keyword"] } } },
        { type: "function", function: { name: "check_all_dashboards", description: "Trigger check-all for dashboards." } },
        { type: "function", function: { name: "whatsapp_monitor_summary", description: "Get WhatsApp bot summary." } },
        { type: "function", function: { name: "search_whatsapp_monitor", description: "Search WhatsApp bot.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"] } } },
        { type: "function", function: { name: "check_all_whatsapp_bots", description: "Trigger check-all for WhatsApp bots." } },
        { type: "function", function: { name: "bugsheets_summary", description: "Get total bug sheets." } },
        { type: "function", function: { name: "bugsheets_by_hospital", description: "Get bug sheets for hospital.", parameters: { type: "object", properties: { hospitalName: { type: "string" } }, required: ["hospitalName"] } } },
        { type: "function", function: { name: "api_docs_summary", description: "Get API docs total." } },
        { type: "function", function: { name: "search_api_docs", description: "Search API docs by hospital.", parameters: { type: "object", properties: { hospitalName: { type: "string" } }, required: ["hospitalName"] } } },
        { type: "function", function: { name: "journey_maps_summary", description: "Get journey maps stats." } },
        { type: "function", function: { name: "search_journey_maps", description: "Search journey maps.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"] } } },
        { type: "function", function: { name: "json_sheets_summary", description: "Get total JSON sheets." } },
        { type: "function", function: { name: "search_json_sheets", description: "Search JSON sheets.", parameters: { type: "object", properties: { module: { type: "string" } }, required: ["module"] } } },
        { type: "function", function: { name: "response_sheet_history", description: "Get response sheet history count." } },
        { type: "function", function: { name: "hospitals_summary", description: "Get total hospitals." } },
        { type: "function", function: { name: "search_hospital", description: "Search hospital by name.", parameters: { type: "object", properties: { name: { type: "string" } }, required: ["name"] } } },
        { type: "function", function: { name: "full_project_status", description: "Combined project health report." } },
        { type: "function", function: { name: "set_dark_mode", description: "Enable or disable dark mode.", parameters: { type: "object", properties: { enabled: { type: "boolean" } }, required: ["enabled"] } } },
        { type: "function", function: { name: "set_session_timeout", description: "Enable or disable session timeout.", parameters: { type: "object", properties: { enabled: { type: "boolean" } }, required: ["enabled"] } } },
        { type: "function", function: { name: "switch_view", description: "Switch to table/meter/chart view.", parameters: { type: "object", properties: { view: { type: "string", enum: ["table", "meter", "chart"] } }, required: ["view"] } } },
        { type: "function", function: { name: "filter_status", description: "Filter monitor by status.", parameters: { type: "object", properties: { status: { type: "string" } }, required: ["status"] } } },
        { type: "function", function: { name: "check_all", description: "Click Check All on monitor page." } },
        { type: "function", function: { name: "refresh_page", description: "Refresh current page data." } }
    ];

    const SHREE_SYSTEM_PROMPT =
        "You are Shree, a voice assistant in the VoiceOC web app. " +
        "You have tools to fetch real data from the backend. " +
        "When the user asks about project data, ALWAYS call the matching tool. Never invent data. " +
        "For general questions, answer in 1–2 short sentences.";

    async function askOllama(userText) {
        const body = {
            model: OLLAMA_MODEL,
            messages: [{ role: "system", content: SHREE_SYSTEM_PROMPT }, { role: "user", content: userText }],
            tools: SHREE_TOOLS,
            stream: false,
            options: { temperature: 0.2, num_ctx: 4096 }
        };
        const controller = new AbortController();
        const timeout = setTimeout(() => controller.abort(), 30000);
        try {
            let res;
            try {
                res = await fetch(AI_PROXY_URL, {
                    method: "POST", headers: { "Content-Type": "application/json" },
                    body: JSON.stringify(body), signal: controller.signal
                });
                if (!res.ok) throw new Error("Proxy " + res.status);
            } catch (_) {
                res = await fetch(OLLAMA_DIRECT_URL, {
                    method: "POST", headers: { "Content-Type": "application/json" },
                    body: JSON.stringify(body), signal: controller.signal
                });
            }
            clearTimeout(timeout);
            if (!res.ok) throw new Error("Ollama " + res.status);
            const data = await res.json();
            return data.choices?.[0]?.message || null;
        } catch (err) { clearTimeout(timeout); throw err; }
    }

    async function executeTool(name, args) {
        try {
            switch (name) {
                case "open_settings_page": respond("Opening Settings."); window.location.href = "settings.html"; return;
                case "open_dashboard_page": respond("Opening Dashboard."); window.location.href = "dashboard.html"; return;
                case "open_tasks_page": respond("Opening Tasks."); window.location.href = "tasks.html"; return;
                case "open_clients_page": respond("Opening Clients Detail."); window.location.href = "clientdetails.html"; return;
                case "open_dashboard_monitor_page": respond("Opening Dashboard Monitor."); window.location.href = "dashboard-monitor.html"; return;
                case "open_whatsapp_monitor_page": respond("Opening WhatsApp Bot Monitor."); window.location.href = "whatsapp-bot-monitor.html"; return;
                case "open_bug_tracker_page": respond("Opening Bug Tracker."); window.location.href = "bugtracker.html"; return;
                case "open_json_sheets_page": respond("Opening JSON Sheets."); window.location.href = "json-sheet.html"; return;
                case "open_response_sheet_page": respond("Opening Response Sheet."); window.location.href = "response-sheet.html"; return;
                case "open_journey_map_page": respond("Opening Journey Map."); window.location.href = "journey-map.html"; return;
                case "open_api_doc_page": respond("Opening API Docs."); window.location.href = "api-doc.html"; return;
                case "open_reports_page": respond("Opening Reports."); window.location.href = "reports.html"; return;
                case "open_json_diff_page": respond("Opening JSON Diff."); window.location.href = "json-diff.html"; return;

                case "task_summary": await tasksSummary(); return;
                case "clients_summary": await clientsSummary(); return;
                case "search_client": {
                    const q = normalize(args.name || "");
                    const clients = await apiGet("/api/clients");
                    const matches = clients.filter(c => normalize(c.clientName).includes(q) || normalize(c.dashboardUrl).includes(q));
                    if (!matches.length) respond("No client matching " + args.name + ".");
                    else { const c = matches[0]; respond("Found " + c.clientName + ". Status " + (c.status || "unknown") + ", dashboard URL " + (c.dashboardUrl || "not set") + "."); }
                    return;
                }
                case "dashboard_monitor_summary": await dashSummary(); return;
                case "dashboard_monitor_by_status": {
                    const status = (args.status || "DOWN").toUpperCase();
                    const list = await apiGet("/api/dashboard-monitor/status/" + encodeURIComponent(status));
                    if (!list.length) respond("No dashboards are " + status + ".");
                    else respond(list.length + " dashboards " + status + ": " + list.slice(0,5).map(d=>d.clientName).join(", ") + (list.length>5?",...":"."));
                    return;
                }
                case "search_dashboard_monitor": {
                    const list = await apiGet("/api/dashboard-monitor/search?keyword=" + encodeURIComponent(args.keyword || ""));
                    if (!list.length) respond("No dashboard records for " + args.keyword + ".");
                    else { const d = list[0]; respond(d.clientName + " is " + (d.status || "unknown") + ", code " + (d.statusCode || "none") + ", uptime " + (d.uptimePercentage || 0) + "%."); }
                    return;
                }
                case "check_all_dashboards": await apiPost("/api/dashboard-monitor/check-all"); respond("Checking all dashboards."); return;
                case "whatsapp_monitor_summary": await whatsappSummary(); return;
                case "search_whatsapp_monitor": {
                    const q = normalize(args.name || "");
                    const clients = await apiGet("/api/whatsapp-monitor/clients");
                    const matches = clients.filter(c => normalize(c.clientName).includes(q));
                    if (!matches.length) respond("No WhatsApp bot matching " + args.name + ".");
                    else { const c = matches[0]; respond(c.clientName + " status " + (c.status || "unknown") + ", response " + (c.responseTime || 0) + " ms."); }
                    return;
                }
                case "check_all_whatsapp_bots": await apiPost("/api/whatsapp-monitor/check-all"); respond("Checking all WhatsApp bots."); return;
                case "bugsheets_summary": await bugsSummary(); return;
                case "bugsheets_by_hospital": {
                    const list = await apiGet("/api/bugsheets/hospital/" + encodeURIComponent(args.hospitalName || ""));
                    if (!list.length) respond("No bug sheets for " + args.hospitalName + ".");
                    else respond(list.length + " bug sheets for " + args.hospitalName + ".");
                    return;
                }
                case "api_docs_summary": await apiDocsSummary(); return;
                case "search_api_docs": {
                    const list = await apiGet("/api/api-docs/search/hospital?hospitalName=" + encodeURIComponent(args.hospitalName || ""));
                    if (!list.length) respond("No API docs for " + args.hospitalName + ".");
                    else respond(list.length + " API docs for " + args.hospitalName + ".");
                    return;
                }
                case "journey_maps_summary": await journeySummary(); return;
                case "search_journey_maps": {
                    const list = await apiGet("/api/journey-maps/search?name=" + encodeURIComponent(args.name || ""));
                    if (!list.length) respond("No journey maps for " + args.name + ".");
                    else { const j = list[0]; respond(j.name + " is " + (j.status || "unknown") + " with " + (j.progress || 0) + "%."); }
                    return;
                }
                case "json_sheets_summary": await jsonSheetsSummary(); return;
                case "search_json_sheets": {
                    const list = await apiGet("/api/json-sheets/search?module=" + encodeURIComponent(args.module || ""));
                    if (!list.length) respond("No JSON sheets for module " + args.module + ".");
                    else respond(list.length + " JSON sheets for module " + args.module + ".");
                    return;
                }
                case "response_sheet_history": await responseHistorySummary(); return;
                case "hospitals_summary": await hospitalsSummary(); return;
                case "search_hospital": {
                    try { const h = await apiGet("/api/hospitals/search?name=" + encodeURIComponent(args.name || "")); respond("Found hospital " + (h.name || args.name) + "."); }
                    catch (_) { respond("No hospital named " + args.name + "."); }
                    return;
                }
                case "full_project_status": await fullProjectStatus(); return;
                case "set_dark_mode": applyDarkModeToPage(!!args.enabled); respond(args.enabled ? "Dark mode on." : "Dark mode off."); return;
                case "set_session_timeout": setSessionTimeout(!!args.enabled); respond(args.enabled ? "Session timeout on." : "Session timeout off."); return;
                case "switch_view": if (typeof window.switchView === "function") { window.switchView(normalize(args.view||"table")); respond("Switched to " + args.view + " view."); } else respond("View switcher not here."); return;
                case "filter_status": if (typeof window.filterByStatus === "function") { window.filterByStatus(args.status||"all"); respond("Filtered by " + args.status + "."); } else respond("Filter not here."); return;
                case "check_all": if (typeof window.checkAllDashboards === "function") { window.checkAllDashboards(); respond("Checking all dashboards."); } else if (typeof window.checkAllClients === "function") { window.checkAllClients(); respond("Checking all WhatsApp bots."); } else respond("Check All not here."); return;
                case "refresh_page": if (typeof window.refreshData === "function") { window.refreshData(); respond("Refreshing."); } else window.location.reload(); return;
                default: respond("I recognized the request but that tool is not implemented.");
            }
        } catch (err) {
            console.error("Tool error:", name, err);
            respond("Could not complete: " + err.message);
        }
    }

    async function handleWithOllama(rawText) {
        if (state.ollamaBusy) return true;
        state.ollamaBusy = true;
        setStatus("Shree is thinking...", "active");
        try {
            const message = await askOllama(rawText);
            state.ollamaBusy = false;
            if (!message) return false;
            if (message.tool_calls && message.tool_calls.length) {
                const call = message.tool_calls[0];
                const name = call.function.name;
                let args = {};
                try { args = JSON.parse(call.function.arguments || "{}"); } catch (_) {}
                console.log("Shree LLM tool call:", name, args);
                await executeTool(name, args);
                return true;
            }
            if (message.content && message.content.trim()) {
                respond(message.content.trim());
                return true;
            }
            return false;
        } catch (err) {
            state.ollamaBusy = false;
            console.warn("Ollama fallback:", err.message);
            return false;
        }
    }

    // ---------- MAIN ----------
    async function processCommand(rawText) {
        const original = String(rawText || "").trim();
        if (!original) return;
        addMessage("user", original);
        state.lastCommand = original;

        if (await runFastPath(original)) return;

        const handled = await handleWithOllama(original);
        if (handled) return;

        respond("I am not fully sure. Try: 'how many clients', 'pending tasks', 'open settings', 'turn on dark mode', or ask a general question.");
    }

    function sendTyped() {
        const input = $("shreeInput");
        const value = input.value.trim();
        if (!value) return;
        input.value = "";
        processCommand(value);
    }

    function initialize() {
        buildInterface();
        console.log("Shree v16.0 loaded - Persistent chat across pages + auto-open panel");
        setStatus("Hold 🎙 or Spacebar to talk.", "active");

        // Auto-resume Hands-Free if it was enabled on the previous page
        if (wasHandsFree() || wasEnabledPreviously()) {
            enableAssistant();
        }
    }

    if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initialize);
    else initialize();

    window.Shree = { enable: enableAssistant, disable: disableAssistant, execute: processCommand, similarity, fuzzyContains };
})();