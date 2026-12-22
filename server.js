const express = require("express");
const { exec, spawn } = require("child_process");
const { runBefore } = require("./before");
const { runAfter } = require("./after");
const { BASE_DIR } = require("./common");

const app = express();
app.use(express.json());

// ─────────────────────────────────────────────────────────────────────────────
// حالة التشغيل (بتتقرأ من الواجهة كل ثانية ونص)
// ─────────────────────────────────────────────────────────────────────────────
const freshState = () => ({
    running: false,
    type: null,
    total: 0,
    processed: 0,
    current: "",
    counts: { ok: 0, dup: 0, fail: 0, skip: 0 },
    logs: [],
    error: null,
    finished: false,
    cancelRequested: false,
});
let state = freshState();

const ctx = {
    log(msg) {
        state.logs.push(msg);
        if (state.logs.length > 40) state.logs.shift();
    },
    update(patch) { Object.assign(state, patch); },
    isCancelled: () => state.cancelRequested,
};

// ─────────────────────────────────────────────────────────────────────────────
// الواجهة
// ─────────────────────────────────────────────────────────────────────────────
const htmlContent = `
<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
    <meta charset="UTF-8">
    <title>برنامج التسجيل (10 - 14 سنة)</title>
    <style>
        body { font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; background: #f4f7f6; display: flex; justify-content: center; align-items: center; min-height: 100vh; margin: 0; }
        .container { background: white; padding: 30px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.1); width: 480px; text-align: center; margin: 20px 0; }
        h2 { color: #333; margin-bottom: 5px; }
        p { color: #666; margin-bottom: 20px; font-size: 14px; }
        .section { background: #f9f9f9; padding: 15px; border-radius: 8px; margin-bottom: 15px; border: 1px solid #eee; }
        input { width: 90%; padding: 10px; margin: 10px 0; border: 1px solid #ccc; border-radius: 5px; font-size: 14px; }
        button { border: none; padding: 12px; border-radius: 5px; cursor: pointer; font-size: 16px; width: 100%; font-weight: bold; color: white; transition: 0.3s; }
        button:disabled { background: #bbb !important; cursor: not-allowed; }
        .btn-before { background: #28a745; } .btn-before:hover { background: #218838; }
        .btn-after { background: #007bff; } .btn-after:hover { background: #0069d9; }
        .btn-stop { background: #dc3545; margin-top: 10px; } .btn-stop:hover { background: #c82333; }
        .btn-folder { background: #6c757d; margin-top: 10px; font-size: 14px; } .btn-folder:hover { background: #5a6268; }
        #status { margin-top: 15px; font-weight: bold; font-size: 15px; }
        #progressBox { display: none; margin-top: 15px; text-align: right; }
        .bar { background: #e9ecef; border-radius: 6px; height: 16px; overflow: hidden; }
        .bar > div { background: #28a745; height: 100%; width: 0%; transition: width .4s; }
        #counts { font-size: 13px; color: #444; margin: 8px 0; }
        #logs { background: #1e1e1e; color: #ddd; font-family: Consolas, monospace; font-size: 12px; text-align: right; padding: 8px; border-radius: 6px; height: 140px; overflow-y: auto; white-space: pre-wrap; direction: rtl; }
    </style>
</head>
<body>
    <div class="container">
        <h2>🤖 الروبوت الآلي للتسجيل</h2>
        <p style="color: #ff6b6b; font-weight: bold;">(نسخة مرحلة 10 - 14 سنة)</p>
        <p>يرجى التأكد من وجود ملف data.xlsx بجوار البرنامج</p>

        <div class="section">
            <label style="font-weight: bold;">📝 التقييم القبلي (الاستمارة الأولى)</label>
            <input type="text" id="beforeLink" placeholder="ضع رابط التقييم القبلي هنا...">
            <button class="btn-before" id="btnBefore" onclick="startApp('before')">بدء التقييم القبلي</button>
        </div>

        <div class="section">
            <label style="font-weight: bold;">🎓 التقييم البعدي (الاستمارة الثانية)</label>
            <input type="text" id="afterLink" placeholder="ضع رابط التقييم البعدي هنا...">
            <button class="btn-after" id="btnAfter" onclick="startApp('after')">بدء التقييم البعدي</button>
        </div>

        <div id="status"></div>

        <div id="progressBox">
            <div class="bar"><div id="barFill"></div></div>
            <div id="counts"></div>
            <div id="logs"></div>
            <button class="btn-stop" id="btnStop" onclick="stopRun()">⏹ إيقاف بعد الطالب الحالي</button>
        </div>
        <button class="btn-folder" onclick="fetch('/open-folder', {method:'POST'})">📂 فتح مجلد النتائج</button>
    </div>

    <script>
        const $ = (id) => document.getElementById(id);
        let poller = null;

        function setButtons(running) {
            $('btnBefore').disabled = running;
            $('btnAfter').disabled = running;
        }

        async function startApp(type) {
            const link = (type === 'before' ? $('beforeLink') : $('afterLink')).value.trim();
            const statusDiv = $('status');

            if (!link) {
                statusDiv.innerHTML = "❌ يرجى وضع الرابط أولاً في الخانة المحددة!";
                statusDiv.style.color = "red";
                return;
            }
            try {
                const res = await fetch('/run', {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json' },
                    body: JSON.stringify({ type, link })
                });
                const result = await res.json();
                if (!result.success) {
                    statusDiv.innerHTML = "❌ " + (result.error || "تعذّر البدء");
                    statusDiv.style.color = "red";
                    return;
                }
                startPolling();
            } catch (e) {
                statusDiv.innerHTML = "❌ حدث خطأ في الاتصال بالبرنامج.";
                statusDiv.style.color = "red";
            }
        }

        async function stopRun() {
            $('btnStop').disabled = true;
            await fetch('/stop', { method: 'POST' });
        }

        function startPolling() {
            if (poller) return;
            poller = setInterval(refresh, 1200);
            refresh();
        }

        async function refresh() {
            try {
                const s = await (await fetch('/status')).json();
                const statusDiv = $('status');
                setButtons(s.running);
                $('progressBox').style.display = (s.running || s.finished || s.error) ? 'block' : 'none';
                $('btnStop').style.display = s.running ? 'block' : 'none';
                $('btnStop').disabled = s.cancelRequested;

                const pct = s.total ? Math.round((s.processed / s.total) * 100) : 0;
                $('barFill').style.width = pct + '%';
                $('counts').innerHTML =
                    'تم: <b>' + s.counts.ok + '</b> | قبل كده: <b>' + s.counts.dup + '</b> | فشل: <b>' + s.counts.fail +
                    '</b> | متخطّى: <b>' + s.counts.skip + '</b> — (' + s.processed + '/' + s.total + ')';
                const logs = $('logs');
                logs.textContent = s.logs.join('\\n');
                logs.scrollTop = logs.scrollHeight;

                if (s.running) {
                    statusDiv.innerHTML = "⏳ شغّال" + (s.current ? " — " + s.current : "") + "... لا تقفل الشاشة السوداء ولا المتصفح الآلي.";
                    statusDiv.style.color = "orange";
                } else if (s.error) {
                    statusDiv.innerHTML = "❌ " + s.error;
                    statusDiv.style.color = "red";
                    stopPolling();
                } else if (s.finished) {
                    statusDiv.innerHTML = s.cancelRequested ? "⏹ اتوقف. راجع ملفات الإكسيل." : "✅ اكتملت العملية! راجع ملفات results و الإكسيل.";
                    statusDiv.style.color = s.counts.fail ? "#d68000" : "green";
                    stopPolling();
                }
            } catch (e) { /* البرنامج اتقفل أو فيه مشكلة اتصال مؤقتة */ }
        }

        function stopPolling() { clearInterval(poller); poller = null; }

        // لو الصفحة اتعمل لها refresh أثناء التشغيل
        refresh().then(() => fetch('/status').then(r => r.json()).then(s => { if (s.running) startPolling(); }));
    </script>
</body>
</html>
`;

app.get("/", (req, res) => res.send(htmlContent));
app.get("/status", (req, res) => res.json(state));

app.post("/run", (req, res) => {
    const { type, link } = req.body || {};

    if (state.running) {
        return res.status(409).json({ success: false, error: "فيه تشغيل شغّال دلوقتي. استنى يخلص أو اضغط إيقاف." });
    }
    if (type !== "before" && type !== "after") {
        return res.status(400).json({ success: false, error: "نوع التشغيل غير معروف." });
    }
    let url;
    try {
        url = new URL(String(link).trim());
        if (!/^https?:$/.test(url.protocol)) throw new Error();
    } catch (_) {
        return res.status(400).json({ success: false, error: "الرابط مش صحيح. انسخه كامل من المتصفح (يبدأ بـ https://)." });
    }

    state = freshState();
    state.running = true;
    state.type = type;

    // التشغيل في الخلفية — الرد بيرجع فورًا والواجهة بتتابع من /status
    const job = type === "before" ? runBefore(url.href, ctx) : runAfter(url.href, ctx);
    job
        .catch((error) => {
            console.error("Critical Error:", error);
            state.error = error.message;
        })
        .finally(() => {
            state.running = false;
            state.finished = true;
            state.current = "";
        });

    res.json({ success: true });
});

app.post("/stop", (req, res) => {
    if (state.running) state.cancelRequested = true;
    res.json({ success: true });
});

app.post("/open-folder", (req, res) => {
    const opener = process.platform === "win32" ? "explorer.exe" : process.platform === "darwin" ? "open" : "xdg-open";
    try {
        spawn(opener, [BASE_DIR], { detached: true, stdio: "ignore" }).on("error", () => {}).unref();
    } catch (_) {}
    res.json({ success: true });
});

// ─────────────────────────────────────────────────────────────────────────────
// تشغيل السيرفر (على الجهاز ده بس — مش على الشبكة)
// ─────────────────────────────────────────────────────────────────────────────
function openInBrowser(url) {
    const cmd = process.platform === "win32" ? `start "" "${url}"` : process.platform === "darwin" ? `open "${url}"` : `xdg-open "${url}"`;
    exec(cmd, () => {});
}

function listen(port, attemptsLeft = 10) {
    const server = app.listen(port, "127.0.0.1");
    server.once("listening", () => {
        const url = `http://localhost:${port}`;
        console.log(`البرنامج يعمل بنجاح على ${url} — جاري فتح الواجهة...`);
        console.log(`مكان ملفات الإكسيل: ${BASE_DIR}`);
        if (!process.env.NO_OPEN) openInBrowser(url);
    });
    server.once("error", (err) => {
        if (err.code === "EADDRINUSE" && attemptsLeft > 0) listen(port + 1, attemptsLeft - 1);
        else { console.error("تعذّر تشغيل السيرفر:", err.message); }
    });
}

// أي خطأ غير متوقع يتسجّل وبرنامج الواجهة يكمّل شغل (بدل ما الشاشة السودا تقفل فجأة)
process.on("uncaughtException", (e) => console.error("Unexpected error:", e));
process.on("unhandledRejection", (e) => console.error("Unhandled rejection:", e));

listen(Number(process.env.PORT) || 3000);
