// ─────────────────────────────────────────────────────────────────────────────
// common.js — أدوات مشتركة بين التقييم القبلي والبعدي
// ─────────────────────────────────────────────────────────────────────────────
const fs = require("fs");
const path = require("path");
const { execSync } = require("child_process");
const puppeteer = require("puppeteer-core");
const xlsx = require("xlsx");

// ملفات الإكسيل بتتحط/بتتقرأ من جنب الـ exe (أو من فولدر المشروع وقت التطوير)
const BASE_DIR = process.pkg ? path.dirname(process.execPath) : process.cwd();

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// كونتكست فاضي بيتستخدم لو الملف اتشغّل بدون السيرفر
function noopCtx() {
    return { log() {}, update() {}, isCancelled: () => false };
}

// ─────────────────────────────────────────────────────────────────────────────
// BROWSER DETECTION  (Chrome ← Edge ← مسار يدوي)
// ─────────────────────────────────────────────────────────────────────────────
function findBrowserPath() {
    // 1) مسار يدوي: متغير بيئة أو ملف browser_path.txt جنب البرنامج
    const manualFile = path.join(BASE_DIR, "browser_path.txt");
    if (process.env.BROWSER_PATH && fs.existsSync(process.env.BROWSER_PATH)) {
        return process.env.BROWSER_PATH;
    }
    if (fs.existsSync(manualFile)) {
        const p = fs.readFileSync(manualFile, "utf8").trim().replace(/^"|"$/g, "");
        if (p && fs.existsSync(p)) return p;
    }

    const env = process.env;
    const candidates = [];

    if (process.platform === "win32") {
        const pf = env["PROGRAMFILES"], pf86 = env["PROGRAMFILES(X86)"], local = env["LOCALAPPDATA"];
        for (const base of [pf, pf86, local]) {
            if (base) candidates.push(path.join(base, "Google", "Chrome", "Application", "chrome.exe"));
        }
        for (const base of [pf86, pf, local]) {
            if (base) candidates.push(path.join(base, "Microsoft", "Edge", "Application", "msedge.exe"));
        }
        // مسار كروم من الـ Registry (لو متسطب في مكان غير معتاد)
        for (const key of [
            "HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\chrome.exe",
            "HKCU\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\chrome.exe",
            "HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\msedge.exe",
        ]) {
            try {
                const out = execSync(`reg query "${key}" /ve`, { stdio: ["ignore", "pipe", "ignore"] }).toString();
                const m = out.match(/REG_SZ\s+(.+)/);
                if (m) candidates.push(m[1].trim());
            } catch (_) { /* المفتاح مش موجود */ }
        }
    } else if (process.platform === "darwin") {
        candidates.push(
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"
        );
    } else {
        candidates.push(
            "/usr/bin/google-chrome", "/usr/bin/google-chrome-stable",
            "/usr/bin/chromium", "/usr/bin/chromium-browser", "/usr/bin/microsoft-edge"
        );
    }

    return candidates.find((p) => p && fs.existsSync(p)) || null;
}

// Chrome الجديد بيحذّر من أي موقع HTTP ("الموقع لا يدعم اتصالًا آمنًا") وده بيظهر في الأوتوميشن كـ ERR_BLOCKED_BY_CLIENT
// فبنقفل ميزات الترقية/التحذير دي في المتصفح الآلي (لو اتغيّرت أسماؤها في إصدار جديد بيتجاهلها، وبنستنى موافقتك يدويًا)
const HTTPS_WARNING_FEATURES = [
    "HttpsUpgrades", "HttpsFirstBalancedMode", "HttpsFirstBalancedModeAutoEnable",
    "HttpsFirstModeV2ForEngagedSites", "HttpsFirstModeV2ForTypicallySecureUsers", "HttpsFirstModeIncognito",
];

async function launchBrowser() {
    const executablePath = findBrowserPath();
    if (!executablePath) {
        throw new Error(
            "مش لاقي Google Chrome ولا Microsoft Edge على الجهاز. " +
            "نزّل Chrome، أو اكتب مسار المتصفح في ملف browser_path.txt جنب البرنامج."
        );
    }
    console.log(`Using browser: ${executablePath}`);
    // HEADLESS / NO_SANDBOX للتجارب الداخلية فقط — في الاستخدام العادي المتصفح بيظهر
    return puppeteer.launch({
        executablePath,
        headless: process.env.HEADLESS === "1",
        args: [
            `--disable-features=${HTTPS_WARNING_FEATURES.join(",")}`,
            ...(process.env.NO_SANDBOX === "1" ? ["--no-sandbox", "--disable-gpu"] : []),
        ],
    });
}

// ─────────────────────────────────────────────────────────────────────────────
// PAGE HELPERS
// ─────────────────────────────────────────────────────────────────────────────
async function waitForReady(page, selector, timeout = 15000) {
    await page.waitForFunction(
        (sel) => {
            const el = document.querySelector(sel);
            if (!el) return false;
            if (el.disabled || el.classList.contains("aspNetDisabled")) return false;
            if (el.tagName === "SELECT") return true; // chosen بيخبّي الـ select الأصلي
            const style = window.getComputedStyle(el);
            return style.display !== "none" && style.visibility !== "hidden";
        },
        { timeout },
        selector
    );
}

// بيراقب بداية ونهاية أي postback (UpdatePanel) عشان نستناه بدل ما نخمّن بالوقت
async function installPostbackTracker(page) {
    await page.evaluate(() => {
        if (window.__pb) return;
        try {
            const prm = window.Sys?.WebForms?.PageRequestManager?.getInstance?.();
            // مفيش مراقبة ← الكود بيرجع لانتظار بسيط بالوقت
            if (!prm || typeof prm.add_beginRequest !== "function" || typeof prm.add_endRequest !== "function") return;
            window.__pb = { started: 0, ended: 0 };
            prm.add_beginRequest(() => window.__pb.started++);
            prm.add_endRequest(() => window.__pb.ended++);
        } catch (_) { /* تجاهل: المراقبة اختيارية */ }
    });
}

async function waitForPostbackDone(page, startedBefore, timeout = 15000) {
    const hasTracker = await page.evaluate(() => !!window.__pb && !!window.Sys?.WebForms?.PageRequestManager);
    if (!hasTracker) { await sleep(600); return; }

    // مرحلة 1: استنى الـ postback يبدأ (بيتبعت بـ setTimeout فممكن يتأخر لحظة)
    await page
        .waitForFunction((n) => window.__pb.started > n, { timeout: 3000, polling: 50 }, startedBefore)
        .catch(() => {});
    // مرحلة 2: استنى يخلص
    await page.waitForFunction(() => window.__pb.ended >= window.__pb.started, { timeout, polling: 50 });
}

async function setChosenAndWait(page, selector, value, timeout = 12000) {
    await waitForReady(page, selector, timeout);

    await page.waitForFunction(
        (sel, val) => {
            const el = document.querySelector(sel);
            return el && !!el.querySelector(`option[value="${val}"]`);
        },
        { timeout, polling: "mutation" },
        selector,
        value
    );

    // هل الـ dropdown ده بيعمل postback؟ بنعرف من الـ onchange بتاعه
    const hasPostback = await page.evaluate(
        (sel) => /__doPostBack|WebForm_DoPostBack/.test(document.querySelector(sel).getAttribute("onchange") || ""),
        selector
    );
    const startedBefore = await page.evaluate(() => (window.__pb ? window.__pb.started : 0));

    await page.evaluate((sel, val) => {
        $(sel).val(val).trigger("change").trigger("chosen:updated");
    }, selector, value);

    await page.waitForFunction(
        (sel, val) => document.querySelector(sel)?.value === val,
        { timeout: 5000 },
        selector,
        value
    );

    if (hasPostback) await waitForPostbackDone(page, startedBefore);
}

async function safeType(page, selector, text, timeout = 8000) {
    const wanted = String(text);
    await waitForReady(page, selector, timeout);
    await page.evaluate((sel) => {
        const el = document.querySelector(sel);
        el.value = "";
        el.dispatchEvent(new Event("input", { bubbles: true }));
    }, selector);
    await page.type(selector, wanted, { delay: 5 });

    // لو الكتابة طلعت ناقصة لأي سبب، نفرض القيمة مباشرة
    const actual = await page.$eval(selector, (el) => el.value);
    if (actual !== wanted) {
        await page.evaluate((sel, v) => {
            const el = document.querySelector(sel);
            el.value = v;
            el.dispatchEvent(new Event("input", { bubbles: true }));
            el.dispatchEvent(new Event("change", { bubbles: true }));
        }, selector, wanted);
    }
}

// لو فتح الرابط فشل: بنحفظ صورة للصفحة + تفاصيلها جنب البرنامج عشان نعرف المتصفح عرض إيه بالظبط
async function dumpNavigationFailure(page, err, formUrl) {
    const info = { error: String(err.message).split("\n")[0], url: "", title: "", text: "" };
    try { info.url = page.url(); } catch (_) {}
    try { info.title = await page.title(); } catch (_) {}
    try { info.text = String(await page.evaluate(() => (document.body ? document.body.innerText : ""))).slice(0, 800); } catch (_) {}
    try { await page.screenshot({ path: path.join(BASE_DIR, "navigation_error.png") }); } catch (_) {}
    try {
        fs.writeFileSync(
            path.join(BASE_DIR, "navigation_error.txt"),
            [
                `time: ${new Date().toISOString()}`,
                `target: ${formUrl}`,
                `error: ${info.error}`,
                `page url: ${info.url}`,
                `page title: ${info.title}`,
                `page text:\n${info.text}`,
            ].join("\n"),
            "utf8"
        );
    } catch (_) {}
    return info;
}

// منبّه: الـ runner بيسجّله عشان الرسايل المهمة تظهر في الواجهة
let notifier = () => {};
function setNotifier(fn) { notifier = typeof fn === "function" ? fn : () => {}; }

// مهلة استنى المستخدم يضغط "Continue to site" (بالمللي ثانية) — الافتراضي 3 دقايق
const approvalTimeout = () => Number(process.env.APPROVAL_TIMEOUT_MS) || 180000;

// تحميل أسرع: بنستنى DOMContentLoaded + جاهزية العنصر + جاهزية jQuery/ASP.NET بدل networkidle0
// ولو Chrome عرض تحذير "الموقع لا يدعم اتصالًا آمنًا" (الموقع HTTP) بنستنى المستخدم يوافق مرة
async function gotoForm(page, formUrl, readySelector) {
    let waitingForUser = false;
    try {
        await page.goto(formUrl, { waitUntil: "domcontentloaded", timeout: 30000 });
    } catch (e) {
        const d = await dumpNavigationFailure(page, e, formUrl);
        if (/ERR_BLOCKED_BY_CLIENT/.test(d.error) && /^http:/i.test(formUrl)) {
            waitingForUser = true;
            notifier('⚠ المتصفح عرض تحذير "الموقع لا يدعم اتصالًا آمنًا" (الموقع HTTP). اضغط «Continue to site» في نافذة المتصفح الآلي وهكمّل لوحدي (مهلة 3 دقايق).');
        } else {
            throw new Error(
                `المتصفح ما قدرش يفتح الرابط (${d.error.replace(/^.*?net::/, "")}). ` +
                `اتحفظت صورة وتفاصيل الصفحة في navigation_error.png و navigation_error.txt جنب البرنامج — ابعتهم.`
            );
        }
    }
    try {
        await page.waitForFunction(
            () => window.jQuery && window.Sys?.WebForms?.PageRequestManager?.getInstance?.(),
            { timeout: waitingForUser ? approvalTimeout() : 20000, polling: 500 }
        );
    } catch (e) {
        if (waitingForUser) {
            throw new Error('ما اتضغطش «Continue to site» في الوقت المحدد، فالصفحة ما اتفتحتش. شغّل تاني واضغط الزرار في نافذة المتصفح الآلي أول ما تظهر.');
        }
        throw e;
    }
    if (waitingForUser) notifier("✓ تمت الموافقة على فتح الموقع — بكمّل...");
    await installPostbackTracker(page);
    await waitForReady(page, readySelector);
}

// بيجاوب على الـ 20 سؤال ويتأكد إنهم كلهم اتعلّم عليهم
async function answerQuestions(page, answers) {
    const run = () =>
        page.evaluate((ans) => {
            for (let j = 1; j <= ans.length; j++) {
                const radio = document.querySelector(
                    `#ContentPlaceHolder1_ContentPlaceHolder2_RadioButtonList${j}_${ans[j - 1]}`
                );
                if (radio) radio.click();
            }
            let ok = 0;
            for (let j = 1; j <= ans.length; j++) {
                const radio = document.querySelector(
                    `#ContentPlaceHolder1_ContentPlaceHolder2_RadioButtonList${j}_${ans[j - 1]}`
                );
                if (radio && radio.checked) ok++;
            }
            return ok;
        }, answers);

    let ok = await run();
    if (ok !== answers.length) ok = await run(); // محاولة تانية
    if (ok !== answers.length) throw new Error(`اتعلّم على ${ok} سؤال بس من ${answers.length}`);
}

// ─────────────────────────────────────────────────────────────────────────────
// DATA HELPERS
// ─────────────────────────────────────────────────────────────────────────────
// أرقام عربية/هندية ← إنجليزية، وإزالة المسافات والـ ".0"
function cleanDigits(v) {
    return String(v ?? "")
        .replace(/[٠-٩]/g, (d) => "٠١٢٣٤٥٦٧٨٩".indexOf(d))
        .replace(/[۰-۹]/g, (d) => "۰۱۲۳۴۵۶۷۸۹".indexOf(d))
        .replace(/\.0+$/, "")
        .replace(/\s+/g, "")
        .trim();
}

function readSheetRows(file) {
    const wb = xlsx.readFile(file);
    return xlsx.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" });
}

// ─────────────────────────────────────────────────────────────────────────────
// LEDGER — ملف إكسيل بيتحدّث بدون تكرار (مفتاحه الرقم القومي) ويتحفظ بعد كل صف
// ─────────────────────────────────────────────────────────────────────────────
class Ledger {
    constructor(file, sheetName, keyField, columns) {
        this.file = file;
        this.sheetName = sheetName;
        this.keyField = keyField;
        this.columns = columns;
        this.rows = new Map();
        this.warned = false;

        if (fs.existsSync(file)) {
            try {
                for (const r of readSheetRows(file)) {
                    const k = cleanDigits(r[keyField]);
                    if (k) this.rows.set(k, r); // التكرار القديم بيتشال هنا
                }
            } catch (e) {
                console.warn(`⚠ تعذّرت قراءة ${path.basename(file)}: ${e.message}`);
            }
        }
    }

    has(key) { return this.rows.has(cleanDigits(key)); }
    get(key) { return this.rows.get(cleanDigits(key)); }
    get size() { return this.rows.size; }

    upsert(row) {
        const k = cleanDigits(row[this.keyField]);
        if (!k) return;
        this.rows.set(k, row);
        this.save();
    }

    save() {
        const data = [...this.rows.values()];
        if (!data.length) return true;
        const build = () => {
            const wb = xlsx.utils.book_new();
            xlsx.utils.book_append_sheet(wb, xlsx.utils.json_to_sheet(data, { header: this.columns }), this.sheetName);
            return wb;
        };
        try {
            xlsx.writeFile(build(), this.file);
            this.warned = false;
            return true;
        } catch (e) {
            // غالبًا الملف مفتوح في Excel — منوقفش الشغل، والداتا فاضلة في الذاكرة
            if (!this.warned) {
                console.warn(`⚠ مش قادر أكتب ${path.basename(this.file)} (مفتوح في Excel؟). اقفله — هحاول تاني مع الصف الجاي.`);
                this.warned = true;
            }
            return false;
        }
    }

    // بيتنادى في الآخر: لو الحفظ لسه فاشل نكتب نسخة احتياطية باسم تاني
    finalSave() {
        if (this.save()) return this.file;
        const stamp = new Date().toISOString().replace(/[:.]/g, "-").slice(0, 19);
        const backup = this.file.replace(/\.xlsx$/i, `_backup_${stamp}.xlsx`);
        const wb = xlsx.utils.book_new();
        xlsx.utils.book_append_sheet(wb, xlsx.utils.json_to_sheet([...this.rows.values()], { header: this.columns }), this.sheetName);
        xlsx.writeFile(wb, backup);
        console.warn(`⚠ اتحفظت نسخة احتياطية في: ${backup}`);
        return backup;
    }
}

const nowStamp = () => new Date().toLocaleString("en-GB");

module.exports = {
    BASE_DIR, sleep, noopCtx,
    launchBrowser, findBrowserPath,
    waitForReady, setChosenAndWait, safeType, gotoForm, setNotifier, answerQuestions,
    cleanDigits, readSheetRows, Ledger, nowStamp,
};
