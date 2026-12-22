const fs = require("fs");
const path = require("path");
const {
    BASE_DIR, noopCtx, setNotifier, launchBrowser, safeType, gotoForm, answerQuestions,
    cleanDigits, readSheetRows, Ledger, nowStamp,
} = require("./common");

// ─────────────────────────────────────────────────────────────────────────────
// CONSTANTS
// ─────────────────────────────────────────────────────────────────────────────
const DATA_FILE = path.join(BASE_DIR, "data.xlsx");
const OUTPUT_FILE = path.join(BASE_DIR, "names_with_code.xlsx");
const RESULTS_FILE = path.join(BASE_DIR, "results_after.xlsx");

const SELECTORS = {
    nationalId: "input[name='ctl00$ContentPlaceHolder1$ContentPlaceHolder2$TextBox2']",
    searchBtn:  "#ContentPlaceHolder1_ContentPlaceHolder2_Button2",
    nameLabel:  "#ContentPlaceHolder1_ContentPlaceHolder2_Label1",
    codeLabel:  "#ContentPlaceHolder1_ContentPlaceHolder2_pCode",
    submitBtn:  "#ContentPlaceHolder1_ContentPlaceHolder2_Button1",
    errorMsg:   "#ContentPlaceHolder1_ContentPlaceHolder2_L_msg",
};

// إجابات التقييم البعدي (10 - 14 سنة)
// 0 = نعم | 1 = لا | 2 = لا أعرف
const CORRECT_ANSWERS = [1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 1, 1, 0, 1, 0, 1, 1, 0, 1];

const ST = { OK: "تم الإرسال", ALREADY: "أُرسل سابقًا", NOTFOUND: "غير موجود", FAIL: "فشل / غير مؤكد", SKIP: "تخطي" };
const RESULT_COLUMNS = ["الاسم الرباعي", "الرقم القومي", "الرقم الكودي", "الحالة", "ملاحظة", "الوقت"];

// ─────────────────────────────────────────────────────────────────────────────
// طالب واحد
// ─────────────────────────────────────────────────────────────────────────────
async function processOne(page, nationalId, step) {
    // 1. بحث
    step("  [*] بحث...");
    await safeType(page, SELECTORS.nationalId, nationalId);
    await page.click(SELECTORS.searchBtn);

    // 2. استنى الاسم أو رسالة الخطأ
    await page.waitForFunction((sels) => {
        const nameEl = document.querySelector(sels.nameLabel);
        const errEl  = document.querySelector(sels.errorMsg);
        return (nameEl && nameEl.textContent.trim() !== "") || (errEl && errEl.textContent.trim() !== "");
    }, { timeout: 15000 }, SELECTORS);

    // 3. استخراج البيانات
    const extracted = await page.evaluate((sels) => {
        const n = document.querySelector(sels.nameLabel);
        const c = document.querySelector(sels.codeLabel);
        const e = document.querySelector(sels.errorMsg);
        const btn = document.querySelector(sels.submitBtn);
        return {
            name: n ? n.textContent.trim() : "",
            code: c ? c.textContent.trim() : "",
            error: e ? e.textContent.trim() : "",
            hasSubmitBtn: !!(btn && btn.offsetParent !== null),
        };
    }, SELECTORS);

    if (extracted.error && !extracted.name) {
        return { status: ST.NOTFOUND, note: extracted.error, name: "", code: "" };
    }
    if (!extracted.hasSubmitBtn) {
        return { status: ST.ALREADY, note: "مفيش زرار إرسال (غالبًا اتسلّم قبل كده)", ...extracted };
    }

    // 4. الأسئلة + التأكد إنها كلها اتعلّمت
    step("  [*] الأسئلة الـ 20...");
    await answerQuestions(page, CORRECT_ANSWERS);

    // 5. الإرسال
    step("  [*] الإرسال...");
    const navPromise = page
        .waitForNavigation({ waitUntil: "domcontentloaded", timeout: 20000 })
        .then(() => "navigation");
    const errPromise = page
        .waitForSelector(SELECTORS.errorMsg, { visible: true, timeout: 20000 })
        .then(() => "error");

    await page.click(SELECTORS.submitBtn);
    const race = await Promise.race([navPromise, errPromise]).catch(() => "timeout");

    if (race === "timeout") {
        return { status: ST.FAIL, note: "انتهت مهلة الإرسال (هتتأكد في التشغيل الجاي)", ...extracted };
    }
    const msg = await page.$eval(SELECTORS.errorMsg, (el) => el.textContent.trim()).catch(() => "");
    if (!msg && race === "navigation") return { status: ST.OK, note: "", ...extracted };
    return { status: ST.FAIL, note: msg || "رسالة غير معروفة", ...extracted };
}

// ─────────────────────────────────────────────────────────────────────────────
// MAIN PROCESS (10 - 14 Years Post-Assessment)
// ─────────────────────────────────────────────────────────────────────────────
async function runAfter(formUrl, ctx = noopCtx()) {
    const info = (m) => { console.log(m); ctx.log(m); };
    const step = (m) => console.log(m);
    setNotifier(info);

    if (!fs.existsSync(DATA_FILE)) {
        throw new Error("لم يتم العثور على ملف data.xlsx بجوار البرنامج");
    }

    const data = readSheetRows(DATA_FILE);
    const codes = new Ledger(OUTPUT_FILE, "Names with Codes", "الرقم القومي", ["الاسم الرباعي", "الرقم القومي", "الرقم الكودي"]);
    const results = new Ledger(RESULTS_FILE, "Results", "الرقم القومي", RESULT_COLUMNS);
    const counts = { ok: 0, dup: 0, fail: 0, skip: 0 };
    const total = data.length;

    // تجهيز الشغل
    const queue = [];
    data.forEach((row, i) => {
        const nationalId = cleanDigits(row["الرقم القومي للمصريين"]);
        const label = String(row["الاسم الرباعي"] || `صف ${i + 1}`).trim();
        if (!/^\d{14}$/.test(nationalId)) {
            const key = nationalId || `row-${i + 1}`;
            results.rows.set(key, {
                "الاسم الرباعي": label, "الرقم القومي": key, "الرقم الكودي": "", "الحالة": ST.SKIP,
                "ملاحظة": `الرقم القومي مش 14 رقم (${nationalId || "فاضي"})`, "الوقت": nowStamp(),
            });
            counts.skip++;
            info(`✗ تخطي "${label}": الرقم القومي غير صالح`);
            return;
        }
        const prev = results.get(nationalId);
        if (prev && (prev["الحالة"] === ST.OK || prev["الحالة"] === ST.ALREADY)) {
            counts.skip++;
            return; // خلص قبل كده
        }
        queue.push({ nationalId, label });
    });
    results.save();

    const alreadyDone = counts.skip;
    ctx.update({ total, processed: alreadyDone, counts: { ...counts }, current: "" });
    info(`إجمالي ${total} | هيتعالج ${queue.length} | متخطّي ${counts.skip}`);

    if (!queue.length) {
        info("مفيش حاجة جديدة تتعالج.");
        results.finalSave(); codes.finalSave();
        return { total, ...counts };
    }

    const browser = await launchBrowser();
    let browserClosed = false;
    browser.on("disconnected", () => { browserClosed = true; });

    try {
        const page = await browser.newPage();
        await page.setUserAgent(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/114.0.0.0 Safari/537.36"
        );
        await gotoForm(page, formUrl, SELECTORS.nationalId);

        let processed = alreadyDone;
        for (let n = 0; n < queue.length; n++) {
            if (ctx.isCancelled()) { info("⏹ اتوقف بطلب المستخدم."); break; }
            if (browserClosed) { info("⚠ المتصفح اتقفل — توقف التشغيل."); break; }

            const { nationalId, label } = queue[n];
            ctx.update({ current: label });
            console.log(`\n=== ${n + 1}/${queue.length}: ID ${nationalId} (${label}) ===`);

            let r;
            try {
                r = await processOne(page, nationalId, step);
            } catch (rowError) {
                r = { status: ST.FAIL, note: rowError.message, name: "", code: "" };
            }

            const name = r.name || label;
            // الكود بيتسجل أول ما يتلاقي، حتى لو الإرسال فشل
            if (r.code) codes.upsert({ "الاسم الرباعي": name, "الرقم القومي": nationalId, "الرقم الكودي": r.code });

            results.upsert({
                "الاسم الرباعي": name, "الرقم القومي": nationalId, "الرقم الكودي": r.code || "",
                "الحالة": r.status, "ملاحظة": r.note || "", "الوقت": nowStamp(),
            });

            if (r.status === ST.OK)       { counts.ok++;   info(`✓ ${name}: تم الإرسال (كود ${r.code})`); }
            else if (r.status === ST.ALREADY) { counts.dup++; info(`↷ ${name}: اتسلّم قبل كده (كود ${r.code})`); }
            else if (r.status === ST.NOTFOUND) { counts.fail++; info(`✗ ${label}: غير موجود — ${r.note}`); }
            else                          { counts.fail++; info(`✗ ${name}: ${r.note}`); }

            processed++;
            ctx.update({ processed, counts: { ...counts } });

            if (n < queue.length - 1) {
                try {
                    await gotoForm(page, formUrl, SELECTORS.nationalId);
                } catch (reloadError) {
                    info(`✗ مقدرتش أفتح الفورم تاني: ${reloadError.message}. توقف التشغيل.`);
                    break;
                }
            }
        }
        console.log("\n=== انتهى التشغيل ===");
    } finally {
        const rf = results.finalSave();
        codes.finalSave();
        info(`💾 النتائج في: ${path.basename(rf)} — والأكواد في: ${path.basename(OUTPUT_FILE)}`);
        await browser.close().catch(() => {});
    }
    return { total, ...counts };
}

// التصدير للاستخدام في الواجهة
module.exports = { runAfter };
