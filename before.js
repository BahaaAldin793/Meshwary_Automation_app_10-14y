const fs = require("fs");
const path = require("path");
const {
    BASE_DIR, noopCtx, setNotifier, launchBrowser, waitForReady, setChosenAndWait, safeType,
    gotoForm, answerQuestions, cleanDigits, readSheetRows, Ledger, nowStamp,
} = require("./common");

// ─────────────────────────────────────────────────────────────────────────────
// CONSTANTS
// ─────────────────────────────────────────────────────────────────────────────
const DATA_FILE = path.join(BASE_DIR, "data.xlsx");
const REGISTERED_USERS_FILE = path.join(BASE_DIR, "registered_users.xlsx");
const RESULTS_FILE = path.join(BASE_DIR, "results_before.xlsx");

const P = "ctl00$ContentPlaceHolder1$ContentPlaceHolder2$";
const SELECTORS = {
    fullName:    `input[name='${P}TextBox1']`,
    gender:      `select[name='${P}DropDownList1']`,
    age:         `select[name='${P}DropDownList2']`,
    residence:   `select[name='${P}DropDownList3']`,
    phone:       `input[name='${P}TextBox5']`,
    nationality: `select[name='${P}DropDownList4']`,
    nationalId:  `input[name='${P}TextBox2']`,
    disability:  `select[name='${P}DropDownList5']`,
    eduStatus:   `select[name='${P}DropDownList6']`,
    grade:       `select[name='${P}DropDownList7']`,
    submitBtn:   "#ContentPlaceHolder1_ContentPlaceHolder2_Button1",
    errorMsg:    "#ContentPlaceHolder1_ContentPlaceHolder2_L_msg",
};

// لو ملف data.xlsx مفيهوش عمود "رقم التليفون" بيتستخدم الرقم ده لكل الطلاب
const DEFAULT_PHONE = "01142388793";

// الثوابت في استمارة 10-14 سنة
const HARDCODED_DISABILITY = "2"; // إعاقة: لا
const HARDCODED_EDU_STATUS = "1"; // يدرس: نعم
const HARDCODED_RESIDENCE  = "2"; // الإقامة: حضر
const NATIONALITY_EGYPTIAN = "1";

// السن ← قيمة الصف الدراسي في الفورم
const AGE_TO_GRADE = { 10: "7", 11: "8", 12: "9", 13: "1", 14: "2" };

const ST = { OK: "تم التسجيل", DUP: "مسجل من قبل", FAIL: "فشل", SKIP: "تخطي" };
const RESULT_COLUMNS = ["الاسم الرباعي", "الرقم القومي", "الحالة", "ملاحظة", "الوقت"];

// ─────────────────────────────────────────────────────────────────────────────
// ROW VALIDATION — مفيش قيم افتراضية صامتة: الصف الناقص بيتخطى مع سبب واضح
// ─────────────────────────────────────────────────────────────────────────────
const normAr = (s) => String(s ?? "").replace(/[أإآ]/g, "ا").replace(/ى/g, "ي").trim().toLowerCase();

function genderValue(raw) {
    const n = normAr(raw);
    if (["ذكر", "male", "m"].includes(n)) return "1";
    if (["انثي", "female", "f"].includes(n)) return "2";
    return null;
}

function validateRow(row, hasPhoneColumn) {
    const name = String(row["الاسم الرباعي"] ?? "").trim();
    const nationalId = cleanDigits(row["الرقم القومي للمصريين"]);
    const gender = genderValue(row["النوع"]);
    const age = parseInt(cleanDigits(row["السن"]), 10);
    const phone = hasPhoneColumn ? cleanDigits(row["رقم التليفون"]) || DEFAULT_PHONE : DEFAULT_PHONE;

    if (!name) return { ok: false, reason: "الاسم فاضي" };
    if (!/^\d{14}$/.test(nationalId)) return { ok: false, reason: `الرقم القومي مش 14 رقم (${nationalId || "فاضي"})` };
    if (!gender) return { ok: false, reason: `النوع غير معروف (${row["النوع"] || "فاضي"})` };
    if (!AGE_TO_GRADE[age]) return { ok: false, reason: `السن خارج 10-14 أو فاضي (${row["السن"] || "فاضي"})` };

    return { ok: true, v: { name, nationalId, gender, age: String(age), phone, grade: AGE_TO_GRADE[age] } };
}

// ─────────────────────────────────────────────────────────────────────────────
// تسجيل طالب واحد
// ─────────────────────────────────────────────────────────────────────────────
async function registerOne(page, v, step) {
    step("  [1] الاسم...");               await safeType(page, SELECTORS.fullName, v.name);
    step("  [2] النوع...");               await setChosenAndWait(page, SELECTORS.gender, v.gender);
    step(`  [3] السن (${v.age})...`);     await setChosenAndWait(page, SELECTORS.age, v.age);
    step("  [4] الإقامة...");             await setChosenAndWait(page, SELECTORS.residence, HARDCODED_RESIDENCE);
    step("  [5] التليفون...");            await safeType(page, SELECTORS.phone, v.phone);
    step("  [6] الجنسية (postback)...");  await setChosenAndWait(page, SELECTORS.nationality, NATIONALITY_EGYPTIAN);
    step("  [7] الرقم القومي...");        await safeType(page, SELECTORS.nationalId, v.nationalId);
    step("  [8] الإعاقة...");             await setChosenAndWait(page, SELECTORS.disability, HARDCODED_DISABILITY);
    step("  [9] حالة التعليم (postback)..."); await setChosenAndWait(page, SELECTORS.eduStatus, HARDCODED_EDU_STATUS);
    step(`  [10] الصف (${v.grade})...`);  await setChosenAndWait(page, SELECTORS.grade, v.grade);

    step("  [11] الأسئلة الـ 20...");
    await answerQuestions(page, new Array(20).fill(0)); // الاختبار القبلي: كله "نعم"

    // مراجعة كل الحقول قبل الإرسال (مش الصف بس)
    step("  [12] مراجعة قبل الإرسال...");
    const checks = [
        { sel: SELECTORS.fullName,    val: v.name,                kind: "text" },
        { sel: SELECTORS.gender,      val: v.gender,              kind: "select" },
        { sel: SELECTORS.age,         val: v.age,                 kind: "select" },
        { sel: SELECTORS.residence,   val: HARDCODED_RESIDENCE,   kind: "select" },
        { sel: SELECTORS.phone,       val: v.phone,               kind: "text" },
        { sel: SELECTORS.nationality, val: NATIONALITY_EGYPTIAN,  kind: "select" },
        { sel: SELECTORS.nationalId,  val: v.nationalId,          kind: "text" },
        { sel: SELECTORS.disability,  val: HARDCODED_DISABILITY,  kind: "select" },
        { sel: SELECTORS.eduStatus,   val: HARDCODED_EDU_STATUS,  kind: "select" },
        { sel: SELECTORS.grade,       val: v.grade,               kind: "select" },
    ];

    let mismatches = [];
    for (let pass = 0; pass < 3; pass++) {
        mismatches = [];
        for (const c of checks) {
            const actual = await page.$eval(c.sel, (el) => el.value).catch(() => null);
            if (actual !== c.val) mismatches.push(c);
        }
        if (!mismatches.length) break;
        if (pass === 2) break;
        console.warn(`      ⚠ ${mismatches.length} حقل اتغيّر/اتمسح. بعيد ضبطه...`);
        for (const c of mismatches) {
            if (c.kind === "select") await setChosenAndWait(page, c.sel, c.val);
            else await safeType(page, c.sel, c.val);
        }
        await answerQuestions(page, new Array(20).fill(0)); // الـ postback ممكن يكون صفّر الأسئلة
    }
    if (mismatches.length) {
        throw new Error("الحقول دي مش مضبوطة قبل الإرسال: " + mismatches.map((m) => m.sel.match(/\$(\w+)'\]$/)?.[1]).join(", "));
    }

    await waitForReady(page, SELECTORS.submitBtn);

    step("  [13] الإرسال...");
    return submitAndClassify(page);
}

async function submitAndClassify(page) {
    const navPromise = page
        .waitForNavigation({ waitUntil: "domcontentloaded", timeout: 20000 })
        .then(() => "navigation");
    const errPromise = page
        .waitForSelector(SELECTORS.errorMsg, { visible: true, timeout: 20000 })
        .then(() => "error");

    await page.click(SELECTORS.submitBtn);
    const race = await Promise.race([navPromise, errPromise]).catch(() => "timeout");

    if (race === "timeout") {
        return { status: ST.FAIL, note: "انتهت مهلة الإرسال (النتيجة غير مؤكدة — هتتأكد في التشغيل الجاي)" };
    }

    // في الحالتين بنقرا رسالة الموقع: نجاح الـ navigation لوحده مش كفاية
    const msg = await page.$eval(SELECTORS.errorMsg, (el) => el.textContent.trim()).catch(() => "");
    if (!msg && race === "navigation") return { status: ST.OK, note: "" };
    if (msg.includes("مسجل من قبل")) return { status: ST.DUP, note: msg };
    return { status: ST.FAIL, note: msg || "رسالة غير معروفة" };
}

// ─────────────────────────────────────────────────────────────────────────────
// MAIN PROCESS (10 - 14 Years)
// ─────────────────────────────────────────────────────────────────────────────
async function runBefore(formUrl, ctx = noopCtx()) {
    const info = (m) => { console.log(m); ctx.log(m); };
    const step = (m) => console.log(m);
    setNotifier(info);

    if (!fs.existsSync(DATA_FILE)) {
        throw new Error("لم يتم العثور على ملف data.xlsx بجوار البرنامج");
    }

    const data = readSheetRows(DATA_FILE);
    const hasPhoneColumn = data.length > 0 && "رقم التليفون" in data[0];
    if (!hasPhoneColumn) info(`ℹ مفيش عمود "رقم التليفون" — هيتستخدم الرقم الافتراضي ${DEFAULT_PHONE} لكل الطلاب`);

    const registered = new Ledger(REGISTERED_USERS_FILE, "Registered Users", "الرقم القومي", ["الاسم", "الرقم القومي"]);
    const results = new Ledger(RESULTS_FILE, "Results", "الرقم القومي", RESULT_COLUMNS);
    const counts = { ok: 0, dup: 0, fail: 0, skip: 0 };
    const total = data.length;

    // تجهيز الشغل: تخطي اللي خلصوا قبل كده + اللي بياناتهم ناقصة
    const queue = [];
    data.forEach((row, i) => {
        const label = String(row["الاسم الرباعي"] || `صف ${i + 1}`).trim();
        const check = validateRow(row, hasPhoneColumn);
        if (!check.ok) {
            const id = cleanDigits(row["الرقم القومي للمصريين"]) || `row-${i + 1}`;
            results.rows.set(id, {
                "الاسم الرباعي": label, "الرقم القومي": id, "الحالة": ST.SKIP, "ملاحظة": check.reason, "الوقت": nowStamp(),
            });
            counts.skip++;
            info(`✗ تخطي "${label}": ${check.reason}`);
            return;
        }
        const id = check.v.nationalId;
        const prev = results.get(id);
        if (registered.has(id) || (prev && (prev["الحالة"] === ST.OK || prev["الحالة"] === ST.DUP))) {
            counts.skip++;
            return; // اتعالج قبل كده
        }
        queue.push({ label, v: check.v });
    });
    results.save();

    const alreadyDone = counts.skip;
    ctx.update({ total, processed: alreadyDone, counts: { ...counts }, current: "" });
    info(`إجمالي ${total} | هيتعالج ${queue.length} | متخطّي ${counts.skip} (اتعالج قبل كده أو بياناته ناقصة)`);

    if (!queue.length) {
        info("مفيش حاجة جديدة تتعالج.");
        results.finalSave(); registered.finalSave();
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
        await gotoForm(page, formUrl, SELECTORS.fullName);

        let processed = alreadyDone;
        for (let n = 0; n < queue.length; n++) {
            if (ctx.isCancelled()) { info("⏹ اتوقف بطلب المستخدم."); break; }
            if (browserClosed) { info("⚠ المتصفح اتقفل — توقف التشغيل."); break; }

            const { label, v } = queue[n];
            ctx.update({ current: label });
            console.log(`\n=== ${n + 1}/${queue.length}: ${label} ===`);

            let outcome;
            try {
                outcome = await registerOne(page, v, step);
            } catch (rowError) {
                outcome = { status: ST.FAIL, note: rowError.message };
            }

            // تسجيل النتيجة
            results.upsert({
                "الاسم الرباعي": label, "الرقم القومي": v.nationalId,
                "الحالة": outcome.status, "ملاحظة": outcome.note, "الوقت": nowStamp(),
            });
            if (outcome.status === ST.OK)  { counts.ok++;   info(`✓ ${label}: تم التسجيل`); }
            if (outcome.status === ST.DUP) {
                counts.dup++;
                registered.upsert({ "الاسم": label, "الرقم القومي": v.nationalId });
                info(`⚠ ${label}: مسجل من قبل`);
            }
            if (outcome.status === ST.FAIL) { counts.fail++; info(`✗ ${label}: ${outcome.note}`); }

            processed++;
            ctx.update({ processed, counts: { ...counts } });

            // رجوع للفورم للطالب الجاي (بعد آخر طالب مش لازم)
            if (n < queue.length - 1) {
                try {
                    await gotoForm(page, formUrl, SELECTORS.fullName);
                } catch (reloadError) {
                    info(`✗ مقدرتش أفتح الفورم تاني: ${reloadError.message}. توقف التشغيل.`);
                    break;
                }
            }
        }
        console.log("\n=== انتهى التشغيل ===");
    } finally {
        const rf = results.finalSave();
        registered.finalSave();
        info(`💾 النتائج في: ${path.basename(rf)}`);
        await browser.close().catch(() => {});
    }
    return { total, ...counts };
}

// التصدير للاستخدام في الواجهة
module.exports = { runBefore };
