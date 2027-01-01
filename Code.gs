// كود الجسر الذكي لربط منصة التقويم التشخيصي بجدول Google Sheet الخاص بكِ
// خطوات الإعداد (مرة واحدة فقط):
// 1) افتحي جدول Google Sheet الخاص بكِ ← Extensions (الإضافات) ← Apps Script
// 2) امسحي أي كود موجود والصقي هذا الكود في Code.gs ثم احفظي (Ctrl+S)
// 3) أضيفي مفتاح Gemini API مكان الجملة بالأسفل (أو في Project Settings ← Script Properties باسم GEMINI_API_KEY)
// 4) [موصى به جداً] أضيفي رمزاً سرياً في TEACHER_PIN (أو في Script Properties باسم TEACHER_PIN) لحماية بيانات الطالبات
// 5) اضغطي Deploy ← New deployment ← Web app ← Who has access: Anyone ثم انسخي رابط /exec إلى المنصة

const GEMINI_API_KEY = "ضع_مفتاح_GEMINI_API_هنا";
const TEACHER_PIN = ""; // مثال: "4829"
const LIVE_LOG_SHEET = "سجل_المتابعة_الحي";
const SUMMARY_SHEET = "ملخص_التشخيص";
const ROSTER_SHEET = "كشف_الطالبات";
const GEMINI_MODEL = "gemini-2.5-flash";

const LOG_HEADERS = [
  "التاريخ والوقت",
  "رمز الطالبة",
  "اسم الطالبة",
  "المهارة المستهدفة",
  "درجة ورقة العمل (%)",
  "حالة الحل المرفوع",
  "المشاكل والأخطاء المرصودة",
  "فجوات جديدة مكتشفة",
  "المهمة العلاجية الإضافية",
  "رقم المحاولة",
  "تأكيد الطالبة لقراءة النظام",
  "مراجعة المعلمة",
  "معرّف السجل"
];

function getApiKey_() {
  const propKey = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
  if (propKey && propKey.trim()) return propKey.trim();
  if (GEMINI_API_KEY && GEMINI_API_KEY.trim() && !GEMINI_API_KEY.includes("ضع_مفتاح")) {
    return GEMINI_API_KEY.trim();
  }
  throw new Error("لم يتم ضبط مفتاح GEMINI_API_KEY في كود الجسر الذكي (Code.gs).");
}

function getServerPin_() {
  const propPin = PropertiesService.getScriptProperties().getProperty("TEACHER_PIN");
  if (propPin && propPin.trim()) return propPin.trim();
  return String(TEACHER_PIN || "").trim();
}

function checkTeacherPin_(provided) {
  const expected = getServerPin_();
  if (!expected) return true;
  return String(provided || "").trim() === expected;
}

function unauthorizedOutput_() {
  return jsonOutput_({
    ok: false,
    error: "unauthorized",
    message: "هذه العملية مخصّصة للمعلمة فقط. أدخلي رمز المعلمة الصحيح."
  });
}

function getOrCreateSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length) {
      sheet.appendRow(headers);
      styleHeaderRow_(sheet, headers.length);
    }
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function styleHeaderRow_(sheet, colCount) {
  const hr = sheet.getRange(1, 1, 1, colCount);
  hr.setFontWeight("bold").setBackground("#0F4C5C").setFontColor("#FFFFFF");
  sheet.setFrozenRows(1);
}

function setupSheets() {
  getOrCreateSheet_(LIVE_LOG_SHEET, LOG_HEADERS);
  getOrCreateSheet_(SUMMARY_SHEET, ["الرمز", "اسم الطالبة", "العلامة الكلية", "المهارات المتقنة", "موضع الخلل الدقيق", "نوع الفجوة", "الخطة العلاجية", "حالة المتابعة"]);
  Logger.log("تم تجهيز أوراق العمل بنجاح!");
}

function setupSheet() {
  setupSheets();
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function findRowByLogId_(sheet, logId) {
  if (!logId) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const ids = sheet.getRange(2, 13, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(logId).trim()) return i + 2;
  }
  return -1;
}

function appendImages_(parts, label, arr, maxCount) {
  const valid = (Array.isArray(arr) ? arr : []).filter(function(im) { return im && im.data; }).slice(0, maxCount);
  if (!valid.length) return 0;
  if (label) parts.push({ text: label });
  valid.forEach(function(im) {
    parts.push({ inlineData: { mimeType: im.mimeType || "image/jpeg", data: im.data } });
  });
  return valid.length;
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action) : "logs";
    const providedPin = (e && e.parameter && e.parameter.pin) ? String(e.parameter.pin) : "";
    if (!checkTeacherPin_(providedPin)) return unauthorizedOutput_();

    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "ping") {
      return jsonOutput_({
        ok: true,
        pinProtected: Boolean(getServerPin_()),
        spreadsheetName: ss.getName(),
        spreadsheetUrl: ss.getUrl(),
        sheets: ss.getSheets().map(function(s) { return s.getName(); })
      });
    }

    if (action === "roster") {
      const sheet = ss.getSheetByName(ROSTER_SHEET) || ss.getSheets()[0];
      if (!sheet) return jsonOutput_({ ok: true, rows: [], sheetName: "" });
      return jsonOutput_({ ok: true, sheetName: sheet.getName(), rows: sheet.getDataRange().getValues() });
    }

    const sheet = getOrCreateSheet_(LIVE_LOG_SHEET, LOG_HEADERS);
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return jsonOutput_({ ok: true, rows: [] });
    values.shift();
    const rows = values
      .filter(function(r) { return r[1] || r[2]; })
      .map(function(r) {
        return {
          timestamp: r[0] instanceof Date
            ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm")
            : String(r[0] || ""),
          studentCode: String(r[1] || ""),
          studentName: String(r[2] || ""),
          skill: String(r[3] || ""),
          score: Number(r[4]) || 0,
          status: String(r[5] || ""),
          detectedErrors: String(r[6] || ""),
          newGaps: String(r[7] || ""),
          extraTaskText: String(r[8] || ""),
          attempt: Number(r[9]) || 1,
          studentConfirm: String(r[10] || ""),
          teacherReview: String(r[11] || "قيد المراجعة"),
          logId: String(r[12] || "")
        };
      });
    return jsonOutput_({ ok: true, rows: rows });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error("لم يتم استلام محتوى الطلب.");
    }
    const payload = JSON.parse(e.postData.contents);
    const teacherPin = payload.teacherPin || "";

    const teacherOnlyActions = ["extractExam", "syncSummary", "updateTeacherReview", "ocrScoreBox", "analyzeFullPaper"];
    if (teacherOnlyActions.indexOf(payload.action) !== -1 && !checkTeacherPin_(teacherPin)) {
      return unauthorizedOutput_();
    }

    if (payload.action === "extractExam") {
      const examImgs = Array.isArray(payload.images) ? payload.images : [];
      const modelImgs = Array.isArray(payload.modelAnswerImages) ? payload.modelAnswerImages : [];
      if (!examImgs.length && !modelImgs.length) throw new Error("لم تُرفق صور الامتحان أو نموذج الإجابة.");
      const prompt = "أنتِ معلمة لغة عربية خبيرة. اقرئي صفحات ورقة الامتحان الأصلي" +
        (modelImgs.length ? " وصفحات نموذج الإجابة المرفقة" : "") +
        " واستخرجي عنوان الاختبار (إن وجد)، وجميع الأسئلة والمهارات اللغوية التي يقيسها كل سؤال وعلامته العظمى، ومختصراً واضحاً للإجابة النموذجية وتوزيع العلامات الجزئية. " +
        "أعيدي النتيجة بصيغة JSON فقط بدون أي نص إضافي بهذا الشكل: " +
        "{\"examTitle\": \"...\", \"answerNotes\": \"ملخص مختصر لمفتاح الإجابة وتوزيع العلامات\", \"skills\": [{\"label\": \"س1\", \"skill\": \"اسم المهارة\", \"domain\": \"نحو أو إملاء أو ضبط وشكل أو صرف أو قراءة أو شامل\", \"max\": 5}]}";
      const parts = [{ text: prompt }];
      appendImages_(parts, "=== أولاً: ورقة الامتحان الأصلي (الأسئلة) ===", examImgs, 6);
      appendImages_(parts, "=== ثانياً: نموذج الإجابة (الإجابة النموذجية) ===", modelImgs, 6);
      const result = callGeminiParts_(parts);
      return jsonOutput_({ ok: true, result: result });
    }

    if (payload.action === "syncSummary") {
      const headers = Array.isArray(payload.headers) ? payload.headers : [];
      const rows = Array.isArray(payload.rows) ? payload.rows : [];
      if (!headers.length) throw new Error("بيانات الملخص غير مكتملة.");
      const sheet = getOrCreateSheet_(SUMMARY_SHEET, headers);
      sheet.clear();
      sheet.setRightToLeft(true);
      const table = [headers].concat(rows);
      sheet.getRange(1, 1, table.length, headers.length).setValues(table);
      styleHeaderRow_(sheet, headers.length);
      sheet.autoResizeColumns(1, headers.length);
      return jsonOutput_({ ok: true, count: rows.length, sheetName: SUMMARY_SHEET });
    }

    const sheet = getOrCreateSheet_(LIVE_LOG_SHEET, LOG_HEADERS);

    if (payload.action === "updateConfirm") {
      const targetRow = findRowByLogId_(sheet, payload.logId);
      if (targetRow > 0) {
        sheet.getRange(targetRow, 11).setValue(String(payload.studentConfirm || "نعم، القراءة صحيحة"));
        return jsonOutput_({ ok: true, updatedRow: targetRow });
      }
      return jsonOutput_({ ok: false, error: "لم يتم العثور على السجل المطلوب." });
    }

    if (payload.action === "updateTeacherReview") {
      const targetRow = findRowByLogId_(sheet, payload.logId);
      if (targetRow < 0) return jsonOutput_({ ok: false, error: "لم يتم العثور على السجل المطلوب في الجدول." });
      sheet.getRange(targetRow, 12).setValue(String(payload.teacherReview || "قيد المراجعة"));
      return jsonOutput_({ ok: true, updatedRow: targetRow });
    }

    if (payload.action === "ocrScoreBox" || payload.action === "analyzeFullPaper") {
      const studentImages = Array.isArray(payload.studentImages) && payload.studentImages.length
        ? payload.studentImages.slice(0, 4)
        : (payload.imageBase64 ? [{ mimeType: payload.mimeType || "image/jpeg", data: payload.imageBase64 }] : []);
      if (!studentImages.length) throw new Error("لم تُرفق صور ورقة الطالبة.");
      const origImgs = Array.isArray(payload.originalImages) && payload.originalImages.length
        ? payload.originalImages.slice(0, 3)
        : (payload.originalBase64 ? [{ mimeType: payload.originalMime || "image/jpeg", data: payload.originalBase64 }] : []);
      const modelImgs = Array.isArray(payload.modelAnswerImages) ? payload.modelAnswerImages.slice(0, 3) : [];
      const extraCtx = payload.examNotes ? (" ملاحظات وتوزيع علامات إضافية من المعلمة: " + payload.examNotes + ".") : "";
      const prompt = "أنتِ معلمة لغة عربية خبيرة. افحصي ورقة امتحان الطالبة كاملة مع جميع الأسئلة الفرعية (أ، ب، ج، 1، 2...) وقارني حلها بدقة مع الأسئلة" +
        (modelImgs.length ? " ونموذج الإجابة المرفق" : "") +
        ". الأسئلة والمهارات هي: " + (payload.qLabels || "") + "." + extraCtx +
        " اقرئي اسم الطالبة، وقدّري درجة كل سؤال رئيسي بناءً على الحل الكامل والفرعيات ومطابقتها مع نموذج الإجابة، ورصدي كل خطأ دقيق في الأسئلة الفرعية. " +
        "أعيدي النتيجة بصيغة JSON فقط بدون أي نص إضافي بهذا الشكل: " +
        "{\"studentName\": \"...\", \"scores\": [number, ...], \"subErrors\": [{\"question\": \"س1\", \"part\": \"فرع أ أو ب\", \"skill\": \"اسم المهارة\", \"issue\": \"وصف دقيق للخطأ\", \"deducted\": 1}], \"overallNote\": \"ملخص تشخيصي مختصر لنقاط القوة والضعف في ورقة الطالبة\"}";
      const parts = [{ text: prompt }];
      appendImages_(parts, "=== ورقة الامتحان الأصلي (الأسئلة) ===", origImgs, 3);
      appendImages_(parts, "=== نموذج الإجابة (الإجابة النموذجية) ===", modelImgs, 3);
      appendImages_(parts, "=== ورقة حل الطالبة ===", studentImages, 4);
      const result = callGeminiParts_(parts);
      return jsonOutput_({ ok: true, result: result });
    }

    // إجراء الطالبة المسموح: تسليم ورقة العمل المحلولة وتسجيلها فقط (لا يكشف بيانات بقية الطالبات)
    let analysis = payload.analysis || null;
    if (payload.action === "analyzeAndLog" && payload.imageBase64) {
      const ctx = payload.examNotes ? (" مرجع الامتحان/نموذج الإجابة: " + payload.examNotes + ".") : "";
      const stLabel = String(payload.studentName || payload.studentCode || "يا بطلة");
      const prompt = "أنتِ معلمة لغة عربية حنونة ومشجّعة وخبيرة. افحصي صورة ورقة العمل المحلولة للطالبة (" + stLabel + ") في مهارة (" + (payload.skill || "كل الاختبار") + ") مع التركيز الدقيق على الإعراب، الاستخراج، الضبط بالحركات، والإملاء." + ctx +
        " ابدئي بكلمة تشجيعية دافئة تطيّب خاطر الطالبة وترفع معنوياتها وتقدّر جهدها وتحثّها بلطف على المواصلة وعدم الاستسلام (بأسلوب تربوي محبب وإيجابي مهما كانت الدرجة)." +
        " ثم اقترحي 3 إلى 4 أسئلة تدريبية قصيرة لورقة عمل إضافية اختيارية تناسب مستواها (علاجية مبسطة إذا كانت الدرجة أقل من 80، أو إثرائية اختيارية إذا كانت الدرجة 80 فأكثر)." +
        " أعيدي النتيجة بصيغة JSON فقط بهذا الهيكل: " +
        "{\"score\": 85, \"status\": \"مُتقنة أو بحاجة لتدريب إضافي\", \"encouragement\": \"رسالة تشجيعية دافئة ومحفّزة باسم الطالبة من جملتين إلى ثلاث جمل ترفع معنوياتها وتحثها على المواصلة\", \"detectedErrors\": \"وصف واضح ولطيف للأخطاء\", \"explanation\": \"شرح مبسط وودود لسبب الخطأ وكيفية تصويبه\", \"newGaps\": \"أي فجوات أخرى إضافية أو لا توجد فجوات إضافية\", \"extraWorksheetTitle\": \"عنوان مشجّع قصير لورقة العمل الإضافية\", \"extraTasks\": [\"سؤال تدريبي 1\", \"سؤال تدريبي 2\", \"سؤال تدريبي 3\"]}";
      analysis = callGeminiParts_([
        { text: prompt },
        { inlineData: { mimeType: payload.mimeType || "image/jpeg", data: payload.imageBase64 } }
      ]);
    }
    if (!analysis) throw new Error("لم يتم استلام بيانات التحليل.");

    const score = Math.min(100, Math.max(0, Number(analysis.score) || 0));
    const status = analysis.status || (score >= 80 ? "مُتقنة" : "بحاجة لتدريب إضافي");
    const logId = String(payload.logId || ("log_" + new Date().getTime() + "_" + Math.floor(Math.random() * 1000)));
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    const extraTasksArr = Array.isArray(analysis.extraTasks) ? analysis.extraTasks : [];
    const encouragementText = String(analysis.encouragement || "").trim();
    const extraWorksheetTitle = String(analysis.extraWorksheetTitle || "").trim();

    sheet.appendRow([
      nowStr,
      String(payload.studentCode || "طالبة"),
      String(payload.studentName || ""),
      String(payload.skill || "كل الاختبار"),
      score,
      String(status),
      String(analysis.detectedErrors || "—"),
      String(analysis.newGaps || "لا توجد فجوات إضافية"),
      extraTasksArr.join(" | "),
      Number(payload.attempt) || 1,
      String(payload.studentConfirm || "بانتظار التأكيد"),
      "قيد المراجعة",
      logId
    ]);

    return jsonOutput_({
      ok: true,
      logId: logId,
      timestamp: nowStr,
      analysis: {
        score: score,
        status: status,
        encouragement: encouragementText,
        detectedErrors: String(analysis.detectedErrors || "—"),
        explanation: String(analysis.explanation || ""),
        newGaps: String(analysis.newGaps || "لا توجد فجوات إضافية"),
        extraWorksheetTitle: extraWorksheetTitle,
        extraTasks: extraTasksArr
      }
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message });
  }
}

function callGeminiParts_(parts) {
  const apiKey = getApiKey_();
  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODEL + ":generateContent";
  const resp = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    muteHttpExceptions: true,
    payload: JSON.stringify({ contents: [{ parts: parts }] })
  });
  const code = resp.getResponseCode();
  const rawBody = resp.getContentText();
  if (code !== 200) {
    throw new Error("خطأ من Gemini API (HTTP " + code + "): " + rawBody.slice(0, 200));
  }
  const json = JSON.parse(rawBody);
  const text = (json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text) || "";
  const cleaned = text.replace(/```json\s*/gi, "").replace(/```\s*/g, "");
  const match = cleaned.match(/\{[\s\S]*\}/);
  if (!match) throw new Error("تعذّرت قراءة صيغة JSON من استجابة Gemini.");
  return JSON.parse(match[0]);
}
