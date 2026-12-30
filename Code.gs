// كود الجسر الذكي لجدول: سجل المتابعة الحي — المُشخِّص التربوي الذكي
// خطوات الإعداد (مرة واحدة):
// 1) افتحي Google Sheet ← الإضافات (Extensions) ← Apps Script
// 2) الصقي هذا الكود في Code.gs، ثم احفظي المشروع
// 3) أضيفي مفتاح Gemini API في متغير GEMINI_API_KEY أدناه (أو في Project Settings → Script Properties باسم GEMINI_API_KEY)
// 4) شغّلي الدالة setupSheet() مرة واحدة لإنشاء الورقة والعناوين تلقائياً
// 5) اضغطي Deploy ← New deployment ← Web app ← Who has access: Anyone ثم انسخي رابط /exec إلى إعدادات المنصة

const GEMINI_API_KEY = "ضع_مفتاح_GEMINI_API_هنا";
const SHEET_NAME = "سجل_المتابعة_الحي";
const GEMINI_MODEL = "gemini-2.5-flash";

const HEADERS = [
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

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setRightToLeft(true);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight("bold");
    headerRange.setBackground("#0F4C5C");
    headerRange.setFontColor("#FFFFFF");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function setupSheet() {
  const sheet = getOrCreateSheet_();
  Logger.log("تم تجهيز الورقة بنجاح: " + sheet.getName());
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function findRowByLogId_(sheet, logId) {
  if (!logId) return -1;
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const idCol = sheet.getRange(2, 13, lastRow - 1, 1).getValues();
  for (let i = 0; i < idCol.length; i++) {
    if (String(idCol[i][0]).trim() === String(logId).trim()) {
      return i + 2;
    }
  }
  return -1;
}

function doGet(e) {
  try {
    const sheet = getOrCreateSheet_();
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonOutput_({ ok: true, rows: [] });
    }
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
    const sheet = getOrCreateSheet_();

    if (payload.action === "updateConfirm") {
      const targetRow = findRowByLogId_(sheet, payload.logId);
      const rowIndex = targetRow > 0 ? targetRow : (sheet.getLastRow() >= 2 ? sheet.getLastRow() : -1);
      if (rowIndex > 0) {
        sheet.getRange(rowIndex, 11).setValue(String(payload.studentConfirm || "نعم، القراءة صحيحة"));
      }
      return jsonOutput_({ ok: true, updatedRow: rowIndex });
    }

    if (payload.action === "updateTeacherReview") {
      const targetRow = findRowByLogId_(sheet, payload.logId);
      if (targetRow < 0) {
        return jsonOutput_({ ok: false, error: "لم يتم العثور على السجل المطلوب في الجدول." });
      }
      sheet.getRange(targetRow, 12).setValue(String(payload.teacherReview || "قيد المراجعة"));
      return jsonOutput_({ ok: true, updatedRow: targetRow });
    }

    if (payload.action === "ocrScoreBox") {
      if (!payload.imageBase64) throw new Error("لم تُرفق صورة ورقة الامتحان.");
      const result = callGeminiOcr_(
        payload.imageBase64,
        payload.mimeType || "image/jpeg",
        payload.qLabels || ""
      );
      return jsonOutput_({ ok: true, result: result });
    }

    let analysis = payload.analysis || null;
    if (payload.action === "analyzeAndLog" && payload.imageBase64) {
      analysis = callGeminiVision_(
        payload.imageBase64,
        payload.mimeType || "image/jpeg",
        payload.skill || "كل الاختبار"
      );
    }
    if (!analysis) throw new Error("لم يتم استلام بيانات التحليل.");

    const score = Math.min(100, Math.max(0, Number(analysis.score) || 0));
    const status = analysis.status || (score >= 80 ? "مُتقنة" : "بحاجة لتدريب إضافي");
    const logId = String(payload.logId || ("log_" + new Date().getTime() + "_" + Math.floor(Math.random() * 1000)));
    const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
    const extraTasksArr = Array.isArray(analysis.extraTasks) ? analysis.extraTasks : [];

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
        detectedErrors: String(analysis.detectedErrors || "—"),
        explanation: String(analysis.explanation || ""),
        newGaps: String(analysis.newGaps || "لا توجد فجوات إضافية"),
        extraTasks: extraTasksArr
      }
    });
  } catch (err) {
    return jsonOutput_({ ok: false, error: err.message });
  }
}

function callGeminiRequest_(prompt, base64Data, mimeType) {
  const apiKey = getApiKey_();
  const url = "https://generativelanguage.googleapis.com/v1beta/models/" + GEMINI_MODEL + ":generateContent";
  const resp = UrlFetchApp.fetch(url, {
    method: "post",
    contentType: "application/json",
    headers: { "x-goog-api-key": apiKey },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      contents: [{
        parts: [
          { text: prompt },
          { inlineData: { mimeType: mimeType, data: base64Data } }
        ]
      }]
    })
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

function callGeminiVision_(base64Data, mimeType, skill) {
  const prompt = "أنتِ معلمة لغة عربية خبيرة. افحصي صورة ورقة العمل المحلولة هذه في مهارة (" + skill + ") مع التركيز الدقيق على الإعراب، الاستخراج، الضبط بالحركات، والإملاء. " +
    "أعيدي النتيجة بصيغة JSON فقط بدون أي نص إضافي بهذا الهيكل: " +
    "{\"score\": 85, \"status\": \"مُتقنة أو بحاجة لتدريب إضافي\", \"detectedErrors\": \"وصف واضح ودقيق للأخطاء في حل الطالبة\", \"explanation\": \"شرح مبسط وودود لسبب الخطأ وكيفية تصويبه\", \"newGaps\": \"أي فجوات أخرى إضافية ظهرت في الورقة أو لا توجد فجوات إضافية\", \"extraTasks\": [\"سؤال علاجي قصير 1\", \"سؤال علاجي قصير 2\"]}";
  return callGeminiRequest_(prompt, base64Data, mimeType);
}

function callGeminiOcr_(base64Data, mimeType, qLabels) {
  const prompt = "اقرأ اسم الطالبة وعلامات الأسئلة من بوكس العلامات في أعلى ورقة الامتحان. الأسئلة هي: " + qLabels + ". أعد النتيجة بصيغة JSON فقط بهذا الشكل: {\"studentName\": \"...\", \"scores\": [number, ...]}";
  return callGeminiRequest_(prompt, base64Data, mimeType);
}
