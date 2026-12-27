function getApiKey_() {
  return PropertiesService.getScriptProperties().getProperty("BIRTHDAY_API_KEY") || "";
}
function getAdminEmail_() {
  return PropertiesService.getScriptProperties().getProperty("ADMIN_EMAIL") || "";
}

// 1. دالة جلب ودمج بيانات العملاء من الشيت
function getMergedClients_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet1 = ss.getSheetByName("ردود النموذج 1");
  const sheet4 = ss.getSheetByName("ردود النموذج 4");
  const sessionsSheet = ss.getSheetByName("سجل الجلسات");

  const sessionCounts = {};
  if (sessionsSheet) {
    const sData = sessionsSheet.getDataRange().getValues();
    for (let i = 1; i < sData.length; i++) {
      const clientName = String(sData[i][1] || "").trim();
      if (clientName) {
        sessionCounts[clientName] = (sessionCounts[clientName] || 0) + 1;
      }
    }
  }

  const rawClients = [];

  if (sheet1) {
    const data1 = sheet1.getDataRange().getValues();
    for (let i = 1; i < data1.length; i++) {
      const row = data1[i];
      const name = String(row[1] || "").trim();
      if (!name) continue;

      let dobStr = "";
      if (row[4] instanceof Date) {
        dobStr = Utilities.formatDate(row[4], Session.getScriptTimeZone(), "yyyy-MM-dd");
      } else if (row[4]) {
        dobStr = String(row[4]).trim().replace(/\//g, "-");
      }

      rawClients.push({
        source: "ردود النموذج 1",
        name: name,
        whatsapp: String(row[3] || row[2] || "").trim(),
        dob: dobStr,
        email: String(row[9] || "").trim(),
        sessions: sessionCounts[name] || 0
      });
    }
  }

  if (sheet4) {
    const data4 = sheet4.getDataRange().getValues();
    for (let i = 1; i < data4.length; i++) {
      const row = data4[i];
      const name = String(row[1] || "").trim();
      if (!name) continue;

      rawClients.push({
        source: "ردود النموذج 4",
        name: name,
        whatsapp: String(row[3] || "").trim(),
        dob: "",
        email: String(row[2] || "").trim(),
        sessions: sessionCounts[name] || 0
      });
    }
  }

  const map = new Map();
  rawClients.forEach((c) => {
    const key = c.name.replace(/\s+/g, " ").toLowerCase();
    if (!map.has(key)) {
      map.set(key, c);
    } else {
      const existing = map.get(key);
      if (!existing.email && c.email) existing.email = c.email;
      if (!existing.whatsapp && c.whatsapp) existing.whatsapp = c.whatsapp;
      if (!existing.dob && c.dob) {
        existing.dob = c.dob;
        existing.source = c.source;
      }
    }
  });

  return Array.from(map.values());
}

// 2. الدالة الأوتوماتيكية اليومية لإرسال تهاني أعياد الميلاد عبر الإيميل مباشرة
function sendDailyBirthdayEmails() {
  const today = new Date();
  const todayMonth = today.getMonth() + 1;
  const todayDay = today.getDate();
  const currentYear = today.getFullYear();

  const props = PropertiesService.getScriptProperties();
  const clients = getMergedClients_();
  const todayBirthdays = [];

  clients.forEach((c) => {
    if (!c.dob) return;
    const parts = c.dob.split("-").map(Number);
    if (parts.length < 3) return;

    const m = parts[1];
    const d = parts[2];

    if (m === todayMonth && d === todayDay) {
      const firstName = c.name.split(" ")[0] || c.name;
      const sentKey = `SENT_${currentYear}_${c.name}`;
      const alreadySent = props.getProperty(sentKey);

      let status = "لا يوجد إيميل مسجل";
      if (c.email && c.email.includes("@")) {
        if (!alreadySent) {
          const subject = `عيد ميلاد سعيد يا ${firstName}! 🎉`;
          const body = `أهلاً ${firstName}،\n\nكل سنة وأنت طيب وبخير 🎂✨\nنتمنى لك عاماً جديداً مليئاً بالسعادة والنجاح والصحة النفسية.\n\nيسعدنا دائماً تواصلك معنا!`;

          MailApp.sendEmail({
            to: c.email,
            subject: subject,
            body: body
          });

          props.setProperty(sentKey, "true");
          status = `تم إرسال التهنئة تلقائياً إلى (${c.email}) ✅`;
        } else {
          status = `تم الإرسال مسبقاً اليوم إلى (${c.email})`;
        }
      }

      // تجهيز رابط واتساب احتياطي لك
      let waDigits = String(c.whatsapp || "").replace(/\D/g, "");
      if (waDigits.startsWith("01") && waDigits.length === 11) waDigits = "2" + waDigits;
      const waMsg = encodeURIComponent(`كل سنة وأنت طيب وبخير يا ${firstName} 🎂✨ نتمنى لك عاماً مليئاً بالسعادة والصحة النفسية.`);
      const waUrl = waDigits ? `https://wa.me/${waDigits}?text=${waMsg}` : "لا يوجد رقم واتساب";

      todayBirthdays.push(`• ${c.name}\n  الحالة: ${status}\n  واتساب سريع: ${waUrl}`);
    }
  });

  // إرسال تقرير يومي لبريدك الشخصي إذا كان هناك أعياد ميلاد اليوم
  const adminEmail = getAdminEmail_();
  if (todayBirthdays.length > 0 && adminEmail) {
    MailApp.sendEmail({
      to: adminEmail,
      subject: `🎂 تنبيه أعياد ميلاد اليوم (${todayBirthdays.length} عميل)`,
      body: `صباح الخير،\n\nإليك قائمة العملاء الذين يوافق عيد ميلادهم اليوم:\n\n${todayBirthdays.join("\n\n")}\n\n— نظام المعايدة الآلي`
    });
  }
}

// 3. دوال الاتصال بلوحة GitHub (index.html)
function doGet() {
  // لا نقبل مفاتيح الحماية عبر URL حتى لا تظهر في سجل المتصفح أو سجلات الطلبات.
  return jsonResponse({ error: "استخدم طريقة POST لتسجيل الدخول." });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const configuredKey = getApiKey_();
    if (!configuredKey || body.key !== configuredKey) {
      return jsonResponse({ error: "بيانات الدخول غير صحيحة أو لم يتم إعداد مفتاح الحماية." });
    }

    if (body.action === "get") {
      return jsonResponse({ clients: getMergedClients_() });
    }

    if (body.action === "add") {
      const ss = SpreadsheetApp.getActiveSpreadsheet();
      const sheet1 = ss.getSheetByName("ردود النموذج 1");
      sheet1.appendRow([
        new Date(),
        body.name || "",
        body.whatsapp || "",
        body.whatsapp || "",
        body.dob || "",
        "",
        "مصري",
        "",
        "",
        body.email || ""
      ]);
      return jsonResponse({ success: true });
    }
    return jsonResponse({ error: "إجراء غير معروف" });
  } catch (err) {
    return jsonResponse({ error: err.toString() });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
