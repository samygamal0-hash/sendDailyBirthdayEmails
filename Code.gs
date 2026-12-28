function getApiKey_() {
  return PropertiesService.getScriptProperties().getProperty("BIRTHDAY_API_KEY") || "";
}
function getAdminEmail_() {
  return PropertiesService.getScriptProperties().getProperty("ADMIN_EMAIL") || "";
}

// أدوات قراءة تواريخ الميلاد ورؤوس الأعمدة من أوراق البيانات.
function normalizeBirthdayDate_(value) {
  if (!value) return "";
  if (value instanceof Date && !isNaN(value.getTime())) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  if (typeof value === "number" && value > 20000) {
    const d = new Date(Math.round((value - 25569) * 86400 * 1000));
    if (!isNaN(d.getTime())) return Utilities.formatDate(d, "UTC", "yyyy-MM-dd");
  }
  const raw = String(value).trim();
  let m = raw.match(/^(\\d{4})[\\/-](\\d{1,2})[\\/-](\\d{1,2})$/);
  if (m) return m[1] + "-" + String(m[2]).padStart(2,"0") + "-" + String(m[3]).padStart(2,"0");
  m = raw.match(/^(\\d{1,2})[\\/-](\\d{1,2})[\\/-](\\d{4})$/);
  if (m) return m[3] + "-" + String(m[2]).padStart(2,"0") + "-" + String(m[1]).padStart(2,"0");
  return "";
}

function findColumn_(headers, patterns) {
  return headers.findIndex(h => patterns.some(p => String(h || "").trim().toLowerCase().includes(p)));
}

// 1. دمج العملاء من مصادر النماذج والجلسات وسجل أعياد الميلاد الرئيسي.
function getMergedClients_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet1 = ss.getSheetByName("ردود النموذج 1");
  const sheet4 = ss.getSheetByName("ردود النموذج 4");
  const sessionsSheet = ss.getSheetByName("سجل الجلسات");
  const sessionCounts = {};
  if (sessionsSheet) {
    const sd = sessionsSheet.getDataRange().getValues();
    for (let i=1;i<sd.length;i++) {
      const n=String(sd[i][1]||"").trim();
      if(n) sessionCounts[n]=(sessionCounts[n]||0)+1;
    }
  }
  const rawClients=[];
  if(sheet1) {
    const data=sheet1.getDataRange().getValues();
    for(let i=1;i<data.length;i++) {
      const r=data[i], name=String(r[1]||"").trim();
      if(!name) continue;
      rawClients.push({source:"ردود النموذج 1",name,whatsapp:String(r[3]||r[2]||"").trim(),dob:normalizeBirthdayDate_(r[4]),email:String(r[9]||"").trim(),sessions:sessionCounts[name]||0});
    }
  }
  if(sheet4) {
    const data=sheet4.getDataRange().getValues();
    for(let i=1;i<data.length;i++) {
      const r=data[i], name=String(r[1]||"").trim();
      if(!name) continue;
      rawClients.push({source:"ردود النموذج 4",name,whatsapp:String(r[3]||"").trim(),dob:"",email:String(r[2]||"").trim(),sessions:sessionCounts[name]||0});
    }
  }

  // قراءة ورقة سجل أعياد الميلاد إن كانت موجودة، حتى لو كان عنوان الأعمدة في الصف الثاني.
  const masterNames=["أعياد الميلاد","سجل أعياد الميلاد","سجل أعياد الميلاد المستخرج"];
  let master=null;
  for(const nm of masterNames){ master=ss.getSheetByName(nm); if(master) break; }
  if(master && master.getLastRow()>1) {
    const values=master.getDataRange().getValues();
    let hr=-1, headers=[];
    for(let i=0;i<Math.min(values.length,5);i++){
      const row=values[i].map(v=>String(v||"").trim());
      if(row.some(v=>v.includes("الاسم بالكامل")) && row.some(v=>v.includes("تاريخ الميلاد"))){hr=i;headers=row;break;}
    }
    if(hr>=0) {
      const ni=findColumn_(headers,["الاسم بالكامل","الاسم"]);
      const di=findColumn_(headers,["تاريخ الميلاد"]);
      const wi=findColumn_(headers,["واتساب","الهاتف"]);
      const ei=findColumn_(headers,["البريد الإلكتروني","البريد الالكتروني","email"]);
      const si=findColumn_(headers,["مصدر البيانات"]);
      for(let i=hr+1;i<values.length;i++){
        const r=values[i], name=String(r[ni]||"").trim();
        if(!name) continue;
        rawClients.push({source:(si>=0?String(r[si]||"سجل أعياد الميلاد"):"سجل أعياد الميلاد"),name,whatsapp:wi>=0?String(r[wi]||"").trim():"",dob:di>=0?normalizeBirthdayDate_(r[di]):"",email:ei>=0?String(r[ei]||"").trim():"",sessions:sessionCounts[name]||0});
      }
    }
  }

  const map=new Map();
  rawClients.forEach(c=>{
    const key=c.name.replace(/\\s+/g," ").toLowerCase();
    if(!map.has(key)){map.set(key,c);return;}
    const old=map.get(key);
    if(!old.email&&c.email) old.email=c.email;
    if(!old.whatsapp&&c.whatsapp) old.whatsapp=c.whatsapp;
    if(!old.dob&&c.dob) old.dob=c.dob;
    if(c.sessions) old.sessions=c.sessions;
    if(c.source==="سجل أعياد الميلاد" && old.source!=="ردود النموذج 1") old.source=c.source;
  });
  return Array.from(map.values());
}

// قاعدة مستقلة تمامًا للأصدقاء والأقارب.
function getFriendsSheet_() {
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  let sh=ss.getSheetByName("أعياد ميلاد الأصدقاء");
  if(!sh){ sh=ss.insertSheet("أعياد ميلاد الأصدقاء"); sh.appendRow(["ID","الاسم","العلاقة","تاريخ الميلاد","واتساب","رابط فيسبوك","رابط ماسنجر","ملاحظات","تاريخ الإضافة","آخر تحديث"]); }
  return sh;
}
function getFriends_() {
  const sh=getFriendsSheet_(), v=sh.getDataRange().getValues(), out=[];
  for(let i=1;i<v.length;i++){
    if(!v[i][0] && !v[i][1]) continue;
    out.push({id:String(v[i][0]||""),name:String(v[i][1]||""),relation:String(v[i][2]||""),dob:normalizeBirthdayDate_(v[i][3]),whatsapp:String(v[i][4]||""),facebook:String(v[i][5]||""),messenger:String(v[i][6]||""),notes:String(v[i][7]||"")});
  }
  return out;
}
function saveFriend_(body, isUpdate) {
  const name=String(body.name||"").trim();
  if(!name) throw new Error("اسم الشخص مطلوب.");
  const sh=getFriendsSheet_(), data=sh.getDataRange().getValues();
  const id=isUpdate?String(body.id||""):"";
  let row=-1;
  if(isUpdate){for(let i=1;i<data.length;i++) if(String(data[i][0])===id){row=i+1;break;} if(row<0) throw new Error("لم يتم العثور على سجل الصديق المطلوب.");}
  const now=new Date(), dob=normalizeBirthdayDate_(body.dob);
  const record=[isUpdate?id:Utilities.getUuid(),name,String(body.relation||"").trim(),dob,String(body.whatsapp||"").trim(),String(body.facebook||"").trim(),String(body.messenger||"").trim(),String(body.notes||"").trim(),isUpdate?(data[row-1][8]||now):now,now];
  if(row>0) sh.getRange(row,1,1,record.length).setValues([record]); else sh.appendRow(record);
  return {success:true,friend:{id:record[0],name,relation:record[2],dob,whatsapp:record[4],facebook:record[5],messenger:record[6],notes:record[7]}};
}
function deleteFriend_(id) {
  const sh=getFriendsSheet_(), data=sh.getDataRange().getValues();
  for(let i=1;i<data.length;i++) if(String(data[i][0])===String(id)){sh.deleteRow(i+1);return {success:true};}
  throw new Error("لم يتم العثور على سجل الصديق المطلوب.");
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
      return jsonResponse({ clients: getMergedClients_(), friends: getFriends_() });
    }
    if (body.action === "friends_add") return jsonResponse(saveFriend_(body, false));
    if (body.action === "friends_update") return jsonResponse(saveFriend_(body, true));
    if (body.action === "friends_delete") return jsonResponse(deleteFriend_(body.id));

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
