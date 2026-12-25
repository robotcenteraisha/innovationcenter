// أضف هذا الملف إلى مشروع Apps Script الحالي، ولا تحذف دالة doPost الحالية.
// في أول سطر داخل دالة doPost(e) الحالية، أضف:
// if (e && e.parameter && e.parameter.action === "records") return getBorrowReturnRecords_(e);
//
// ثم احفظ المشروع، وأعد نشر الإصدار الحالي (Deploy > Manage deployments > Edit > New version > Deploy).
// عند الحاجة إلى تقييد السجل بالموظفين، أضف Script Property باسم RECORDS_PIN
// وقيمة سرية قوية، من Project Settings. بدون هذه الخاصية يكون عرض الأسماء متاحًا لمن يعرف رابط الموقع.
// رقم الهاتف لا يتم إرساله إلى واجهة السجلات في الحالتين.

function getBorrowReturnRecords_(e) {
  try {
    const secret = PropertiesService.getScriptProperties().getProperty("RECORDS_PIN");
    if (secret && String(e.parameter.pin || "") !== secret) {
      return borrowRecordJson_({success:false, requiresPin:true, message:"يرجى إدخال رمز الموظفين الصحيح."});
    }
    const spreadsheet = SpreadsheetApp.openById("13z62pVEUI0JoZ6ytVpTXKNroTO3xlX_W-yn52IX4lFI");
    const sheet = spreadsheet.getSheetByName("الورقة1");
    if (!sheet) return borrowRecordJson_({success:false, message:"لم يتم العثور على ورقة السجل."});

    const expected = ["اسم المدرسة","اسم المستعير","رقم الهاتف","اسم الموظف المسلم","تاريخ الاستعارة","الأجهزة المستعارة","اسم المستلم","تاريخ الإرجاع","حالة الاسترجاع"];
    const header = sheet.getRange(1,1,1,9).getDisplayValues()[0].map(v=>v.trim());
    if (expected.some((v,i)=>v!==header[i])) {
      return borrowRecordJson_({success:false,message:"عناوين أعمدة سجل الاستعارة لا تطابق التنسيق المتوقع."});
    }

    const count = sheet.getLastRow()-1;
    if (count <= 0) return borrowRecordJson_({success:true,records:[]});
    const area = sheet.getRange(2,1,count,9);
    const display = area.getDisplayValues();
    const raw = area.getValues();
    const records = [];
    display.forEach((row,i)=>{
      const school=row[0], borrower=row[1], employee=row[3], borrowDate=row[4], items=row[5];
      const receiver=row[6], returnDate=row[7], status=row[8];
      if (employee || borrowDate || items) {
        records.push({type:"borrow",school:school,borrower:borrower,employee:employee,date:borrowDate,items:items,status:"",_order:borrowRecordDate_(raw[i][4]),_row:i});
      }
      if (receiver || returnDate || status) {
        records.push({type:"return",school:school,borrower:borrower,employee:receiver,date:returnDate,items:items,status:status,_order:borrowRecordDate_(raw[i][7]),_row:i});
      }
      // عمود الهاتف row[2] لا يدخل في أي سجل يُعاد إلى المتصفح.
    });
    records.sort((a,b)=>b._order-a._order || b._row-a._row || (a.type==="return"?-1:1));
    return borrowRecordJson_({success:true,records:records.map(r=>({
      type:r.type,school:r.school,borrower:r.borrower,employee:r.employee,date:r.date,items:r.items,status:r.status
    }))});
  } catch (err) {
    console.error(err);
    return borrowRecordJson_({success:false,message:"تعذرت قراءة جدول البيانات. يرجى مراجعة صلاحيات المشروع."});
  }
}

function borrowRecordDate_(value) {
  if (value instanceof Date) return value.getTime();
  const time=Date.parse(String(value||""));
  return isNaN(time)?0:time;
}

function borrowRecordJson_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
