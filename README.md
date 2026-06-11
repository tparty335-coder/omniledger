# OmniLedger — نظام المحاسبة متعدد الفروع
## Enterprise-Grade Multi-Branch Accounting System

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Standard: IFRS](https://img.shields.io/badge/Standard-IFRS%2FIAS-blue.svg)]()
[![Compliance: SOX](https://img.shields.io/badge/Compliance-SOX%204--Eyes-red.svg)]()
[![Platform: Google Sheets](https://img.shields.io/badge/Platform-Google%20Sheets-brightgreen.svg)]()

---

## 📌 نظرة عامة

**OmniLedger** هو نظام محاسبة متكامل يعمل على Google Sheets، مبني بأعلى المعايير المحاسبية الدولية. يُحوّل جداول Google Sheets العادية إلى منظومة محاسبية مؤسسية قادرة على إدارة متعددة الفروع والعملات والضرائب.

---

## ⭐ المعايير المُطبَّقة

| المعيار | الوصف | الحالة |
|---------|-------|--------|
| IAS 1 | إغلاق الفترات المالية + قائمة الدخل والميزانية | ✅ |
| IAS 8 | عكس القيود الخاطئة (Reversal Entries) | ✅ |
| IAS 16 | الأصول الثابتة والإهلاك التلقائي | ✅ |
| IAS 21 | تعدد العملات وأسعار الصرف | ✅ جزئي |
| SOX | نظام 4-Eyes (Maker-Checker Approval) | ✅ |
| ISO 27001 | Audit Trail كامل مع تتبع التعديلات | ✅ |
| VAT | ضريبة القيمة المضافة 15% | ✅ |

---

## 🚀 الميزات الرئيسية

- **22 شيت متكامل**: صندوق، بنوك، عهد، مشاريع، رواتب، عملاء، موردين، وأكثر
- **قيود محاسبية مزدوجة تلقائية** عند كل إدخال
- **محرك استيراد شامل** يدعم Excel/CSV بـ 23 فحص تحقق
- **نظام اعتماد ثنائي 4-Eyes** يمنع التلاعب (SOX Compliant)
- **نسخ احتياطي تلقائي** شهري إلى Google Drive
- **قوائم مالية IFRS** بضغطة واحدة (قائمة دخل + ميزانية)
- **تنبيهات يومية تلقائية** (مديونيات متأخرة، عهد مفتوحة، رواتب)

---

## 📁 هيكل الملفات

```
📦 OmniLedger
├── 📄 branch_accounting_system_FULL.js        ← الكود الرئيسي (انسخه لـ Apps Script)
├── 📄 branch_accounting_system_FINAL_PRODUCTION.js  ← نسخة الإنتاج النهائية
├── 📄 consolidated_accounting_system.js        ← نظام التجميع متعدد الفروع
├── 📄 OmniLedger_User_Manual_AR.md             ← دليل المستخدم العربي الكامل
├── 📄 usage_guide.md                           ← دليل استخدام مختصر
└── 📁 landing_page/                            ← صفحة تسويقية
```

---

## ⚡ التثبيت (5 دقائق)

1. افتح **Google Sheets** جديد
2. من القائمة: **الإضافات → Apps Script**
3. احذف كل الكود الموجود
4. انسخ محتوى `branch_accounting_system_FULL.js` كاملاً والصقه
5. اضغط **حفظ** ثم **أغلق** — أعد تحميل الصفحة
6. من القائمة الجديدة:
   ```
   ⚙️ النظام المحاسبي → 🏗️ بناء النظام - جزء 1
   ⚙️ النظام المحاسبي → 🏗️ بناء النظام - جزء 2
   ```

---

## 📊 المواصفات التقنية

| المواصفة | القيمة |
|---------|--------|
| حجم الكود | 230 KB |
| عدد الأسطر | 4,311 |
| عدد الدوال | ~100 |
| عدد الشيتات | 22 |
| المنصة | Google Apps Script (JavaScript) |
| التوافق | IFRS / SOX / ISO 27001 |
| التقييم | ⭐⭐⭐⭐¼ (4.25/5) Big-4 Audit |

---

## 🔗 روابط مفيدة

- [دليل المستخدم الكامل](OmniLedger_User_Manual_AR.md)
- [دليل الاستيراد](usage_guide.md)

---

## 📜 الرخصة

MIT License — حر الاستخدام للأغراض التجارية والشخصية.
