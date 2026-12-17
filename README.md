# دليل الأدوية المصرية — الحزمة الكاملة بالتحديث التلقائي اليومي

هذه الحزمة جاهزة للرفع مباشرة على **GitHub** لتشغيل الموقع مع تحديث يومي تلقائي لأسعار الأدوية من خدمة «عين الدواء».

## محتويات الحزمة

| المسار | الوظيفة |
|---|---|
| `index.html` | واجهة موقع دليل الأدوية المصرية (يقرأ تلقائيًا من `data/drugs.json` مع دعم البحث بالباركود والمادة الفعالة) |
| `data/egyptian_drug_prices.csv` | قاعدة بيانات الأسعار الرئيسية (27,617 صنف) |
| `data/drugs.json` | النسخة المضغوطة الجاهزة للموقع (تتجدد تلقائيًا مع كل تحديث) |
| `scripts/refresh_from_drugeye.py` | سكربت التحديث المطوّر (يسحب التغييرات من عين الدواء ويحدّث الـ CSV ويولّد الـ JSON بأمان) |
| `scripts/export_competitor_format.py` | تصدير قاعدة الأسعار كاملة إلى إكسل بترتيب 14 عمودًا معروف في السوق (الخلايا غير المعروفة تُترك فارغة) |
| `.github/workflows/update_prices.yml` | ملف التحديث التلقائي اليومي عبر GitHub Actions |

## خطوات التشغيل على GitHub (3 دقائق)

1. **إنشاء مستودع جديد (Repository):**
   - افتح [github.com](https://github.com) واضغط **New repository** وسمّه مثلًا `egyptian-drug-directory` (اجعله **Public** لتشغيل GitHub Pages مجانًا).
2. **رفع ملفات الحزمة:**
   - فك الضغط عن الملف، وارفع كل الملفات والمجلدات (بما فيها مجلد `.github` المخفي) إلى المستودع.
   - *(ملاحظة: لو رفعت من المتصفح قد لا يظهر مجلد `.github` المخفي، فالأفضل الرفع عبر GitHub Desktop أو أوامر `git push`، أو إنشاء ملف `.github/workflows/update_prices.yml` يدويًا داخل المستودع).*
3. **تفعيل الموقع (GitHub Pages):**
   - ادخل على **Settings → Pages**.
   - تحت **Branch** اختر `main` والمجلد `/ (root)` ثم اضغط **Save**.
   - خلال دقيقة سيعطيك GitHub رابط موقعك المباشر.
4. **تفعيل التحديث التلقائي اليومي (GitHub Actions):**
   - ادخل على **Settings → Actions → General**.
   - تحت **Workflow permissions** اختر **Read and write permissions** ثم اضغط **Save**.
   - ادخل على تبويب **Actions** → اختر **Daily Egyptian Drug Prices Update** → اضغط **Run workflow** للتجربة فورًا.
   - بعد ذلك سيعمل التحديث تلقائيًا كل يوم الساعة **6:00 صباحًا بتوقيت القاهرة**.

## التشغيل اليدوي على جهازك (اختياري)

```bash
# تحديث الأسعار من عين الدواء وإعادة بناء drugs.json
python3 scripts/refresh_from_drugeye.py

# توليد drugs.json فقط من ملف CSV بعد أي تعديل يدوي (بدون إنترنت)
python3 scripts/refresh_from_drugeye.py data/egyptian_drug_prices.csv --export-only

# تصدير قاعدة الأسعار كاملة بترتيب أعمدة السوق إلى ملف إكسل (14 عمودًا، يحتاج: pip install openpyxl)
python3 scripts/export_competitor_format.py
```

## الإسناد والتنبيه
- مصدر بيانات الأساس: `mahmoudfalous/eg-drugs` برخصة **CC BY 4.0** مع تحديثات يومية من صفحة تغييرات الأسعار المعلنة في «عين الدواء» (`drugeye.pharorg.com`).
- الأسعار المعروضة هي أسعار جمهور معلنة للاسترشاد فقط؛ يُرجى التحقق النهائي من الصيدلي.
