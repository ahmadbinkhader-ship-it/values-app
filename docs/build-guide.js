const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
  BorderStyle, AlignmentType, LevelFormat, Footer, PageNumber, HeadingLevel,
} = require("/home/claude/.npm-global/lib/node_modules/docx");

const FONT = "Arial";
const ACCENT = "0F5A46";
const W = 9638; // content width in DXA (A4, 0.79in margins)

// ---------- inline rich text: **bold**, `code` ----------
function runs(text, o = {}) {
  const parts = text.split(/(\*\*[^*]+\*\*|`[^`]+`)/g).filter(Boolean);
  return parts.map((s) => {
    if (s.startsWith("**")) {
      return new TextRun({ text: s.slice(2, -2), font: FONT, rightToLeft: true, bold: true, boldComplexScript: true, size: o.size || 22, sizeComplexScript: true, color: o.color });
    }
    if (s.startsWith("`")) {
      return new TextRun({ text: s.slice(1, -1), font: "Consolas", rightToLeft: false, size: (o.size || 22) - 2, shading: { type: ShadingType.CLEAR, fill: "EEF2F1" }, color: "0B3D2F" });
    }
    return new TextRun({ text: s, font: FONT, rightToLeft: true, bold: o.bold, boldComplexScript: o.bold, italics: o.italics, size: o.size || 22, sizeComplexScript: true, color: o.color });
  });
}

const numCfg = [
  {
    reference: "bul",
    levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.START, style: { paragraph: { indent: { start: 540, hanging: 270 } } } },
             { level: 1, format: LevelFormat.BULLET, text: "–", alignment: AlignmentType.START, style: { paragraph: { indent: { start: 1000, hanging: 270 } } } }],
  },
];
let stepCount = 0;

const p = (t, o = {}) => new Paragraph({ bidirectional: true, spacing: { after: o.after ?? 110, line: 300 }, keepNext: o.keepNext, children: runs(t, o) });
const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, bidirectional: true, children: [new TextRun({ text: t, font: FONT, rightToLeft: true })] });
const h2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, bidirectional: true, children: [new TextRun({ text: t, font: FONT, rightToLeft: true })] });
const h3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, bidirectional: true, children: [new TextRun({ text: t, font: FONT, rightToLeft: true })] });
const bullet = (t, lvl = 0) => new Paragraph({ bidirectional: true, numbering: { reference: "bul", level: lvl }, spacing: { after: 70, line: 290 }, children: runs(t) });
const bullets = (arr) => arr.map((t) => (Array.isArray(t) ? bullet(t[0], 1) : bullet(t)));
function steps(arr) {
  const ref = "st" + stepCount++;
  numCfg.push({ reference: ref, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.START, style: { paragraph: { indent: { start: 560, hanging: 360 } }, run: { bold: true, color: ACCENT } } }] });
  return arr.map((t) => new Paragraph({ bidirectional: true, numbering: { reference: ref, level: 0 }, spacing: { after: 80, line: 295 }, children: runs(t) }));
}
const border = { style: BorderStyle.SINGLE, size: 4, color: "B8C4C0", space: 6 };
const code = (lines) =>
  lines.map((t) => new Paragraph({
    bidirectional: false, alignment: AlignmentType.LEFT,
    spacing: { after: 0, line: 276 },
    shading: { type: ShadingType.CLEAR, fill: "F3F6F5" },
    border: { top: border, bottom: border, left: border, right: border },
    indent: { left: 120, right: 120 },
    children: [new TextRun({ text: t, font: "Consolas", size: 19, rightToLeft: false })],
  })).concat([new Paragraph({ spacing: { after: 120 }, children: [] })]);
const callout = (t, fill = "FFF6DD", bar = "D9A400") =>
  new Paragraph({
    bidirectional: true, spacing: { before: 60, after: 140, line: 295 },
    shading: { type: ShadingType.CLEAR, fill },
    border: { right: { style: BorderStyle.SINGLE, size: 24, color: bar, space: 8 } },
    indent: { start: 120, end: 120 },
    children: runs(t),
  });
const tip = (t) => callout("**تنبيه:** " + t);
const good = (t) => callout("**قاعدة ذهبية:** " + t, "E8F5EF", ACCENT);

function table(headers, rows, widths) {
  const cb = { style: BorderStyle.SINGLE, size: 4, color: "C7D0CD" };
  const borders = { top: cb, bottom: cb, left: cb, right: cb };
  const mk = (txt, wdt, head) =>
    new TableCell({
      width: { size: wdt, type: WidthType.DXA }, borders,
      shading: head ? { type: ShadingType.CLEAR, fill: ACCENT } : undefined,
      margins: { top: 70, bottom: 70, left: 100, right: 100 },
      children: [new Paragraph({ bidirectional: true, spacing: { after: 0, line: 270 }, children: runs(txt, head ? { bold: true, color: "FFFFFF", size: 20 } : { size: 20 }) })],
    });
  return [new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: widths, visuallyRightToLeft: true,
    rows: [new TableRow({ tableHeader: true, children: headers.map((h, i) => mk(h, widths[i], true)) }),
      ...rows.map((r) => new TableRow({ cantSplit: true, children: r.map((c, i) => mk(c, widths[i], false)) }))],
  }), new Paragraph({ spacing: { after: 140 }, children: [] })];
}

// ================= CONTENT =================
const C = [];
const add = (...x) => x.forEach((e) => (Array.isArray(e) ? C.push(...e) : C.push(e)));

add(
  new Paragraph({ bidirectional: true, spacing: { before: 400, after: 120 }, children: [new TextRun({ text: "دليل نشر تطبيق على متجر Microsoft Store", font: FONT, rightToLeft: true, bold: true, boldComplexScript: true, size: 44, sizeComplexScript: true, color: ACCENT })] }),
  new Paragraph({ bidirectional: true, spacing: { after: 100 }, children: [new TextRun({ text: "من الفكرة إلى الاعتماد — خطوة بخطوة، بالتفصيل", font: FONT, rightToLeft: true, size: 28, sizeComplexScript: true, color: "444444" })] }),
  p("مبني حرفياً على تجربة نشر تطبيق «بناء القيم والأخلاق العالية» (10 ديسمبر 2026)، ويصلح لكل تطبيقاتك القادمة المبنية بنفس الأسلوب: Electron + ملف HTML وملف بيانات.", { color: "555555" }),
  p("إعداد: م. أحمد خضر عريقات", { color: "555555", after: 240 }),

  h1("1 — ما هذا الدليل وكيف تستعمله"),
  p("كل مرحلة فيه تحتوي: **ماذا تفعل** و**أين تضغط** و**ماذا تكتب** و**ما الذي قد يخطئ**. الأسماء بالإنجليزية كما تظهر لك في Partner Center وGitHub تماماً، فابحث عنها بنفس الكتابة. الأخطاء التي واجهتنا فعلاً مذكورة في فصل «استكشاف الأخطاء» مع حلها."),
  p("المسار العام باختصار:"),
  ...table(["#", "المرحلة", "من ينفذها", "النتيجة"], [
    ["1", "تجهيز نسخة المتجر من التطبيق (تعمل دون إنترنت)", "Claude", "مجلد التطبيق: index.html وdata.js والخطوط والأيقونات"],
    ["2", "رفع الكود إلى GitHub", "Claude", "مستودع عام للتطبيق"],
    ["3", "حجز الاسم وإنشاء المنتج في Partner Center", "أنت", "Product ID وبيانات Product identity"],
    ["4", "بناء الحزمة .appx بـ GitHub Actions", "أنت تشغّل وClaude يجهّز الملف", "ملف appx جاهز للرفع"],
    ["5", "صفحة سياسة الخصوصية (GitHub Pages)", "Claude يكتب وأنت تفعّل", "رابط privacy.html يعمل"],
    ["6", "تعبئة أقسام الإرسال الستة", "أنت بإرشاد Claude", "ستة أقسام Complete"],
    ["7", "Submit for certification", "أنت وحدك", "الحالة In certification"],
    ["8", "المراجعة والنشر", "Microsoft", "التطبيق في المتجر"],
  ], [500, 3900, 2200, 3038]),

  h2("قواعد ذهبية تعلمناها من التجربة"),
  ...bullets([
    "استعمل **الحساب الشخصي** لـ Partner Center. لا تستعمل حساب عمل JPRC أبداً.",
    "على جهاز Dell ذي الذاكرة المحدودة: **تبويب Chrome واحد فقط** أثناء العمل. الجهاز علق مرة عندما فتحنا تبويبات كثيرة.",
    "لا تضغط **Join a program** ولا Enroll إن ظهرت لك صفحة تسجيل. ارجع بالسهم للخلف.",
    "لا تلصق رابطاً فوق تبويب Partner Center. افتح تبويباً جديداً (Ctrl+T). وإن حدث، ارجع بـ Alt+السهم الأيسر.",
    "اضغط **Save** في كل قسم قبل الانتقال لغيره.",
    "**لا يضغط أحد غيرك** Submit for certification ولا يقبل شروط IARC أو أي شروط قانونية. هذه قراراتك أنت.",
    "لا ترسل كلمات المرور لأي أحد، ولا لـ Claude.",
    "صوّر الشاشة من قرب وبثبات (الصور المهزوزة لا تُقرأ).",
  ]),

  // ---------------- Stage 1
  h1("2 — المرحلة 1 — تجهيز نسخة المتجر من التطبيق"),
  p("المتجر يتطلب تطبيقاً مستقراً، لا يعتمد على موارد خارجية، وبلا أي تواصل مع خدمات غير معلنة. لذلك نحول التطبيق إلى «نسخة المتجر» (Store edition):"),
  ...steps([
    "**الخطوط محلية:** أزل رابط Google Fonts، وضمّن الخطوط (Tajawal وReem Kufi وAmiri بصيغة woff2 من Fontsource، ترخيص SIL OFL) في مجلد fonts وملف `fonts.css`، وأرفق ملفات الترخيص LICENSE.",
    "**سياسة أمان المحتوى (CSP):** أضف في رأس index.html هذا السطر:",
  ]),
  ...code(["<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'self'; img-src 'self' data:; style-src 'self' 'unsafe-inline'; script-src 'self' 'unsafe-inline'; font-src 'self'\">"]),
  ...steps([
    "**أزل كل ما يخص بيئة Claude:** مثل `claude.use(...)` وأزرار التثبيت وروابط التنزيل المعتمدة على Claude. اجعل التنزيل والطباعة بمتصفح عادي (`Blob` + رابط تنزيل، و`window.print()`).",
    "**الأيقونات والـ manifest:** `icon-192.png` و`icon-512.png` و`icon-maskable-512.png` و`manifest.webmanifest`.",
    "**صفحة الخصوصية:** `privacy.html` ثنائية اللغة (عربي/إنجليزي) تنص على أن التطبيق يعمل دون إنترنت ولا يجمع بيانات ولا فيه إعلانات، وفيها رابط للدعم.",
    "**الفحص قبل المتابعة:** فحص صياغة JavaScript بـ `node --check`، وتصفح كل الصفحات بـ Playwright للتأكد من عدم وجود أخطاء ومن تحميل الخطوط.",
    "**فحص الجودة بـ desloppify** (تفضيلك الدائم لكل تطبيقاتك): نتيجة هذا التطبيق 100/100 للمقياس الآلي، وبقيت مراجعة حكمية لم تُشغَّل (`desloppify review --prepare`).",
    "**الإهداء:** يبقى ظاهراً في التطبيق: صدقة جارية لروح الحاجة سليمة محمود عريقات، مجاني، يرجى عدم بيعه، إعداد م. أحمد خضر عريقات.",
  ]),

  // ---------------- Stage 2
  h1("3 — المرحلة 2 — مستودع GitHub"),
  ...steps([
    "أنشئ مستودعاً **عاماً** (Public) باسم قصير بالإنجليزية (مثال: `values-app`) في حسابك `ahmadbinkhader-ship-it`.",
    "ضع فيه: `index.html` و`data.js` و`fonts.css` و`fonts/` و`manifest.webmanifest` والأيقونات و`privacy.html` و`README` و`.nojekyll`.",
    "ضع مجلد `desktop/` (ملف `package.json` و`main.js` وصور الأيقونات) ومجلد `.github/workflows/` فيه ملف الـ workflow.",
    "يرفع Claude الكود عبر اتصال GitHub (صلاحية push). لا حاجة لأي أمر منك.",
  ]),
  tip("أداة `gh` في بيئة Claude لا تعمل لأن رمز الدخول غير صالح. الرفع يتم بـ `git push` عبر الاتصال المربوط، وهذا يكفي."),

  h2("إعدادات desktop/package.json الحرجة"),
  ...bullets([
    "`productName`: الاسم المعروض (يجوز أن يكون عربياً).",
    "`appx.applicationId`: **اسم إنجليزي بلا مسافات وبحروف وأرقام فقط** (مثال: `ValuesApp`). هذا سبب فشل أول بناء لنا.",
    "`win.executableName`: اسم إنجليزي بسيط كذلك (`ValuesApp`).",
    "`appx.publisher` و`publisherDisplayName` و`identityName`: تُستبدل بقيم Product identity من Partner Center (المرحلة 4).",
    "`appx.languages`: `ar-JO` و`en-US` (هذه اللغات هي التي ستظهر في Store listings).",
    "`artifactName`: `ValuesApp-${version}.${ext}`.",
  ]),

  // ---------------- Stage 3
  h1("4 — المرحلة 3 — إنشاء المنتج وحجز الاسم"),
  ...steps([
    "افتح **partner.microsoft.com/en-us/dashboard** وسجل الدخول بحسابك الشخصي (أنت من يكتب كلمة المرور).",
    "من القائمة اليسرى: **Apps and games**.",
    "اضغط **New product** ثم اختر النوع **MSIX or PWA app**.",
    "اكتب اسم التطبيق (مثال: «بناء القيم والأخلاق العالية») واضغط **Check availability** ثم **Reserve product name**.",
    "افتح المنتج الجديد (يظهر بحالة In draft). إن ظهر لك **Start submission** فهذا يعني أن الحجز تم.",
    "من القائمة اليسرى، تحت **Product management** اضغط **Product identity**.",
    "انسخ ثلاث قيم (سنحتاجها في المرحلة 4): **Package/Identity/Name** و**Package/Identity/Publisher** و**Package/Properties/PublisherDisplayName**.",
  ]),
  p("قيم تطبيق «بناء القيم» كمثال (لكل تطبيق قيمه الخاصة، فلا تنسخ هذه لتطبيق آخر):"),
  ...table(["الحقل", "القيمة"], [
    ["Product ID", "9N4SXT1NVKK8"],
    ["Package/Identity/Name", "AboKhader.1368562CD67F3"],
    ["Package/Identity/Publisher", "CN=6F7DEFF2-4122-4064-9EA1-202916C5918B"],
    ["PublisherDisplayName", "Abo Khader"],
    ["Package family name", "AboKhader.1368562CD67F3_1mb65y18v25qj"],
  ], [3200, 6438]),
  tip("نسخ Package/Identity/Name بحرف خاطئ يجعل الرفع يفشل في Packages. انسخ بالفأرة (Ctrl+C) ولا تكتب بيدك."),

  // ---------------- Stage 4
  h1("5 — المرحلة 4 — بناء الحزمة .appx عبر GitHub Actions"),
  p("الحزمة تُبنى على خوادم GitHub (نظام Windows)، فلا تحتاج لتثبيت شيء على جهازك."),
  ...steps([
    "افتح المستودع على GitHub ثم تبويب **Actions**.",
    "اختر الـ workflow المسمى **Build Windows Store package** (ملف `windows-store.yml`) من القائمة اليسرى.",
    "اضغط **Run workflow** واملأ ثلاث خانات: `identity_name` = قيمة Package/Identity/Name، و`publisher` = قيمة Package/Identity/Publisher، و`version` = `1.0.0` (للإصدارات اللاحقة ارفعه دائماً: 1.0.1 ثم 1.0.2...).",
    "اضغط **Run workflow** الأخضر وانتظر حوالي دقيقتين حتى تظهر علامة النجاح الخضراء.",
    "افتح التشغيل (Run) ونزّل الـ Artifact المسمى `values-app-windows` من أسفل الصفحة (Artifacts)، ثم فك ضغطه.",
    "ستجد داخله ملفين: **ملف .appx** (أيقونته صفراء، وهو المطلوب) وملف **.exe** (للتثبيت المباشر خارج المتجر، لا ترفعه).",
  ]),
  callout("إن فشل البناء بالرسالة «AppX Application.Id can not be consists of alpha-numeric and period» فالسبب اسم عربي في `applicationId` أو `executableName`. اجعلهما إنجليزيين وأعد التشغيل.", "FDECEC", "C0392B"),

  // ---------------- Stage 5
  h1("6 — المرحلة 5 — صفحة سياسة الخصوصية (GitHub Pages)"),
  p("Partner Center يشترط رابطاً لسياسة الخصوصية (لأن الحزمة تستعمل صلاحية runFullTrust). نستعمل GitHub Pages مجاناً:"),
  ...steps([
    "في المستودع: **Settings** ثم **Pages** من القائمة اليسرى.",
    "تحت **Build and deployment** اجعل **Source** = **Deploy from a branch**.",
    "في **Branch** اختر **main** والمجلد **/ (root)** ثم **Save**.",
    "انتظر دقيقة إلى دقيقتين حتى تظهر رسالة أن الموقع منشور.",
    "افتح الرابط في تبويب جديد وتأكد أن الصفحة تظهر بالعربية والإنجليزية. شكل الرابط:",
  ]),
  ...code(["https://ahmadbinkhader-ship-it.github.io/<repo-name>/privacy.html"]),

  // ---------------- Stage 6
  h1("7 — المرحلة 6 — تعبئة أقسام الإرسال الستة"),
  p("افتح المنتج في Partner Center ثم **Application overview**. ستجد تحت **Submission 1** ستة أقسام. أكمل كلاً منها بالترتيب الآتي، واضغط **Save** بعد كل قسم ثم ارجع إلى **Application overview**. القسم المكتمل تظهر عنده كلمة **Complete** الخضراء."),

  h2("قسم 7.1: Pricing and availability"),
  ...steps([
    "**Markets:** اترك **All worldwide markets** (Recommended)، وأبقِ مربع «Make my product available in any future market…» مؤشراً.",
    "**Visibility:** **Public audience**.",
    "**Discoverability:** «Make this product available and discoverable in the Microsoft Store».",
    "**Schedule:** اتركه كما هو.",
    "انزل إلى **Pricing ← Market groups ← Default**. في **Base price** اضغط **Currency** واختر **USD - United States** (القائمة مرتبة بالدول، فاكتب `USD - United States` داخل الخانة لتصل إليه بسرعة).",
    "بعد اختيار العملة تتفعل خانة **Retail price**: اجعلها **Free** (أول خيار)، أو اكتب `0` فتصير `$ 0`. اضغط **Tab** للخروج من الخانة.",
    "لا تضغط **Schedule price change(s)** ولا **Create new market group**.",
    "**Save** ثم **Application overview**.",
  ]),
  tip("إن كانت خانة Retail price رمادية فالعملة لم تُختر بعد. وإن بقي تحذير «You must configure a price» فالسعر لم يُحفظ."),

  h2("قسم 7.2: Properties"),
  ...steps([
    "**Category:** `Education`، **Subcategory:** `Books + reference`. اترك الفئة الثانوية فارغة.",
    "**سؤال الخصوصية** (Does this product access, collect, or transmit personal information?): اختر **Yes, my product uses personal information** ثم اترك **Provide privacy policy URL** مؤشراً.",
    "ألصق في **Privacy policy URL** رابط صفحة الخصوصية من المرحلة 5.",
    "**Support info** اختياري: يمكنك وضع رابط المستودع في Website.",
    "**Save**.",
  ]),
  tip("لا تختر «No» في سؤال الخصوصية: يختفي معها حقل الرابط، مع أن الصفحة تنص على أنه مطلوب بسبب صلاحيات الحزمة. اختيار Yes مع سياسة تقول إنك لا تجمع بيانات آمن ومقبول."),

  h2("قسم 7.3: Age ratings"),
  ...steps([
    "اختر **I'm ready to complete the International Age Rating Coalition (IARC) questionnaire**.",
    "**App Type:** اختر **All Other App Types** (ليس Game وليس Social or Communication).",
    "أجب عن أسئلة المحتوى كلها بـ **No** (عنف، جنس، لغة نابية، مخدرات، مقامرة، تفاعل مع غرباء…).",
    "في الأقسام الأخيرة: Age-Restricted Products = No، مشاركة الموقع = No، شراء سلع رقمية = No، مكافآت نقدية/NFT = No، متصفح أو محرك بحث = No.",
    "**Is the app primarily a news or educational product?** = **Yes** (التطبيق تعليمي).",
    "**ratings board / physical media** = No.",
    "اضغط **Preview ratings**. نتيجة تطبيقنا: IARC **3+** وESRB **Everyone** وPEGI **3** وUSK **0** وMicrosoft **3**.",
    "في أسفل المعاينة مربع «I hereby agree to the IARC Terms of Use…». **اقرأ الشروط وأشّر المربع بنفسك** ثم **Save/Submit**.",
  ]),
  p("ملاحظة: Microsoft تشارك اسم الناشر وبريدك مع IARC لأغراض المراسلة، وستصلك رسالة تأكيد التصنيف بعد النشر."),

  h2("قسم 7.4: Packages"),
  ...steps([
    "اضغط **Browse your files** (أو اسحب الملف) واختر ملف **.appx** ذا الأيقونة الصفراء (مثال: `ValuesApp-1.0.0.appx`).",
    "انتظر حتى تظهر حالة **Validated** و**Complete**. حجم الملف في تجربتنا حوالي 113 MB.",
    "سيظهر تحذير عن **runFullTrust**. هذا متوقع لكل تطبيقات Electron (كما في Noor Al-Aqsa وFootStars) ويُعالج بنص التبرير في Submission options.",
    "**Save**.",
  ]),

  h2("قسم 7.5: Store listings"),
  p("ستجد لغتين من لغات الحزمة: **Arabic (Jordan)** و**English (United States)**، وكلتاهما Incomplete في البداية. لا تضغط Remove ولا «Manage additional languages». افتح كل لغة واملأ:"),
  ...table(["الخانة", "ماذا تضع"], [
    ["Description (مطلوب)", "الوصف الطويل (قوالب في الفصل 11). حتى حوالي 10,000 حرف."],
    ["What's new in this version", "اتركه فارغاً في أول إصدار (الصفحة نفسها تقول ذلك)."],
    ["Product features", "اختياري، اتركه فارغاً."],
    ["Screenshots", "اضغط Browse your files ثم Ctrl+A لتحديد اللقطات الست (1920×1080 PNG) ثم Open."],
    ["Store logos ← 1:1 logo", "ملف logo-300x300.png (ملف 1080×1080 اختياري)."],
    ["Short description", "الوصف القصير (المنصة توصي بـ 270 حرفاً أو أقل)."],
    ["Short title / Voice title", "اتركهما فارغين (خاصان بـ Xbox)."],
    ["Keywords (Search terms)", "حتى 7 كلمات، كل كلمة بحد أقصى 40 حرفاً وبمجموع 21 كلمة. اكتب الكلمة واضغط Enter."],
    ["Copyright and trademark info", "اختياري: `© 2026 Ahmad Khader Uraiqat`."],
    ["Additional license terms", "اتركه فارغاً."],
    ["Developed by", "اختياري: `Ahmad Khader Uraiqat`."],
  ], [3000, 6638]),
  p("استعمل **اللقطات والشعار نفسها** في اللغتين. **Save** بعد كل لغة. النتيجة: تتحول اللغتان إلى **Complete**."),

  h2("قسم 7.6: Submission options"),
  ...steps([
    "اختر **Publish this submission as soon as it passes certification** (النشر فور الاعتماد).",
    "**Notes for certification:** اختياري، اتركه فارغاً.",
    "تحت **Restricted capabilities** ستجد تحذيراً أصفر وسؤال: «Why do you need the runFullTrust capability, and how will it be used in your product?». ألصق نص التبرير (قالب في الفصل 11).",
    "**Submission notification audience:** اتركه كما هو.",
    "**Save**.",
  ]),

  // ---------------- Stage 7
  h1("8 — المرحلة 7 — الإرسال للاعتماد"),
  ...steps([
    "ارجع إلى **Application overview** وتأكد أن الأقسام الستة كلها **Complete** (Pricing وProperties وAge ratings وPackages وStore listings وSubmission options).",
    "اضغط الزر الأزرق **Submit for certification** في أعلى الصفحة. **أنت وحدك** تضغطه. إن ظهرت نافذة شروط فاقرأها واقبلها بنفسك.",
    "تتحول الحالة إلى **In certification** وتظهر أربع مراحل: Submission ثم Pre-processing ثم Certification ثم Publishing.",
  ]),
  ...bullets([
    "المراجعة تستغرق عادة ساعات، وقد تصل إلى **3 أيام عمل**.",
    "لا تضغط **Cancel certification** إلا إن أردت إلغاء الإرسال. ويمكنك تعديل موعد النشر من **Modify publishing time**.",
    "راقب بريد حساب Partner Center: ستصلك رسالة عند الاعتماد أو عند وجود ملاحظة.",
    "عند الاعتماد يُنشر التطبيق تلقائياً، ثم يصلك بريد من IARC بتأكيد التصنيف.",
  ]),
  h2("إن رُفض الإرسال"),
  ...steps([
    "افتح تقرير الاعتماد (Certification report) من صفحة المنتج وانسخ نص الملاحظة.",
    "أرسل النص لـ Claude ليحدد السبب ويعدل الحزمة أو النصوص.",
    "عدّل ثم أعد البناء (ارفع رقم version) أو صحح البيانات، ثم أرسل من جديد.",
  ]),

  h1("9 — تحديث تطبيق منشور"),
  ...steps([
    "عدّل الكود وارفعه إلى GitHub (Claude يفعل).",
    "شغّل الـ workflow من جديد بـ **version أعلى** (مثلاً 1.0.1) مع القيم نفسها لـ identity_name وpublisher.",
    "في Partner Center افتح المنتج واضغط **Update** (إنشاء إرسال جديد Submission 2).",
    "في **Packages** استبدل الحزمة القديمة بالجديدة (احذف القديمة ثم ارفع).",
    "اكتب في **What's new in this version** ملاحظات الإصدار في كل لغة.",
    "راجع الأقسام وتأكد أنها Complete، ثم **Submit for certification**.",
  ]),

  h1("10 — استكشاف الأخطاء (من تجربتنا الفعلية)"),
  ...table(["المشكلة", "السبب", "الحل"], [
    ["فشل بناء الحزمة: AppX Application.Id can not be consists of alpha-numeric and period", "اسم عربي في applicationId أو executableName", "اجعلهما إنجليزيين (ValuesApp) ثم أعد تشغيل الـ workflow"],
    ["الجهاز علق ولا يستجيب للفأرة والكيبورد", "ذاكرة ممتلئة (~85%) وتبويبات Chrome كثيرة", "اضغط زر التشغيل 10 ثوانٍ لإطفائه ثم أعد التشغيل، واعمل بتبويب واحد"],
    ["ظهرت صفحة «Join a program»", "فتح رابط تسجيل بالخطأ", "لا تسجل. ارجع إلى رابط المنتج: ‎/dashboard/products/<Product ID>/overview"],
    ["لصقت الرابط فوق تبويب Partner Center", "استبدال صفحة العمل", "Alt+السهم الأيسر للرجوع، أو افتح تبويباً جديداً"],
    ["Retail price رمادية ولا أجد Free", "العملة لم تُختر", "اختر USD - United States أولاً ثم Free أو اكتب 0"],
    ["حقل رابط الخصوصية اختفى", "اخترت No في سؤال البيانات الشخصية", "ارجع إلى Yes ثم ألصق الرابط"],
    ["تحذير runFullTrust أصفر", "طبيعي لتطبيقات Electron", "اكتب نص التبرير في Submission options ثم Save"],
    ["قسم يبقى Not started", "لم يُحفظ", "افتحه، أكمل الحقول المطلوبة، اضغط Save"],
    ["خطأ دخول: Password sign-in isn't available", "حساب العمل لا يدعم الدخول بكلمة المرور هنا", "ادخل بالحساب الشخصي بنفسك"],
    ["لقطات المتجر فارغة المحتوى", "صفحات غير ممتلئة", "اختر صفحات غنية (الشجرة، صفحة قيمة، القصص، الاختبار، القدوة، النصوص)"],
    ["تظهر «Verify it's you» في Chrome", "تنبيه لحساب Google فقط", "تجاهله، لا علاقة له بـ Partner Center"],
  ], [3200, 2900, 3538]),

  h1("11 — نصوص جاهزة للنسخ"),
  p("استبدل اسم التطبيق وتفاصيله. أبقِ الإهداء في كل تطبيق."),

  h2("11.1 — تبرير runFullTrust (إنجليزي، يُلصق كما هو)"),
  ...code([
    "This is a free offline educational app (Arabic) built with Electron. runFullTrust is required only because Electron packages the app as a full-trust desktop (Win32) application. The app has no login, no account, no network access to our servers, and collects no personal data. All content and fonts are bundled locally; external links open in the user's default browser. No special test steps are needed: launch the app and browse the values tree.",
  ]),

  h2("11.2 — الوصف الطويل — إنجليزي (English United States)"),
  ...code([
    "Building High Values and Ethics is a free, complete guide to 53 core values, grouped into 8 families, for children, adults and the workplace.",
    "",
    "Every value comes with its meaning, its supporting evidence, and simple practical steps you can apply today.",
    "",
    "What's inside:",
    "- The Values Tree: explore all 53 values and 8 families in one clear, visual map.",
    "- A page for every value: meaning, evidence, and how to practise it at home, with children, and at work.",
    "- Stories for kids: short stories that teach good character in a simple way.",
    "- Positive parenting: practical guidance for raising children on strong values.",
    "- Role models: learn from people whose character is worth following.",
    "- Psychology and the 21-day plan: build one habit at a time with a daily practice plan.",
    "- Quizzes: test what you have learned and review it.",
    "- My Journey: follow your own progress as you grow.",
    "- Over 100 shareable texts: short reminders you can share with family and friends.",
    "",
    "Privacy and simplicity:",
    "- Works fully offline, with no internet connection needed.",
    "- Collects no personal data.",
    "- No ads and no in-app purchases.",
    "",
    "Dedication: this app is given free, as ongoing charity (sadaqa jariya) for the soul of the late Hajja Salima Mahmoud Uraiqat. Please do not sell it.",
    "",
    "Prepared by Eng. Ahmad Khader Uraiqat.",
  ]),

  h2("11.3 — الوصف الطويل — عربي (Arabic Jordan، قالب)"),
  p("«بناء القيم والأخلاق العالية» دليل مجاني وشامل إلى 53 قيمة أساسية في 8 عائلات، للأطفال والكبار وبيئة العمل. لكل قيمة معناها ودليلها وخطوات تطبيق عملية تبدأ بها اليوم."),
  p("داخل التطبيق: شجرة القيم، وصفحة لكل قيمة، وقصص للأطفال، والتربية الإيجابية، والقدوة، وعلم النفس وخطة الـ 21 يوماً، واختبارات، و«رحلتي» لمتابعة تقدمك، وأكثر من 100 نص جاهز للمشاركة."),
  p("الخصوصية والبساطة: يعمل دون إنترنت، ولا يجمع أي بيانات، وبلا إعلانات ولا مشتريات."),
  p("إهداء: هذا التطبيق مجاني صدقة جارية لروح الحاجة سليمة محمود عريقات. يرجى عدم بيعه."),
  p("إعداد: م. أحمد خضر عريقات."),

  h2("11.4 — الوصف القصير والكلمات والملاحظات"),
  ...table(["الخانة", "عربي", "إنجليزي"], [
    ["Short description", "53 قيمة بمعناها ودليلها وتطبيقها للأطفال والكبار وفي العمل، مجاناً ودون إنترنت.", "53 values with meaning, evidence and practice for children, adults and work. Free and offline."],
    ["Keywords", "قيم، أخلاق، تربية، أطفال، قصص، إسلامي", "values, ethics, character, parenting, kids stories, Islamic, good habits"],
    ["What's new", "الإصدار الأول. (أو اتركه فارغاً)", "First release. (or leave blank)"],
  ], [2000, 3819, 3819]),

  h1("12 — مواصفات الصور والملفات"),
  ...table(["العنصر", "المواصفات", "ملاحظة"], [
    ["لقطات الشاشة", "ست لقطات PNG بحجم 1920×1080", "تُولَّد بـ Playwright من التطبيق نفسه؛ اختر صفحات غنية"],
    ["شعار المتجر 1:1", "300×300 PNG", "الأساسي المطلوب"],
    ["شعار كبير", "1080×1080 PNG", "اختياري"],
    ["أيقونات الحزمة", "ملفات tile logos داخل desktop/build/appx", "تُولَّد ضمن الحزمة"],
    ["أيقونة التطبيق", "icon.png (من 512) داخل desktop/build", "للمثبت و Electron"],
  ], [2400, 3500, 3738]),

  h1("13 — من يفعل ماذا"),
  ...table(["Claude يفعل", "أنت تفعل"], [
    ["تجهيز نسخة المتجر والفحص (node وPlaywright وdesloppify)", "الدخول إلى Partner Center وGitHub بكلمات مرورك"],
    ["رفع الكود وتشغيل التجهيز وكتابة سياسة الخصوصية", "تشغيل الـ workflow ونزول الـ artifact"],
    ["إعداد اللقطات والشعارات والنصوص العربية والإنجليزية", "رفع الملفات إلى Partner Center (الحزمة واللقطات والشعار)"],
    ["إرشادك قسماً قسماً ومراجعة لقطاتك وتشخيص الأخطاء", "قبول شروط IARC والشروط القانونية وضغط Submit for certification"],
  ], [4819, 4819]),

  h1("14 — قائمة التحقق النهائية قبل الإرسال"),
  ...bullets([
    "الأقسام الستة كلها Complete في Application overview.",
    "الحزمة ملف .appx (أيقونة صفراء) وحالتها Validated.",
    "اسم Identity في الحزمة مطابق لـ Product identity (يظهر في Packages دون أخطاء).",
    "اللغتان في Store listings Complete وفيهما اللقطات الست والشعار.",
    "رابط الخصوصية يفتح من جهاز آخر وبعد تسجيل الخروج.",
    "السعر Free بعملة USD.",
    "نص runFullTrust موجود ومحفوظ.",
    "الإهداء ظاهر داخل التطبيق ويذكر «يرجى عدم بيعه».",
  ]),

  h1("15 — سجل مرجعي لتطبيق «بناء القيم والأخلاق العالية»"),
  ...table(["البند", "القيمة"], [
    ["Product ID", "9N4SXT1NVKK8 (نوع: MSIX or PWA app)"],
    ["المستودع", "github.com/ahmadbinkhader-ship-it/values-app (فرع main)"],
    ["رابط الخصوصية", "https://ahmadbinkhader-ship-it.github.io/values-app/privacy.html"],
    ["ملف الحزمة", "ValuesApp-1.0.0.appx (حوالي 113.6 MB)"],
    ["Run ناجح لـ Workflow", "رقم التشغيل 48536973680 (استغرق نحو دقيقتين)"],
    ["أول إرسال", "10 ديسمبر 2026 (الحالة In certification)"],
    ["الفئة", "Education ← Books + reference"],
    ["التصنيف العمري", "IARC 3+ / ESRB Everyone / PEGI 3 / USK 0"],
  ], [2800, 6838]),
  p("— انتهى الدليل —", { color: "777777" }),
);

// ================= DOCUMENT =================
const doc = new Document({
  creator: "Claude",
  title: "دليل نشر تطبيق على متجر Microsoft Store",
  numbering: { config: numCfg },
  styles: {
    default: { document: { run: { font: FONT, size: 22, sizeComplexScript: true, rightToLeft: true } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 32, sizeComplexScript: true, bold: true, boldComplexScript: true, color: ACCENT },
        paragraph: { spacing: { before: 360, after: 140 }, keepNext: true, outlineLevel: 0,
          border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 4 } } } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 26, sizeComplexScript: true, bold: true, boldComplexScript: true, color: "1B6B55" },
        paragraph: { spacing: { before: 260, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 23, sizeComplexScript: true, bold: true, boldComplexScript: true, color: "333333" },
        paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } }, bidi: true },
    footers: {
      default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
        new TextRun({ text: "دليل نشر تطبيق على Microsoft Store · م. أحمد خضر عريقات · صفحة ", font: FONT, size: 16, rightToLeft: true, color: "777777" }),
        new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: "777777" }),
      ] })] }),
    },
    children: C,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  const out = "/home/claude/guide/دليل نشر التطبيقات على متجر مايكروسوفت.docx";
  fs.writeFileSync(out, buf);
  console.log("written", out, buf.length);
});
