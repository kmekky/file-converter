# محوّل الملفات · File Converter

تطبيق ويب (PWA) يحوّل الملفات على جهازك مباشرة داخل المتصفح — لا تُرفع ملفاتك إلى أي خادم.
A web app (PWA) that converts files locally in your browser — your files never leave your device.

**الإصدار 7 · Version 7** — https://kmekky.github.io/file-converter/

## ماذا يحوّل؟ · What it converts

- **صور · Images:** JPG, PNG, WebP, GIF, BMP, SVG, AVIF, ICO, HEIC, TIFF, PSD, JXL, TGA, PPM, QOI, PCX, XBM, WBMP, HDR, DDS, ICNS, RAW (DNG/CR2/NEF/ARW…)
- **PDF:** → Word (DOCX) مع دعم العربية، صور، نص، EPUB, PPTX, CBZ، تقسيم وضغط ودمج — والملفات الممسوحة ضوئياً تُستخرج كنص قابل للتعديل بالتعرّف على الحروف (OCR عربي + إنجليزي)، وكذلك الصور → Word
- **مستندات · Documents:** DOCX, ODT, RTF, EPUB, FB2, MD, TXT, HTML, EML
- **جداول · Spreadsheets:** XLSX, XLS, ODS, CSV, TSV → …JSON, HTML, MD, PDF, GeoJSON, KML, GPX
- **عروض · Presentations:** PPTX → PDF, PNG, JPG, TXT, MD
- **بيانات · Data:** JSON, YAML, TOML, XML, JSONL, VCF
- **ترجمة · Subtitles:** SRT, VTT, ASS, SSA, LRC, TTML, SBV, SMI
- **أرشيف · Archives:** ZIP, 7Z, RAR, TAR, GZ, BZ2, XZ (قراءة وكتابة / read & write)
- **قصص مصوّرة · Comics:** CBZ, CBR, CB7
- **خطوط · Fonts:** TTF, OTF, WOFF, WOFF2, EOT
- **خرائط · Geo:** GeoJSON, KML, KMZ, GPX
- **ثلاثي الأبعاد · 3D:** STL, OBJ, PLY, GLB
- **صوت وفيديو · Audio & Video:** عبر FFmpeg.wasm — MP3, WAV, FLAC, OGG, OPUS, M4A, AAC, WMA, AIFF… / MP4, WebM, MKV, MOV, AVI, WMV, FLV, GIF…

واجهة بالعربية والإنجليزية والفرنسية، وضع نهاري وليلي، ولوحة «ما الذي يعمل وما الذي لا يعمل؟» توضّح حدود كل صيغة بصدق.
Arabic / English / French UI, light & dark themes, and an honest "what works and what doesn't" panel.

صُنع لكريم مكي.

## الإصدار 7 · Version 7

- **فتح PDF مقفول بكلمة سر:** لو الملف متقفّل بكلمة سر، التطبيق بيطلبها في شاشة جوه التطبيق، بيفتح الملف ويكمّل التحويل عادي. كلمة السر غلط: رسالة واضحة وإعادة محاولة. الملفات المقفولة بأذونات بس (owner password) من غير كلمة فتح بتتفتح من غير ما تسأل. الكلمة بتتفضل على الجهاز، ومش بتتبعت لأي مكان، وبتتنسى أول ما الملف يتشال من القائمة.
- **علامة القفل:** الملف المقفول بيظهر عليه «🔒 مقفول بكلمة سر» في القائمة قبل التحويل.
- ملاحظة: تقسيم الصفحات واختيار صفحات ودمج ملفات PDF المقفولة بيخرج صفحات كصور (١٤٤ dpi) لأن مكتبة التجميع مش بتقرأ الملفات المتشفّرة؛ باقي التحويلات (Word، نص، HTML، EPUB، PPTX، صور، ضغط) بتخرج بجودة كاملة.

Open password-protected PDFs: the app asks for the password in-app and converts normally, all on the device. Owner-password-only files open without asking. A lock badge marks encrypted files. Splitting, page selection and merging of encrypted files come out as page images (144 dpi), because the assembly library cannot read encrypted files; every other PDF conversion is full quality.

## الإصدار 6 · Version 6

- **حلقة الصيغ:** عند وصول ملف عبر «مشاركة» أو من الفقاعة العائمة تظهر حلقة بأنسب الصيغ، لمسة واحدة تحوّل وتنزّل. النسخة العادية بكاملها كما هي.
- **المشاركة من أندرويد:** بعد تثبيت التطبيق، اختر «مشاركة» ثم «محوّل الملفات» من أي تطبيق (يلزم إعادة التثبيت مرة واحدة ليسجّل النظام هدف المشاركة).
- **الفقاعة العائمة (أندرويد 10+):** مجلد `android/` فيه `Filee-Bubble-1.0.apk` والمصدر. تظهر فقاعة فوق أي تطبيق: المسها لاختيار ملف، أو أفلت ملفاً عليها إن كان التطبيق المصدر يدعم السحب بين النوافذ. التثبيت يدوي (السماح بالتثبيت من مصدر غير معروف).
- النسخة 5 محفوظة في `v5-original/` وفي سجل git.

Round ring of target formats on Share / bubble arrival, Android share target, and a native floating bubble (`android/`). V5 is kept in `v5-original/`.
