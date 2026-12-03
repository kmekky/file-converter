# محوّل الملفات · File Converter

تطبيق ويب (PWA) يحوّل الملفات على جهازك مباشرة داخل المتصفح — لا تُرفع ملفاتك إلى أي خادم.
A web app (PWA) that converts files locally in your browser — your files never leave your device.

**الإصدار 6 · Version 6** — https://kmekky.github.io/file-converter/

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

## الإصدار 6 · Version 6

- **حلقة الصيغ:** عند وصول ملف عبر «مشاركة» أو من الفقاعة العائمة تظهر حلقة بأنسب الصيغ، لمسة واحدة تحوّل وتنزّل. النسخة العادية بكاملها كما هي.
- **المشاركة من أندرويد:** بعد تثبيت التطبيق، اختر «مشاركة» ثم «محوّل الملفات» من أي تطبيق (يلزم إعادة التثبيت مرة واحدة ليسجّل النظام هدف المشاركة).
- **الفقاعة العائمة (أندرويد 10+):** مجلد `android/` فيه `Filee-Bubble-1.0.apk` والمصدر. تظهر فقاعة فوق أي تطبيق: المسها لاختيار ملف، أو أفلت ملفاً عليها إن كان التطبيق المصدر يدعم السحب بين النوافذ. التثبيت يدوي (السماح بالتثبيت من مصدر غير معروف).
- النسخة 5 محفوظة في `v5-original/` وفي سجل git.

Round ring of target formats on Share / bubble arrival, Android share target, and a native floating bubble (`android/`). V5 is kept in `v5-original/`.
