'use strict';

const STR = Object.freeze({
  common: {
    themeLabel: 'تبديل المظهر',
    copied: 'تم نسخ النص.',
    copyFailed: 'تعذّر نسخ النص.',
  },

  epub: {
    noFile: 'لم يتم اختيار ملف',
    notSupported: 'الملف المحدد ليس بصيغة EPUB أو DOCX.',
    notImage: 'الرجاء اختيار صورة بصيغة JPG أو PNG.',
    selectFirst: 'الرجاء اختيار ملف EPUB أولاً.',
    currentCover: 'الغلاف الحالي',
    newCover: 'الغلاف الجديد',
    noCover: 'لا يوجد غلاف',
    btnIdle: 'تنفيذ التعديلات وتوليد الكتاب الجديد',
    btnBusy: 'جارٍ المعالجة…',
    analyzing: 'جارٍ تحليل الكتاب وتطبيق التعديلات…',
    packing: 'جارٍ تجهيز الملف النهائي…',
    success: 'تم بنجاح. اكتمل التحرير وبدأ تنزيل الكتاب.',
    failure: (msg) => `حدث خطأ أثناء المعالجة: ${msg}`,
    readFailure: (msg) => `تعذّرت قراءة الكتاب: ${msg}`,
    errNoContainer: 'ملف EPUB تالف: الملف META-INF/container.xml مفقود.',
    errNoRootfile: 'ملف EPUB تالف: لا يوجد rootfile.',
    errNoOpf: 'ملف EPUB تالف: ملف الحزمة OPF مفقود.',
    errBadOpf: 'ملف OPF تالف: عنصر metadata أو manifest أو spine مفقود.',
    errFontMissing: 'تعذّر تحميل ملف الخط المحدد.',
    errFontLoad: (file) =>
      `تعذّر تحميل الخط (${file}). تأكد من وجوده في المجلد نفسه وتشغيل الصفحة عبر خادم ويب.`,
    fontLabels: {
      AmjadFont: 'شهرزاد نيو – عادي (موصى به)',
      'ScheherazadeNew-Bold': 'شهرزاد نيو – غامق',
      'ScheherazadeNew-Medium': 'شهرزاد نيو – متوسط',
      'ScheherazadeNew-SemiBold': 'شهرزاد نيو – شبه غامق',
      Sakkal_majalla: 'ساكال مجلة',
      'IBMPlexSansArabic-Regular': 'آي بي إم بلكس',
      'Almarai-Light': 'المراعي – خفيف',
      'Almarai-Bold': 'المراعي – غامق',
      'Amiri-Regular': 'الأميري – عادي',
      'Amiri-Bold': 'الأميري – غامق',
      'Sakkal-Kitab-Regular': 'ساكال كتاب – عادي',
      'Sakkal-Kitab-Bold': 'ساكال كتاب – غامق',
      Cairo: 'القاهرة (Google)',
      Tajawal: 'تجوال (Google)',
      'Noto Naskh Arabic': 'نوتو نسخ (Google)',
      'Aref Ruqaa': 'عارف رقعة (Google)',
    },
  },

  docx: {
    converting: 'جارٍ تحويل ملف DOCX إلى EPUB…',
    converted: (chapters, images) =>
      `تم تحويل ملف DOCX إلى EPUB (${chapters} ملف محتوى${images ? `، ${images} صورة` : ''}). اضبط التعديلات ثم اضغط على زر التنفيذ.`,
    failure: (msg) => `تعذّر تحويل ملف DOCX: ${msg}`,
    errLibrary: 'تعذّر تحميل مكتبة التحويل (mammoth.browser.min.js). تأكد من وجودها في المجلد نفسه.',
    errRead: 'تعذّرت قراءة الملف. تأكد من أنه مستند Word صالح بصيغة DOCX (وليس DOC القديم).',
    errEmpty: 'ملف DOCX لا يحتوي على نص أو صور.',
    tocTitleAr: 'الفهرس',
    tocTitleEn: 'Contents',
  },

  docxOut: {
    btnIdle: 'تنفيذ التعديلات وتوليد ملف Word',
    converting: 'جارٍ تحويل الكتاب إلى ملف Word…',
    success: 'تم بنجاح. اكتمل التحويل وبدأ تنزيل ملف Word.',
    successWarn: (warnings) => `تم التحويل وبدأ التنزيل. ملاحظة: ${warnings.join(' ')}`,
    errEmpty: 'لم يتم العثور على محتوى نصي في هذا الكتاب لتحويله.',
    warnFontNotEmbedded: (family) =>
      `الخط «${family}» لم يُضمَّن داخل الملف، لذلك يلزم تثبيته على الجهاز الذي سيفتح الملف وإلا استبدل Word به خطًا آخر.`,
    noteEpub:
      'سيُنتَج كتاب EPUB بعد تطبيق التعديلات أعلاه.',
    noteDocx:
      'سيُنتَج ملف Word (DOCX): تُحفظ بيانات الكتاب (العنوان والمؤلف واللغة) في خصائص المستند، ويوضع الغلاف في الصفحة الأولى، ' +
      'ويُطبَّق اتجاه النص على الفقرات والقوائم والجداول، ويُعتمد الخط المختار خطًّا للمستند ويُضمَّن داخل الملف متى أمكن ذلك. ' +
      'تُحوَّل العناوين إلى أنماط عناوين Word ليظهر الفهرس في لوحة التنقل. قد يختلف التنسيق قليلًا عن EPUB لأن Word يعتمد صفحات ثابتة.',
  },
});
