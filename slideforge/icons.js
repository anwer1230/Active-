(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.SlideforgeDesign = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  function normalizeArabic(text) {
    return String(text || '')
      .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
      .replace(/[أإآ]/g, 'ا')
      .replace(/ى/g, 'ي')
      .replace(/ة/g, 'ه')
      .toLowerCase();
  }

  function cleanHex(hex, fallback) {
    var c = String(hex || '').replace(/^#/, '').trim();
    return /^[0-9a-f]{6}$/i.test(c) ? c.toUpperCase() : (fallback || '2F80ED');
  }

  function escapeXml(str) {
    return String(str || '').replace(/[<>&"']/g, function (ch) {
      return { '<': '&lt;', '>': '&gt;', '&': '&amp;', '"': '&quot;', "'": '&apos;' }[ch];
    });
  }

  function toBase64Utf8(str) {
    if (typeof Buffer !== 'undefined') {
      return Buffer.from(str, 'utf8').toString('base64');
    }
    var bytes = new TextEncoder().encode(str);
    var bin = '';
    for (var i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
    return btoa(bin);
  }

  function svgToDataUri(svg) {
    return 'data:image/svg+xml;base64,' + toBase64Utf8(svg);
  }

  var ICON_PATHS = {
    'shield-alert': '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10"/><path d="M12 8v4"/><path d="M12 16h.01"/>',
    'map-pin': '<path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/>',
    'compass': '<circle cx="12" cy="12" r="10"/><polygon points="16.24 7.76 14.12 14.12 7.76 16.24 9.88 9.88 16.24 7.76"/>',
    'bar-chart-3': '<path d="M3 3v18h18"/><path d="M18 17V9"/><path d="M13 17V5"/><path d="M8 17v-3"/>',
    'trending-up': '<polyline points="22 7 13.5 15.5 8.5 10.5 2 17"/><polyline points="16 7 22 7 22 13"/>',
    'code-2': '<path d="m18 16 4-4-4-4"/><path d="m6 8-4 4 4 4"/><path d="m14.5 4-5 16"/>',
    'table-2': '<path d="M9 3H5a2 2 0 0 0-2 2v4m6-6h10a2 2 0 0 1 2 2v4M9 3v18m0 0h10a2 2 0 0 0 2-2V9M9 21H5a2 2 0 0 1-2-2V9m0 0h18"/>',
    'book-open': '<path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"/><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"/>',
    'cpu': '<rect width="16" height="16" x="4" y="4" rx="2"/><rect width="6" height="6" x="9" y="9" rx="1"/><path d="M15 2v2"/><path d="M15 20v2"/><path d="M2 15h2"/><path d="M2 9h2"/><path d="M20 15h2"/><path d="M20 9h2"/><path d="M9 2v2"/><path d="M9 20v2"/>',
    'target': '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>',
    'globe': '<circle cx="12" cy="12" r="10"/><path d="M12 2a14.5 14.5 0 0 0 0 20 14.5 14.5 0 0 0 0-20"/><path d="M2 12h20"/>',
    'briefcase': '<rect width="20" height="14" x="2" y="7" rx="2" ry="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>',
    'heart-pulse': '<path d="M19 14c1.49-1.46 3-3.21 3-5.5A5.5 5.5 0 0 0 16.5 3c-1.76 0-3 .5-4.5 2-1.5-1.5-2.74-2-4.5-2A5.5 5.5 0 0 0 2 8.5c0 2.3 1.5 4.05 3 5.5l7 7Z"/><path d="M3.22 12H9.5l.5-1 2 4.5 2-7 1.5 3.5h5.27"/>',
    'building-2': '<path d="M6 22V4a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2v18Z"/><path d="M6 12H4a2 2 0 0 0-2 2v6a2 2 0 0 0 2 2h2"/><path d="M18 9h2a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2h-2"/><path d="M10 6h4"/><path d="M10 10h4"/><path d="M10 14h4"/><path d="M10 18h4"/>',
    'users': '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>',
    'layers': '<path d="m12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83Z"/><path d="m22 17.65-9.17 4.16a2 2 0 0 1-1.66 0L2 17.65"/><path d="m22 12.65-9.17 4.16a2 2 0 0 1-1.66 0L2 12.65"/>',
    'clock': '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>',
    'award': '<circle cx="12" cy="8" r="6"/><path d="M15.477 12.89 17 22l-5-3-5 3 1.523-9.11"/>',
    'check-circle': '<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"/><polyline points="22 4 12 14.01 9 11.01"/>',
    'file-text': '<path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/><polyline points="14 2 14 8 20 8"/><line x1="16" x2="8" y1="13" y2="13"/><line x1="16" x2="8" y1="17" y2="17"/>',
    'sparkles': '<path d="m12 3-1.912 5.813a2 2 0 0 1-1.275 1.275L3 12l5.813 1.912a2 2 0 0 1 1.275 1.275L12 21l1.912-5.813a2 2 0 0 1 1.275-1.275L21 12l-5.813-1.912a2 2 0 0 1-1.275-1.275L12 3Z"/>'
  };

  function buildIconSvg(name, colorHex, strokeWidth) {
    var path = ICON_PATHS[name] || ICON_PATHS['sparkles'];
    var color = '#' + cleanHex(colorHex, '2F80ED');
    var sw = strokeWidth || 2;
    return '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="64" height="64" fill="none" stroke="' + color + '" stroke-width="' + sw + '" stroke-linecap="round" stroke-linejoin="round">' + path + '</svg>';
  }

  function iconDataUri(name, colorHex) {
    return svgToDataUri(buildIconSvg(name, colorHex));
  }

  var SLIDE_FRAMES = {
    left: { x: 0.72, y: 1.98, w: 3.65, h: 3.15, pct: { left: '5.4%', top: '26.4%', width: '27.4%', height: '42%' } },
    right: { x: 8.85, y: 1.98, w: 3.65, h: 3.15, pct: { left: '66.4%', top: '26.4%', width: '27.4%', height: '42%' } },
    cover: { x: 0.9, y: 1.55, w: 4.1, h: 4.1, pct: { left: '6.8%', top: '20.6%', width: '30.8%', height: '54.6%' } },
    full: { x: 0.105, y: 0.085, w: 13.228, h: 7.415, pct: { left: '0%', top: '0%', width: '100%', height: '100%' } }
  };

  function classifySemanticTopic(text, accent) {
    if (!text) return null;
    if (/(حرب|عسكر|هجوم|تهديد|مخاطر|امني|امن|تحذير|خطر|ازمه|حمايه|دفاع|سيبران|security|cyber|alert|risk|military|defense|threat)/.test(text)) {
      return { iconName: 'shield-alert', iconLabel: 'سلامة وأمن ومخاطر', iconColor: 'B33A42', visualType: 'diagram', sourceRequired: false };
    }
    if (/(خريط|موقع|جغراف|مضيق|باب المندب|تعز|عدن|صنعاء|الرياض|مكه|مدين|حدود|اقليم|ميناء|map|location|region|border|geograph)/.test(text)) {
      return { iconName: 'map-pin', iconLabel: 'خريطة وموقع جغرافي', iconColor: accent, visualType: 'map', sourceRequired: true };
    }
    if (/(مستشفي|صح|طب|علاج|طوارئ|مرض|دواء|عياد|hospital|health|medical)/.test(text)) {
      return { iconName: 'heart-pulse', iconLabel: 'قطاع صحي', iconColor: accent, visualType: 'photo', sourceRequired: true };
    }
    if (/(تمويل|ميزاني|اقتصاد|مال|استثمار|سوق|تجار|بنك|شركات|اعمال|finance|budget|business|market)/.test(text)) {
      return { iconName: 'briefcase', iconLabel: 'أعمال واقتصاد', iconColor: accent, visualType: 'chart', sourceRequired: false };
    }
    if (/(نمو|مؤشر|نسب|ارقام|احصا|نتائج|اداء|kpi|metric|growth|analytics)/.test(text)) {
      return { iconName: 'trending-up', iconLabel: 'مؤشرات الأداء', iconColor: accent, visualType: 'chart', sourceRequired: false };
    }
    if (/(خطوات|مراحل|عملي|نظام|تدفق|هيكل|الي|خط|مسار|workflow|pipeline|architecture|steps|process)/.test(text)) {
      return { iconName: 'layers', iconLabel: 'مخطط ومراحل', iconColor: accent, visualType: 'diagram', sourceRequired: false };
    }
    if (/(تعليم|طالب|مدرس|درس|منهج|اختبار|جامع|تدريب|اكاديم|كتاب|education|school|learning)/.test(text)) {
      return { iconName: 'book-open', iconLabel: 'تعليم ومعرفة', iconColor: accent, visualType: 'illustration', sourceRequired: false };
    }
    if (/(ذكاء|تقني|رقمي|برمج|حاسوب|خادم|سحاب|api|ai|software|tech|digital)/.test(text)) {
      return { iconName: 'cpu', iconLabel: 'تقنية وابتكار', iconColor: accent, visualType: 'diagram', sourceRequired: false };
    }
    if (/(مبني|مؤسس|حكوم|منشاه|مصنع|مشروع|بني|building|facility)/.test(text)) {
      return { iconName: 'building-2', iconLabel: 'منشآت ومشاريع', iconColor: accent, visualType: 'photo', sourceRequired: true };
    }
    if (/(فريق|مجتمع|سكان|مواطن|موظف|ناس|تعاون|team|people|community)/.test(text)) {
      return { iconName: 'users', iconLabel: 'مجتمع وفرق', iconColor: accent, visualType: 'illustration', sourceRequired: false };
    }
    if (/(هدف|رؤي|رسال|استراتيج|انجاز|goal|vision|strategy)/.test(text)) {
      return { iconName: 'target', iconLabel: 'أهداف واستراتيجية', iconColor: accent, visualType: 'diagram', sourceRequired: false };
    }
    if (/(جائز|تميز|جود|اعتماد|نجاح|تفوق|award|quality)/.test(text)) {
      return { iconName: 'award', iconLabel: 'جودة وتميز', iconColor: accent, visualType: 'illustration', sourceRequired: false };
    }
    if (/(وقت|زمن|جدول زمني|تاريخ|مرحل|timeline|schedule|date|year|202)/.test(text)) {
      return { iconName: 'clock', iconLabel: 'خط زمني', iconColor: accent, visualType: 'diagram', sourceRequired: false };
    }
    if (/(عالم|دولي|وطن|ارض|بيئ|طاق|خضراء|بحر|global|world|climate|green)/.test(text)) {
      return { iconName: 'globe', iconLabel: 'نطاق عالمي وبيئي', iconColor: accent, visualType: 'illustration', sourceRequired: false };
    }
    return null;
  }

  function detectVisualAndIcon(slide, index, theme) {
    var accent = cleanHex(theme && theme.accent, '2F80ED');
    var primaryText = normalizeArabic([
      slide && slide.title || '',
      slide && slide.subtitle || '',
      slide && slide.visual && slide.visual.subject || ''
    ].join(' '));
    var secondaryText = normalizeArabic([
      (slide && Array.isArray(slide.keywords) ? slide.keywords.join(' ') : ''),
      (slide && Array.isArray(slide.bullets) ? slide.bullets.slice(0, 3).join(' ') : '')
    ].join(' '));

    var isCover = (slide && (slide.type === 'cover' || slide.layout === 'cover')) || index === 0;
    var hasChart = (slide && slide.layout === 'chart') || Boolean(slide && slide.chart && Array.isArray(slide.chart.labels) && slide.chart.labels.length && Array.isArray(slide.chart.values) && slide.chart.values.length);
    var hasCode = (slide && slide.layout === 'code') || Boolean(slide && slide.code);
    var hasTable = (slide && slide.layout === 'table') || Boolean(slide && slide.table && ((slide.table.headers && slide.table.headers.length) || (slide.table.rows && slide.table.rows.length)));

    var iconName = 'sparkles';
    var iconLabel = 'فكرة محورية';
    var iconColor = accent;
    var visualType = 'illustration';
    var sourceRequired = false;

    if (hasChart) {
      iconName = 'bar-chart-3';
      iconLabel = 'بيانات ومؤشرات';
      visualType = 'chart';
    } else if (hasCode) {
      iconName = 'code-2';
      iconLabel = 'بنية برمجية';
      visualType = 'diagram';
    } else if (hasTable) {
      iconName = 'table-2';
      iconLabel = 'جدول ومقارنة';
      visualType = 'diagram';
    } else {
      var match = classifySemanticTopic(primaryText, accent) || classifySemanticTopic(secondaryText, accent);
      if (match) {
        iconName = match.iconName;
        iconLabel = match.iconLabel;
        iconColor = match.iconColor;
        visualType = match.visualType;
        sourceRequired = match.sourceRequired;
      }
    }

    var existingIcon = slide && slide.icon && typeof slide.icon === 'object' ? slide.icon : null;
    var existingVisual = slide && slide.visual && typeof slide.visual === 'object' ? slide.visual : null;

    var finalIconName = (existingIcon && existingIcon.name && ICON_PATHS[existingIcon.name]) ? existingIcon.name : iconName;
    var finalIconColor = cleanHex(existingIcon && existingIcon.color, iconColor);

    var subject = (existingVisual && existingVisual.subject) || (slide && slide.title) || 'موضوع الشريحة';
    var position = (existingVisual && SLIDE_FRAMES[existingVisual.position]) ? existingVisual.position : (isCover ? 'cover' : 'left');
    var vType = (existingVisual && existingVisual.type) || visualType;
    var aspectRatio = (existingVisual && existingVisual.aspectRatio) || (vType === 'photo' || vType === 'map' ? '3:2' : '4:3');
    var fit = (existingVisual && (existingVisual.fit === 'cover' || existingVisual.fit === 'contain'))
      ? existingVisual.fit
      : (vType === 'photo' ? 'cover' : 'contain');

    return {
      icon: { name: finalIconName, color: finalIconColor, label: iconLabel },
      visual: {
        type: vType,
        subject: String(subject).slice(0, 120),
        style: (existingVisual && existingVisual.style) || 'editorial',
        sourceRequired: existingVisual && typeof existingVisual.sourceRequired === 'boolean' ? existingVisual.sourceRequired : sourceRequired,
        searchQuery: (existingVisual && existingVisual.searchQuery) || String([slide && slide.title, (slide && slide.keywords || []).slice(0, 2).join(' ')].filter(Boolean).join(' ')).slice(0, 120),
        aspectRatio: aspectRatio,
        position: position,
        fit: fit
      },
      visualIntent: (slide && slide.visualIntent) || vType
    };
  }

  function buildVisualSvg(slide, theme, meta) {
    var info = meta || detectVisualAndIcon(slide, 1, theme);
    var bg = '#' + cleanHex(theme && theme.bg, 'F4F7FB');
    var soft = '#' + cleanHex(theme && theme.soft, 'D7E7F8');
    var accent = '#' + cleanHex(theme && theme.accent, '2F80ED');
    var ink = '#' + cleanHex(theme && theme.ink, '183451');
    var iconColor = '#' + cleanHex(info.icon.color, cleanHex(theme && theme.accent, '2F80ED'));
    var type = info.visual.type;
    var label = escapeXml(info.icon.label || '');
    var subject = escapeXml(String(info.visual.subject || '').slice(0, 34));
    var iconInner = ICON_PATHS[info.icon.name] || ICON_PATHS['sparkles'];

    var innerArt = '';
    if (type === 'map') {
      innerArt =
        '<g opacity="0.28" stroke="' + accent + '" stroke-width="1">' +
        '<line x1="20" y1="70" x2="340" y2="70"/><line x1="20" y1="120" x2="340" y2="120"/><line x1="20" y1="170" x2="340" y2="170"/>' +
        '<line x1="80" y1="45" x2="80" y2="215"/><line x1="180" y1="45" x2="180" y2="215"/><line x1="280" y1="45" x2="280" y2="215"/>' +
        '</g>' +
        '<path d="M55 182 Q130 98 190 132 T305 84" fill="none" stroke="' + accent + '" stroke-width="3.5" stroke-dasharray="7 5"/>' +
        '<circle cx="55" cy="182" r="7" fill="' + bg + '" stroke="' + accent + '" stroke-width="3"/>' +
        '<circle cx="190" cy="132" r="26" fill="' + accent + '" opacity="0.16"/>' +
        '<circle cx="305" cy="84" r="8" fill="' + iconColor + '"/>' +
        '<g transform="translate(166,102) scale(2)" fill="none" stroke="' + iconColor + '" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' + iconInner + '</g>';
    } else if (type === 'diagram') {
      innerArt =
        '<rect x="34" y="96" width="84" height="58" rx="12" fill="#FFFFFF" stroke="' + accent + '" stroke-opacity="0.45" stroke-width="1.5"/>' +
        '<rect x="138" y="84" width="84" height="82" rx="14" fill="' + accent + '" fill-opacity="0.14" stroke="' + accent + '" stroke-width="2"/>' +
        '<rect x="242" y="96" width="84" height="58" rx="12" fill="#FFFFFF" stroke="' + accent + '" stroke-opacity="0.45" stroke-width="1.5"/>' +
        '<path d="M118 125 L134 125 M222 125 L238 125" stroke="' + accent + '" stroke-width="2.5" stroke-linecap="round"/>' +
        '<circle cx="76" cy="125" r="10" fill="' + soft + '"/><circle cx="284" cy="125" r="10" fill="' + accent + '" opacity="0.7"/>' +
        '<g transform="translate(156,101) scale(2)" fill="none" stroke="' + iconColor + '" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' + iconInner + '</g>';
    } else if (type === 'chart') {
      innerArt =
        '<line x1="46" y1="186" x2="314" y2="186" stroke="' + ink + '" stroke-opacity="0.25" stroke-width="2"/>' +
        '<rect x="64" y="132" width="38" height="54" rx="6" fill="' + accent + '" opacity="0.45"/>' +
        '<rect x="122" y="96" width="38" height="90" rx="6" fill="' + accent + '" opacity="0.7"/>' +
        '<rect x="180" y="114" width="38" height="72" rx="6" fill="' + accent + '" opacity="0.58"/>' +
        '<rect x="238" y="72" width="38" height="114" rx="6" fill="' + iconColor + '"/>';
    } else {
      innerArt =
        '<circle cx="180" cy="128" r="64" fill="#FFFFFF" fill-opacity="0.72" stroke="' + accent + '" stroke-opacity="0.25" stroke-width="1.5"/>' +
        '<circle cx="180" cy="128" r="46" fill="' + accent + '" fill-opacity="0.12"/>' +
        '<g transform="translate(148,96) scale(2.65)" fill="none" stroke="' + iconColor + '" stroke-width="1.85" stroke-linecap="round" stroke-linejoin="round">' + iconInner + '</g>';
    }

    var svg =
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 360 240" width="360" height="240">' +
      '<rect width="360" height="240" rx="18" fill="' + soft + '"/>' +
      '<rect x="8" y="8" width="344" height="224" rx="14" fill="' + bg + '" fill-opacity="0.55" stroke="' + accent + '" stroke-opacity="0.22" stroke-width="1.5"/>' +
      '<rect x="70" y="18" width="220" height="28" rx="14" fill="' + accent + '" fill-opacity="0.14"/>' +
      '<text x="180" y="36" text-anchor="middle" font-family="Cairo, Arial, sans-serif" font-size="12" font-weight="700" fill="' + iconColor + '">' + label + '</text>' +
      innerArt +
      '<text x="180" y="216" text-anchor="middle" font-family="Cairo, Arial, sans-serif" font-size="11" font-weight="600" fill="' + ink + '" opacity="0.78">' + subject + '</text>' +
      '</svg>';

    return svgToDataUri(svg);
  }

  function resolveSlideLayout(slide, index) {
    if (!slide) return 'bullets';
    if (slide.type === 'cover' || index === 0 || slide.layout === 'cover') return 'cover';
    if (slide.layout && ['code', 'table', 'chart', 'bullets', 'image-left', 'image-right', 'full'].includes(slide.layout)) {
      return slide.layout;
    }
    if (slide.code) return 'code';
    if (slide.table && ((slide.table.headers && slide.table.headers.length) || (slide.table.rows && slide.table.rows.length))) return 'table';
    if (slide.chart && Array.isArray(slide.chart.labels) && slide.chart.labels.length && Array.isArray(slide.chart.values) && slide.chart.values.length) return 'chart';
    return 'bullets';
  }

  function resolveSlideModel(slide, index, theme) {
    var layout = resolveSlideLayout(slide, index);
    var meta = detectVisualAndIcon(slide, index, theme);
    var pos = meta.visual.position;
    if (layout === 'image-right') pos = 'right';
    else if (layout === 'image-left') pos = 'left';
    else if (layout === 'full') pos = 'full';
    meta.visual.position = pos;
    var frame = SLIDE_FRAMES[pos] || SLIDE_FRAMES.left;
    return {
      layout: layout,
      background: '#' + cleanHex(theme && theme.bg, 'F4F7FB'),
      icon: meta.icon,
      visual: meta.visual,
      visualIntent: meta.visualIntent,
      frame: frame
    };
  }

  return {
    ICON_PATHS: ICON_PATHS,
    SLIDE_FRAMES: SLIDE_FRAMES,
    normalizeArabic: normalizeArabic,
    buildIconSvg: buildIconSvg,
    iconDataUri: iconDataUri,
    detectVisualAndIcon: detectVisualAndIcon,
    buildVisualSvg: buildVisualSvg,
    resolveSlideLayout: resolveSlideLayout,
    resolveSlideModel: resolveSlideModel,
    svgToDataUri: svgToDataUri
  };
});
