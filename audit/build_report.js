const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  PageBreak, PageOrientation, LevelFormat, convertInchesToTwip,
  TableOfContents, Footer, PageNumber, ExternalHyperlink
} = require('docx');
const fs = require('fs');

// ---------- palette ----------
const NAVY = '1E3A5F';
const RED = 'B91C1C';
const ORANGE = 'C2410C';
const AMBER = '92400E';
const GREY = '4B5563';
const GREEN = '166534';
const HDRBG = '1E3A5F';
const ROWALT = 'F4F6F8';

const CONTENT_W = 10080; // 12240 - 2*1080

// ---------- helpers ----------
const H1 = (t) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  spacing: { before: 360, after: 160 },
  children: [new TextRun({ text: t, bold: true, size: 30, color: NAVY, font: 'Calibri' })],
});

const H2 = (t) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  spacing: { before: 260, after: 120 },
  children: [new TextRun({ text: t, bold: true, size: 25, color: NAVY, font: 'Calibri' })],
});

const H3 = (t, color) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  spacing: { before: 220, after: 100 },
  children: [new TextRun({ text: t, bold: true, size: 22, color: color || '111827', font: 'Calibri' })],
});

const P = (t, opts = {}) => new Paragraph({
  spacing: { after: opts.after === undefined ? 120 : opts.after },
  alignment: opts.align,
  children: [new TextRun({
    text: t, size: opts.size || 21, color: opts.color || '1F2937',
    bold: opts.bold, italics: opts.italics, font: 'Calibri',
  })],
});

// paragraph built from [text, {bold/color}] segments
const RP = (segments, opts = {}) => new Paragraph({
  spacing: { after: opts.after === undefined ? 120 : opts.after },
  children: segments.map(([text, o = {}]) => new TextRun({
    text, size: o.size || 21, bold: o.bold, italics: o.italics,
    color: o.color || '1F2937', font: 'Calibri',
  })),
});

const BULLET = (t, opts = {}) => new Paragraph({
  numbering: { reference: 'bullets', level: opts.level || 0 },
  spacing: { after: 80 },
  children: [new TextRun({ text: t, size: 21, color: '1F2937', font: 'Calibri', bold: opts.bold })],
});

const NUM = (t) => new Paragraph({
  numbering: { reference: 'numbers', level: 0 },
  spacing: { after: 90 },
  children: [new TextRun({ text: t, size: 21, color: '1F2937', font: 'Calibri' })],
});

// rich bullet from segments
const RBULLET = (segments) => new Paragraph({
  numbering: { reference: 'bullets', level: 0 },
  spacing: { after: 80 },
  children: segments.map(([text, o = {}]) => new TextRun({
    text, size: o.size || 21, bold: o.bold, italics: o.italics,
    color: o.color || '1F2937', font: 'Calibri',
  })),
});

const cell = (text, w, o = {}) => new TableCell({
  width: { size: w, type: WidthType.DXA },
  shading: o.bg ? { type: ShadingType.CLEAR, fill: o.bg, color: 'auto' } : undefined,
  margins: { top: 70, bottom: 70, left: 110, right: 110 },
  verticalAlign: 'center',
  children: [new Paragraph({
    alignment: o.align,
    spacing: { after: 0 },
    children: [new TextRun({
      text: String(text), bold: o.bold, size: o.size || 19,
      color: o.color || (o.header ? 'FFFFFF' : '1F2937'), font: 'Calibri',
    })],
  })],
});

function table(widths, headers, rows, opts = {}) {
  const trs = [];
  trs.push(new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => cell(h, widths[i], { header: true, bold: true, bg: HDRBG, align: i > 0 && opts.centerFrom !== undefined && i >= opts.centerFrom ? AlignmentType.CENTER : undefined })),
  }));
  rows.forEach((r, ri) => {
    const bg = ri % 2 === 1 ? ROWALT : undefined;
    trs.push(new TableRow({
      children: r.map((c, i) => {
        const spec = (c && typeof c === 'object' && !Array.isArray(c)) ? c : { text: c };
        return cell(spec.text, widths[i], {
          bg: spec.bg || bg,
          bold: spec.bold,
          color: spec.color,
          size: spec.size,
          align: spec.align || (opts.centerFrom !== undefined && i >= opts.centerFrom ? AlignmentType.CENTER : undefined),
        });
      }),
    }));
  });
  return new Table({
    columnWidths: widths,
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: 'D1D5DB' },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: 'D1D5DB' },
      left: { style: BorderStyle.SINGLE, size: 4, color: 'D1D5DB' },
      right: { style: BorderStyle.SINGLE, size: 4, color: 'D1D5DB' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: 'E5E7EB' },
      insideVertical: { style: BorderStyle.SINGLE, size: 2, color: 'E5E7EB' },
    },
    rows: trs,
  });
}

const SPACER = (h) => new Paragraph({ spacing: { after: h || 140 }, children: [] });

const RULE = () => new Paragraph({
  spacing: { before: 60, after: 160 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: NAVY } },
  children: [],
});

// callout box
function callout(title, lines, color, bg) {
  const kids = [new Paragraph({
    spacing: { after: 80 },
    children: [new TextRun({ text: title, bold: true, size: 21, color, font: 'Calibri' })],
  })];
  lines.forEach((l) => kids.push(new Paragraph({
    spacing: { after: 60 },
    children: [new TextRun({ text: l, size: 20, color: '1F2937', font: 'Calibri' })],
  })));
  return new Table({
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 2, color: bg },
      bottom: { style: BorderStyle.SINGLE, size: 2, color: bg },
      right: { style: BorderStyle.SINGLE, size: 2, color: bg },
      left: { style: BorderStyle.SINGLE, size: 24, color },
    },
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill: bg, color: 'auto' },
        margins: { top: 130, bottom: 130, left: 180, right: 150 },
        children: kids,
      })],
    })],
  });
}

const SEV = {
  CRITICAL: { color: RED, bg: 'FEE2E2' },
  HIGH: { color: ORANGE, bg: 'FFEDD5' },
  MEDIUM: { color: AMBER, bg: 'FEF3C7' },
  LOW: { color: GREY, bg: 'F3F4F6' },
};
const pill = (label) => ({ text: label, bold: true, color: SEV[label].color, bg: SEV[label].bg, align: AlignmentType.CENTER });

// ============================================================
const children = [];

// ---------- COVER ----------
children.push(SPACER(900));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { after: 80 },
  children: [new TextRun({ text: 'WEBSITE AUDIT REPORT', bold: true, size: 52, color: NAVY, font: 'Calibri' })],
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { after: 40 },
  children: [new TextRun({ text: 'biglysales.com', size: 32, color: '374151', font: 'Calibri' })],
}));
children.push(new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { after: 500 },
  children: [new TextRun({ text: 'Technical health, search visibility, content and usability', size: 21, italics: true, color: GREY, font: 'Calibri' })],
}));

children.push(table([3400, 6680], ['Report detail', 'Value'], [
  ['Prepared for', 'Bigly Sales'],
  ['Date of report', '31 July 2026'],
  ['Site crawl analysed', '26 July 2026 — 452 URLs crawled'],
  ['Scope', 'biglysales.com and all subdomains (app., payment., www.)'],
  ['Data sources', 'Ahrefs Site Audit, Ahrefs Site Explorer, Google Search Console, Google PageSpeed Insights'],
  ['Crawl health score', '92 / 100 (Ahrefs)'],
  ['PageSpeed performance score', '76 mobile  /  84 desktop  (Lighthouse, 31 July 2026)'],
  [{ text: 'Overall business verdict', bold: true }, { text: 'Urgent action required — see Section 2', bold: true, color: RED }],
]));

children.push(SPACER(400));
children.push(callout(
  'The single most important thing in this report',
  [
    'The website is well built and its server is fast — but it has lost 99% of its visibility in Google search over the past 18 months.',
    'Google impressions fell from 650,942 per month (January 2025) to 3,957 per month (April 2026).',
    'The evidence shows pages were removed from Google\'s index rather than out-ranked by competitors. This is recoverable, but the cause must be confirmed in Google Search Console this week.',
    'Everything else in this report — including a mobile page-speed failure worth fixing — is secondary to that.',
  ],
  RED, 'FEF2F2'
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- CONTENTS ----------
children.push(H1('Contents'));
children.push(P('1.  How this audit was carried out (and its limits)'));
children.push(P('2.  Critical finding: collapse in Google visibility'));
children.push(P('3.  High priority: technical faults that remove pages from Google'));
children.push(P('4.  Medium priority: site speed and Core Web Vitals'));
children.push(P('5.  Medium priority: internal links and crawl efficiency'));
children.push(P('6.  Medium priority: page titles, descriptions and headings'));
children.push(P('7.  Medium priority: accessibility'));
children.push(P('8.  Low priority: social sharing previews'));
children.push(P('9.  Low priority: external links, security hardening and minor items'));
children.push(P('10. What could not be checked, and how to enable it'));
children.push(P('11. Prioritised action plan'));

children.push(SPACER(300));
children.push(H2('Issue summary at a glance'));
children.push(P('Counts below are affected URLs from the 26 July 2026 crawl of 452 URLs.'));
children.push(table([2100, 5480, 1250, 1250], ['Severity', 'Area', 'Issues', 'Section'], [
  [pill('CRITICAL'), 'Loss of search visibility / de-indexation', { text: '1', align: AlignmentType.CENTER }, { text: '2', align: AlignmentType.CENTER }],
  [pill('HIGH'), 'Canonical tags pointing to dead pages', { text: '7', align: AlignmentType.CENTER }, { text: '3.1', align: AlignmentType.CENTER }],
  [pill('HIGH'), 'Real pages blocked from Google by "noindex"', { text: '3', align: AlignmentType.CENTER }, { text: '3.2', align: AlignmentType.CENTER }],
  [pill('HIGH'), 'Broken pages (404 errors)', { text: '10', align: AlignmentType.CENTER }, { text: '3.3', align: AlignmentType.CENTER }],
  [pill('HIGH'), 'Indexable pages missing from the sitemap', { text: '49', align: AlignmentType.CENTER }, { text: '3.4', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Pages with no internal links pointing to them', { text: '8', align: AlignmentType.CENTER }, { text: '3.5', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Mobile fails Core Web Vitals (LCP 4.7 s, CLS 0.11)', { text: '2 metrics', align: AlignmentType.CENTER }, { text: '4.3', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Render-blocking resources and unused CSS / JavaScript', { text: '4', align: AlignmentType.CENTER }, { text: '4.4', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Very slow pages (11–13 second response)', { text: '2', align: AlignmentType.CENTER }, { text: '4.2', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Pages linking to redirects', { text: '157', align: AlignmentType.CENTER }, { text: '5', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Images with no alt text', { text: '175', align: AlignmentType.CENTER }, { text: '6.1', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Weak or missing meta descriptions', { text: '28', align: AlignmentType.CENTER }, { text: '6.2', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Title tag problems', { text: '7', align: AlignmentType.CENTER }, { text: '6.3', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Heading (H1) problems', { text: '7', align: AlignmentType.CENTER }, { text: '6.4', align: AlignmentType.CENTER }],
  [pill('MEDIUM'), 'Accessibility failures (contrast, heading order, skip links)', { text: '3', align: AlignmentType.CENTER }, { text: '7', align: AlignmentType.CENTER }],
  [pill('LOW'), 'Incomplete social sharing tags', { text: '49', align: AlignmentType.CENTER }, { text: '8', align: AlignmentType.CENTER }],
  [pill('LOW'), 'Dead external links', { text: '8', align: AlignmentType.CENTER }, { text: '9.1', align: AlignmentType.CENTER }],
  [pill('LOW'), 'Security hardening headers absent (CSP, COOP, Trusted Types)', { text: '3', align: AlignmentType.CENTER }, { text: '9.2', align: AlignmentType.CENTER }],
], { centerFrom: 2 }));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 1. METHOD ----------
children.push(H1('1. How this audit was carried out (and its limits)'));
children.push(P('Being clear about method matters, because it tells you how much weight to put on each finding.'));

children.push(H3('What the findings are based on'));
children.push(RBULLET([['Ahrefs Site Audit crawl of 26 July 2026', { bold: true }], [' — a full crawl of 452 URLs across biglysales.com and its subdomains. This is the source for every technical fault, broken link, and metadata problem listed.']]));
children.push(RBULLET([['Ahrefs Site Explorer', { bold: true }], [' — backlink profile, keyword rankings, and 26 months of organic traffic history.']]));
children.push(RBULLET([['Google Search Console', { bold: true }], [' — real Google impression, click, and average-position data through April 2026. This is Google\'s own data, not an estimate, and it is what makes the Section 2 diagnosis reliable.']]));
children.push(RBULLET([['Google PageSpeed Insights (Lighthouse)', { bold: true }], [' — mobile and desktop tests of the homepage run on 31 July 2026. This is the source for Section 4.3 onward, Section 7, and the security items in Section 9.2.']]));

children.push(H3('What could not be tested', ORANGE));
children.push(P('The environment used for this audit could not open a direct connection to biglysales.com — outbound web access was blocked by network policy. Most findings therefore come from the crawl and analytics data above rather than from loading pages live. The following remain out of reach:'));
children.push(BULLET('Visual design, layout, and how the site looks and behaves on real mobile devices.'));
children.push(BULLET('Whether forms, buttons, and checkout actually work when clicked.'));
children.push(BULLET('Spelling, grammar, and tone of the page copy (Ahrefs blocks page-text access because site ownership is not verified in the Ahrefs project).'));
children.push(BULLET('Real-user (field) Core Web Vitals. Google reports "No Data" for this site, meaning it does not receive enough traffic for Google to publish real-visitor performance data. Section 4 therefore uses laboratory measurements instead.'));
children.push(BULLET('Full SSL and HTTP security header inspection. Lighthouse surfaced three hardening gaps (Section 9.2), but a complete review of certificates and headers was not possible.'));
children.push(BULLET('Accessibility testing beyond what Lighthouse automates — roughly half of accessibility criteria require manual checking, and Lighthouse itself lists ten such items for this site.'));
children.push(P('Section 10 explains how to close the remaining gaps so a follow-up audit can cover them.'));

children.push(H3('One more caveat on timing'));
children.push(P('The crawl is from 26 July 2026, five days before this report. Google Search Console data stops in April 2026 — there is no data for May, June, or July 2026. That gap is itself worth checking (Section 9).'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 2. CRITICAL ----------
children.push(H1('2. Critical finding: collapse in Google visibility'));
children.push(callout(
  'Verdict',
  [
    'Google visibility has fallen by more than 99% since January 2025. The site now ranks for a single keyword — its own brand name, "bigly sales".',
    'The pattern in the data points to pages being dropped from Google\'s index, not to competitors outranking them.',
  ],
  RED, 'FEF2F2'
));
children.push(SPACER(200));

children.push(H2('2.1 What the numbers show'));
children.push(P('This is Google\'s own Search Console data. "Impressions" means the number of times a page from the site appeared in someone\'s search results.'));
children.push(table([2200, 1900, 2200, 1900, 1880], ['Month', 'Clicks', 'Impressions', 'Avg. position', 'Click rate'], [
  ['January 2025', '2,212', '650,942', '49.1', '0.34%'],
  ['March 2025', '1,238', '633,840', '56.1', '0.20%'],
  ['June 2025', '1,053', '620,885', '50.0', '0.17%'],
  ['July 2025', '422', '463,597', '61.1', '0.09%'],
  ['September 2025', '215', '206,619', '65.1', '0.10%'],
  ['October 2025', '191', '56,979', '52.1', '0.34%'],
  ['December 2025', '92', '17,856', '54.9', '0.52%'],
  ['February 2026', '103', '12,419', '45.8', '0.83%'],
  [{ text: 'April 2026', bold: true }, { text: '60', bold: true }, { text: '3,957', bold: true, color: RED }, { text: '45.5', bold: true }, { text: '1.52%', bold: true }],
], { centerFrom: 1 }));
children.push(SPACER(160));
children.push(P('Ahrefs data tells the same story from a different angle:'));
children.push(table([4600, 2740, 2740], ['Measure', 'Peak (Oct 2024)', 'Now (Jul 2026)'], [
  ['Estimated organic visits per month', '1,602', { text: '27', color: RED, bold: true }],
  ['Pages receiving any organic traffic', '668', { text: '10', color: RED, bold: true }],
  ['Keywords the site ranks for', '~1,000s expected', { text: '1 (brand name only)', color: RED, bold: true }],
  ['Estimated value of that traffic per month', '$1,471', { text: '$230', color: RED, bold: true }],
], { centerFrom: 1 }));

children.push(H2('2.2 Why this is de-indexing, not lost rankings'));
children.push(P('This distinction decides what you do next, so it is worth understanding.'));
children.push(RP([
  ['If competitors had simply overtaken the site, average position would get ', {}],
  ['worse', { bold: true, italics: true }],
  [' — pages would slide from page 2 to page 5 — while still appearing in results. That is not what happened.', {}],
]));
children.push(RBULLET([['Impressions fell 99.4%', { bold: true }], [' (650,942 → 3,957).']]));
children.push(RBULLET([['Average position stayed flat and even improved slightly', { bold: true }], [' (49.1 → 45.5).']]));
children.push(RBULLET([['Click-through rate went ', {}], ['up', { bold: true }], [', from 0.34% to 1.52%.']]));
children.push(P('Read together, those three facts mean the pages that remain are ranking about as well as they always did — there are simply far fewer pages able to appear at all. Pages stopped being eligible to show in search results. Meanwhile the number of pages earning traffic fell from 668 to 10.'));

children.push(H2('2.3 It is not a backlink problem'));
children.push(P('A common cause of traffic loss is losing the links that give a site authority. That is not the case here — the link profile is healthy and would normally support strong rankings:'));
children.push(table([5040, 5040], ['Authority measure', 'Current value'], [
  ['Domain Rating (0–100)', '46'],
  ['Live backlinks', '6,558'],
  ['Referring domains (live)', '1,149'],
  ['Referring domains (all time)', '2,078'],
]));
children.push(SPACER(140));
children.push(P('A site with 1,149 referring domains and 452 published pages ranking for exactly one keyword is a strong signal that something is blocking those pages from search, not that the site lacks authority.'));

children.push(H2('2.4 When it happened'));
children.push(BULLET('Gradual erosion began around March 2025 — clicks halved while impressions held steady.'));
children.push(BULLET('The sharp cliff runs from July to October 2025: impressions fell 620,885 → 463,597 → 206,619 → 56,979 in four months.'));
children.push(BULLET('From November 2025 onward the site settles at a very low level and keeps declining slowly.'));
children.push(P('That July–October 2025 window is the period to investigate. It coincides with a run of Google core and spam updates, but confirm the exact dates against Google\'s published ranking-update history before drawing conclusions.'));

children.push(H2('2.5 The three possible causes, and how to tell them apart'));
children.push(P('The data proves the loss of indexation but cannot prove why. There are three realistic explanations, and Google Search Console will distinguish between them in minutes:'));
children.push(table([1000, 3400, 5680], ['#', 'Possible cause', 'How to confirm or rule it out'], [
  ['1', 'A manual penalty from Google', 'Search Console → Security & Manual Actions. If there is a manual action, it will say so explicitly. This takes 30 seconds to check and should be done first.'],
  ['2', 'An algorithmic downgrade for low-value or mass-produced content', 'Search Console → Indexing → Pages. Look for large numbers of pages marked "Crawled – currently not indexed". That status combined with the timing above points this way.'],
  ['3', 'Technical faults removing pages from the index', 'The same Pages report will show pages excluded by "Alternate page with proper canonical tag", "Excluded by noindex tag", or "Not found (404)". Section 3 documents real faults of exactly this kind already present on the site.'],
]));
children.push(SPACER(140));
children.push(callout(
  'Do this first',
  [
    'Open Google Search Console and check two reports: (1) Security & Manual Actions, and (2) Indexing → Pages, reading the exclusion reasons.',
    'Those two screens will tell you which of the three causes above applies. Every other recommendation in this report is secondary to that answer.',
  ],
  NAVY, 'EFF6FF'
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 3. HIGH ----------
children.push(H1('3. High priority: technical faults that remove pages from Google'));
children.push(P('These are confirmed faults found in the crawl. Each one can independently stop a page appearing in search. They need fixing regardless of what Search Console reveals in Section 2.'));

children.push(H2('3.1 Seven pages tell Google to index a page that does not exist'));
children.push(RP([['Severity: ', { bold: true }], ['HIGH', { bold: true, color: ORANGE }]]));
children.push(P('A canonical tag tells Google "the real version of this page lives at this address". On seven live, working pages, that tag points to a URL that returns a 404 error. The effect is that each page instructs Google to ignore it in favour of a page that does not exist — so neither version can rank. These pages are effectively invisible.'));
children.push(table([5040, 5040], ['Live page (returns 200 OK)', 'Its canonical tag points to (returns 404)'], [
  ['/contact-center-ai-trends/', '/customer-experience-statistics-and-trends/'],
  ['/how-ai-brings-more-sales-revenue-in-contact-centers/', '/the-indispensable-role-of-ai-in-call-centers/'],
  ['/the-power-of-ai-in-inbound-calls/', '/the-indispensable-role-of-ai-in-call-centers/'],
  ['/make-more-sales-revenue-with-ai-sales-calls/', '/guide-to-using-ai-in-sales/'],
  ['/how-ai-provides-zero-hold-time-in-call-centers/', '/reducing-call-center-wait-time-with-ai-in-2024-and-beyond/'],
  ['/how-call-center-cost-savings-work/', '/best-ways-to-reduce-your-call-center-costs/'],
  ['/save-more-with-ai-call-center-solutions/', '/how-ai-voice-generators-helps-businesses-save-cost/'],
]));
children.push(SPACER(140));
children.push(RP([['What to do: ', { bold: true }], ['this looks like a content consolidation that was half-completed — the old articles were deleted but the canonical tags still point at them. For each page, either change the canonical tag to point to itself, or restore the deleted target page and redirect properly. Do not leave them as they are.']]));

children.push(H2('3.2 Three genuine content pages are blocked from Google'));
children.push(RP([['Severity: ', { bold: true }], ['HIGH', { bold: true, color: ORANGE }]]));
children.push(P('These pages carry tags instructing search engines not to index them. Two of them are blocked with the most restrictive possible combination — noindex, nofollow, noarchive, nosnippet, and noimageindex — while still being linked to from elsewhere on the site. That combination is unusual and suggests it was applied by accident or left over from a draft.'));
children.push(table([4600, 3100, 2380], ['Page', 'Tags applied', 'Internal links in'], [
  ['/setting-up-a-call-center-in-the-usa/', 'noindex, nofollow, noarchive, nosnippet, noimageindex', { text: '14', align: AlignmentType.CENTER }],
  ['/medical-practice-for-after-hours-answering-services/', 'noindex, nofollow, noarchive, nosnippet, noimageindex', { text: '6', align: AlignmentType.CENTER }],
  ['/affiliate-summit-east-2026/', 'noindex, follow', { text: '1', align: AlignmentType.CENTER }],
]));
children.push(SPACER(140));
children.push(RP([['What to do: ', { bold: true }], ['confirm whether these pages are meant to be public. If they are, remove the noindex tags. The first two are being actively linked to from 14 and 6 places on the site respectively, which strongly suggests they are meant to be found.']]));
children.push(P('Separately, six category and author listing pages carry noindex. For blog category pages that is often a deliberate choice and is usually fine — just confirm it was deliberate.'));

children.push(H2('3.3 Ten pages return 404 errors'));
children.push(RP([['Severity: ', { bold: true }], ['HIGH', { bold: true, color: ORANGE }], [' for the first three items; the rest are cosmetic.']]));
children.push(P('Three of these are real problems that a visitor or Google could hit:'));
children.push(table([1000, 4600, 4480], ['#', 'Broken URL', 'Why it matters'], [
  ['1', '/personalized-email-recommendations-powered-by-ai/', 'Linked from the live article /difference-between-a-hot-call-and-a-cold-call/. A reader clicking that link hits a dead end.'],
  ['2', '/privacy-policy/_wp_link_placeholder', 'A WordPress editing artefact left inside the published Privacy Policy page — an unfinished link that was saved live. Visible on a legal page, which looks careless.'],
  ['3', '/how-to-build-outbound-ai-campaign/)', 'A stray closing bracket was included in a link, creating a malformed URL. Classic copy-paste error from Markdown.'],
]));
children.push(SPACER(140));
children.push(P('The remaining seven 404s are old article URLs that were deleted — the same ones referenced by the broken canonical tags in Section 3.1. Fixing 3.1 resolves them.'));
children.push(RP([['One to ignore: ', { bold: true }], ['nine pages link to /cdn-cgi/l/email-protection, which returns 404. This is Cloudflare\'s email-obfuscation endpoint, present because email addresses on the site are being protected from scrapers. It is normal, harmless, and should be excluded from future audits rather than "fixed".']]));

children.push(H2('3.4 Forty-nine indexable pages are missing from the sitemap'));
children.push(RP([['Severity: ', { bold: true }], ['HIGH', { bold: true, color: ORANGE }]]));
children.push(P('A sitemap is the list of pages you are asking Google to crawl. Forty-nine pages that are allowed to be indexed are absent from it, so Google has to find them on its own. Given the indexation problem in Section 2, every page you want indexed should be listed explicitly.'));
children.push(P('The missing pages are mostly blog category pages (/category/ai-voice/, /category/call-center/, /category/compliance/, /category/sales/, and around a dozen more), author archive pages, their pagination pages, and the app.biglysales.com login and terms pages.'));
children.push(RP([['What to do: ', { bold: true }], ['regenerate the sitemap so it includes every page you want indexed, then resubmit it in Search Console. If the category pages are deliberately set to noindex (Section 3.2), they should be excluded from the sitemap too — a sitemap listing noindexed pages sends Google contradictory instructions.']]));

children.push(H2('3.5 Eight pages have no internal links pointing to them'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }]]));
children.push(P('These pages exist and work, but nothing on the site links to them. Visitors cannot navigate to them and Google struggles to find or value them. Four are campaign landing pages, which may be intentional if they are used only in paid ads — but /services/ and /resources/ being unreachable is almost certainly a navigation oversight.'));
children.push(table([5040, 2520, 2520], ['Orphaned page', 'Word count', 'Likely intent'], [
  ['/services/', { text: '501', align: AlignmentType.CENTER }, 'Should be in main navigation'],
  ['/resources/', { text: '231', align: AlignmentType.CENTER }, 'Should be in main navigation'],
  ['/affiliate-area/', { text: '267', align: AlignmentType.CENTER }, 'Check — affiliate portal'],
  ['/thank-you-2/', { text: '661', align: AlignmentType.CENTER }, 'Duplicate thank-you page?'],
  ['/bigly-landing/', { text: '437', align: AlignmentType.CENTER }, 'Paid campaign page'],
  ['/bigly-landing-roi/', { text: '421', align: AlignmentType.CENTER }, 'Paid campaign page'],
  ['/bigly-landing-compliance/', { text: '417', align: AlignmentType.CENTER }, 'Paid campaign page'],
  ['/bigly-landing-human/', { text: '411', align: AlignmentType.CENTER }, 'Paid campaign page'],
]));
children.push(SPACER(140));
children.push(P('Note the name /thank-you-2/ — the "-2" suffix suggests a duplicate page was created accidentally in WordPress. Worth checking whether an original /thank-you/ also exists and which one your forms actually use.'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 4. SPEED ----------
children.push(H1('4. Medium priority: site speed and Core Web Vitals'));
children.push(H2('4.1 The server is fast'));
children.push(P('The homepage server responds in 90 milliseconds and delivers its HTML in 159 milliseconds — comfortably quick. Most pages measured are in the same healthy range.'));
children.push(table([5040, 2520, 2520], ['Homepage measure', 'Value', 'Assessment'], [
  ['Time to first byte', '90 ms', { text: 'Excellent', color: GREEN, bold: true }],
  ['HTML delivered in', '159 ms', { text: 'Excellent', color: GREEN, bold: true }],
  ['HTML size (uncompressed)', '259 KB', { text: 'Slightly heavy', color: AMBER }],
]));
children.push(P('Hold on to that figure, because Section 4.3 shows the page still takes 4.7 seconds to render on mobile. The two facts are not in conflict — they locate the problem precisely.'));

children.push(H2('4.2 Two pages are dangerously slow'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }]]));
children.push(P('Two pages take 11 to 13 seconds before the server sends anything at all. Most visitors abandon a page after about three seconds, so in practice almost nobody waits for these. Because the delay is in the server response — not in images or scripts — the cause is server-side: an unoptimised database query, a slow plugin, or a missing cache rule.'));
children.push(table([5300, 1800, 1500, 1480], ['Page', 'Time to first byte', 'Total load', 'Page size'], [
  ['/how-to-reduce-abandoned-calls-in-your-call-center/', { text: '10,988 ms', color: RED, bold: true, align: AlignmentType.CENTER }, { text: '11,010 ms', align: AlignmentType.CENTER }, { text: '29 KB', align: AlignmentType.CENTER }],
  ['/category/web-and-apps/', { text: '13,325 ms', color: RED, bold: true, align: AlignmentType.CENTER }, { text: '13,357 ms', align: AlignmentType.CENTER }, { text: '20 KB', align: AlignmentType.CENTER }],
]));
children.push(SPACER(140));
children.push(RP([['What to do: ', { bold: true }], ['the pages are tiny (20–29 KB), so this is not a content-weight issue. Ask your host to check slow query logs for these two URLs, and confirm page caching is applied to category archive pages. Both pages appear to be bypassing the cache.']]));

children.push(H2('4.3 Mobile fails Core Web Vitals; desktop passes'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }]]));
children.push(P('Core Web Vitals are Google\'s three measures of real-world page experience: how fast the main content appears, how stable the layout is, and how quickly the page responds. They are a ranking input, and they strongly affect whether visitors stay.'));
children.push(P('Google indexes and ranks using the mobile version of a site, so the mobile column below is the one that matters for search. It is failing.'));
children.push(table([3180, 1700, 1700, 1800, 1700], ['Metric', 'Mobile', 'Desktop', 'Good is', 'Mobile verdict'], [
  [{ text: 'Largest Contentful Paint', bold: true }, { text: '4.7 s', bold: true, color: RED }, '1.2 s', '≤ 2.5 s', { text: 'POOR', bold: true, color: RED, bg: 'FEE2E2' }],
  [{ text: 'Cumulative Layout Shift', bold: true }, { text: '0.11', bold: true, color: AMBER }, '0.004', '≤ 0.10', { text: 'Needs work', bold: true, color: AMBER, bg: 'FEF3C7' }],
  ['First Contentful Paint', { text: '2.4 s', color: AMBER }, '0.6 s', '≤ 1.8 s', { text: 'Needs work', color: AMBER }],
  ['Speed Index', { text: '3.9 s', color: AMBER }, '1.1 s', '≤ 3.4 s', { text: 'Needs work', color: AMBER }],
  ['Total Blocking Time', { text: '40 ms', color: GREEN }, { text: '320 ms', color: AMBER, bold: true }, '≤ 200 ms', { text: 'Good', color: GREEN }],
  [{ text: 'Overall performance score', bold: true }, { text: '76', bold: true, color: AMBER }, { text: '84', bold: true, color: AMBER }, '90+', { text: '—', align: AlignmentType.CENTER }],
], { centerFrom: 1 }));
children.push(SPACER(160));
children.push(P('Mobile Largest Contentful Paint at 4.7 seconds sits in Google\'s "poor" band — nearly four times the desktop figure. Together with a layout shift score above the 0.10 threshold, the mobile experience would not pass a Core Web Vitals assessment.'));
children.push(P('Note the one metric where desktop is worse: Total Blocking Time of 320 ms against 40 ms on mobile. That is unusual and points to the desktop version loading substantially more JavaScript — confirmed in Section 4.4.'));

children.push(H2('4.4 Where the mobile time is going'));
children.push(P('This is the key insight, and it tells you where to spend effort. The server delivers the page in 159 milliseconds (Section 4.1), yet mobile takes 4.7 seconds to show its main content. The delay is almost entirely in what happens after the HTML arrives: stylesheets and scripts that block rendering.'));
children.push(P('Lighthouse quantifies the opportunities. Ordered by payoff:'));
children.push(table([700, 4200, 1900, 1900, 1380], ['#', 'Opportunity', 'Mobile saving', 'Desktop saving', 'Effort'], [
  ['1', 'Eliminate render-blocking requests', { text: '1,010 ms', bold: true, color: RED }, '570 ms', 'Medium'],
  ['2', 'Reduce unused JavaScript', '88 KiB', { text: '407 KiB', bold: true, color: RED }, 'Medium'],
  ['3', 'Reduce unused CSS', '64 KiB', '64 KiB', 'Medium'],
  ['4', 'Use efficient cache lifetimes', '33 KiB', '33 KiB', { text: 'Low', color: GREEN }],
  ['5', 'Improve image delivery', '11 KiB', '11 KiB', { text: 'Low', color: GREEN }],
  ['6', 'Fix font display', '10 ms', '10 ms', { text: 'Low', color: GREEN }],
], { centerFrom: 2 }));
children.push(SPACER(160));
children.push(RP([['Start with render-blocking resources. ', { bold: true }], ['Recovering a full second on mobile is the largest single win available anywhere in this report\'s performance findings, and it improves First Contentful Paint and Largest Contentful Paint together. In practice: inline the small amount of CSS needed to paint the top of the page, load the rest asynchronously, and add "defer" to scripts that are not needed immediately.']]));
children.push(P('Two further diagnostics appear on both form factors and are worth passing to a developer: a forced reflow (a script reads layout measurements mid-render, forcing the browser to recalculate) and a deep network dependency chain. Desktop also reports 1.9 seconds of JavaScript execution and 4.1 seconds of main-thread work, which is what produces its 320 ms blocking time.'));

children.push(H2('4.5 The mobile layout shift'));
children.push(P('Cumulative Layout Shift measures content jumping around as the page loads — the reason a visitor taps the wrong button. Desktop scores an excellent 0.004, but mobile scores 0.11, above the 0.10 threshold. Because desktop is clean, this is specific to the mobile layout.'));
children.push(P('The usual causes, in order of likelihood: an image or embed without width and height attributes, so the browser cannot reserve space for it; a web font swapping in and re-flowing text; or a banner or notice inserted above existing content after load. Lighthouse\'s "Layout shift culprits" section names the specific element — expand it in the PageSpeed Insights report to confirm which applies.'));

children.push(H2('4.6 Two caveats on these figures'));
children.push(BULLET('These are laboratory measurements from a single test run of the homepage only. Lighthouse scores vary by several points between runs, so treat 76 and 84 as approximate. They do not cover the two very slow pages in Section 4.2, whose problem is server-side and would not appear in this test.'));
children.push(BULLET('Google reports "No Data" for real-user performance on this site, meaning it does not receive enough traffic to generate field measurements. That absence is itself consistent with the traffic collapse in Section 2 — and it means these lab figures are currently the only performance data available.'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 5. LINKS ----------
children.push(H1('5. Medium priority: internal links and crawl efficiency'));

children.push(H2('5.1 Your main call-to-action link is wrong site-wide'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }], [' — but it is the easiest high-value fix in this report.']]));
children.push(P('The site links to /try-now (without a trailing slash) from 174 places — almost certainly a button in the site template. That URL redirects to /try-now/ (with the slash). So every visitor clicking your primary call-to-action makes two requests instead of one, and Google wastes crawl effort following the redirect on every page.'));
children.push(table([5040, 5040], ['Detail', 'Value'], [
  ['Link used in template', '/try-now  (301 redirect)'],
  ['Where it actually resolves to', '/try-now/  (200 OK)'],
  ['Number of internal links affected', '174'],
]));
children.push(SPACER(140));
children.push(RP([['What to do: ', { bold: true }], ['edit the link in the theme or page builder to point at /try-now/ directly. One change fixes 174 links and removes a redirect from your most important conversion path.']]));

children.push(H2('5.2 One hundred and fifty-seven pages link to redirects'));
children.push(P('Beyond the call-to-action above, 157 pages contain links pointing at URLs that redirect elsewhere. Individually harmless; collectively they waste crawl budget, which matters a great deal for a site currently struggling to get indexed. Other examples found include /contact (redirects to /contact/) and /how-ai-voice-agents-ensure-tcpa-compliance/ (redirects to /tcpa-compliance-managed-ai-sales/).'));
children.push(RP([['What to do: ', { bold: true }], ['update internal links to point at final destinations. Prioritise links that appear in templates, since those repeat across every page.']]));

children.push(H2('5.3 Internal authority is thin on blog content'));
children.push(P('Ahrefs scores each page\'s internal authority. The homepage and a handful of key pages score 42–61, but the large majority of blog articles sit at 21 — meaning almost no internal links flow to them. Three pages have just one internal link pointing in, and 42 pages receive a confusing mix of "nofollow" and normal internal links.'));
children.push(RP([['What to do: ', { bold: true }], ['add contextual links from strong pages (homepage, /features/, high-authority articles) to the articles you most want to rank. Also review why internal links are marked "nofollow" — internal links generally should not be.']]));

children.push(H2('5.4 Backlinks are slowly decaying'));
children.push(P('At least ten pages lost referring domains between crawls, and in most cases they lost the only one they had — including /try-now/, /contact/, /ai-voice-agent-for-real-estate/, /contact-center-ai-pricing/, and /tcpa-consent-ai-voice-calls/. This is normal attrition rather than an emergency, but with no new link acquisition it compounds over time.'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 6. ON-PAGE ----------
children.push(H1('6. Medium priority: page titles, descriptions and headings'));

children.push(H2('6.1 One hundred and seventy-five images have no alt text'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }], [' — and probably a single fix.']]));
children.push(P('Alt text describes an image for screen-reader users and for Google Images. 175 images across the site are missing it. Crucially, the pattern is almost always exactly one image per page, across roughly 175 different pages — which means it is very likely the same template image (a logo, icon, or author avatar) repeated site-wide, not 175 separate editorial mistakes.'));
children.push(RP([['What to do: ', { bold: true }], ['find the image that appears once on every page in the theme template and add alt text to it there. That single change should clear the large majority of the 175 instances. This is both an accessibility obligation and an SEO benefit.']]));

children.push(H2('6.2 Meta descriptions: 6 missing, 19 too short, 18 auto-generated and broken'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }]]));
children.push(P('The meta description is the snippet shown under your title in Google results. It does not affect rankings directly, but it heavily affects whether people click.'));
children.push(H3('Missing entirely (6 pages)'));
children.push(P('app.biglysales.com/login, /terms, /terms/platform, /terms/privacy, plus biglysales.com/resources/ and /affiliate-terms-and-conditions/.'));
children.push(H3('Auto-generated boilerplate that reads as broken English (18 pages)'));
children.push(P('Every blog category page carries a templated description that repeats itself and does not form a proper sentence. Actual examples from the crawl:'));
children.push(new Paragraph({
  spacing: { after: 100, before: 60 },
  indent: { left: 360 },
  children: [new TextRun({ text: '"This Category Page contains Articles related to AI Voice and this is of AI Voice"', italics: true, size: 20, color: '374151', font: 'Calibri' })],
}));
children.push(new Paragraph({
  spacing: { after: 100 },
  indent: { left: 360 },
  children: [new TextRun({ text: '"This Category Page contains Articles related to Lead Generation and this is of Lead Generation"', italics: true, size: 20, color: '374151', font: 'Calibri' })],
}));
children.push(new Paragraph({
  spacing: { after: 140 },
  indent: { left: 360 },
  children: [new TextRun({ text: '"This Category Page contains Articles related to AI Voice and this is | Page 4 of 7 of AI Voice"', italics: true, size: 20, color: '374151', font: 'Calibri' })],
}));
children.push(P('The phrase "and this is of" is a template error — a placeholder that was never completed. If any of these pages are indexed, this text is what searchers see. It reads as low-quality and unfinished, which is exactly the impression to avoid given the indexation problems in Section 2.'));
children.push(RP([['What to do: ', { bold: true }], ['rewrite the category description template so it produces a real sentence, and write custom descriptions of 120–155 characters for the six pages that have none. The homepage description (145 characters) is well written and can serve as the model.']]));

children.push(H2('6.3 Title tag problems (7 pages)'));
children.push(H3('Duplicated brand name, too long (3 pages)'));
children.push(P('Three campaign landing pages end with "| Bigly | Bigly Sales" — the brand appears twice, and the titles run to 82–87 characters, so Google will cut them off mid-sentence.'));
children.push(table([7000, 1540, 1540], ['Current title', 'Length', 'Limit'], [
  ['TCPA Compliant AI Outbound Calling | Scale Without Legal Risk | Bigly | Bigly Sales', { text: '83', align: AlignmentType.CENTER, color: RED }, { text: '~60', align: AlignmentType.CENTER }],
  ['AI Voice Agents for Sales | Your Best Rep Cloned a Thousand Times | Bigly | Bigly Sales', { text: '87', align: AlignmentType.CENTER, color: RED }, { text: '~60', align: AlignmentType.CENTER }],
  ['AI Outbound Platform for Founders | Launch 1,000 Sales Calls | Bigly | Bigly Sales', { text: '82', align: AlignmentType.CENTER, color: RED }, { text: '~60', align: AlignmentType.CENTER }],
]));
children.push(SPACER(140));
children.push(P('The likely cause is a manual "| Bigly" typed into the page title while the SEO plugin also appends "| Bigly Sales" automatically. Remove the manual suffix and shorten each title to roughly 60 characters.'));

children.push(H3('Wrong or generic titles on the app subdomain (4 pages)'));
children.push(P('The four app.biglysales.com pages have weak titles, and one is simply incorrect — the login page is titled "Sign Up", which is a different action and will confuse both users and search engines.'));
children.push(table([4200, 2900, 2980], ['Page', 'Current title', 'Problem'], [
  ['app.biglysales.com/login', '"Sign Up"', { text: 'Wrong label — it is the login page', color: RED }],
  ['app.biglysales.com/terms', '"Bigly Sales"', 'Generic — no page description'],
  ['app.biglysales.com/terms/platform', '"Bigly Sales"', 'Generic — duplicate of above'],
  ['app.biglysales.com/terms/privacy', '"Bigly Sales"', 'Generic — duplicate of above'],
]));

children.push(H2('6.4 Heading problems (7 pages)'));
children.push(P('An H1 is the main headline of a page. Each page should have exactly one, so both readers and Google know what the page is about.'));
children.push(H3('No H1 at all (4 pages)'));
children.push(P('All four app.biglysales.com pages — login, terms, terms/platform, terms/privacy — have no H1 heading and no meta description. They read to a search engine as pages with no identifiable subject.'));
children.push(H3('Multiple H1s (3 pages)'));
children.push(table([5040, 1400, 3640], ['Page', 'H1 count', 'Detail'], [
  ['/features/', { text: '2', align: AlignmentType.CENTER, color: AMBER }, '"Everything Bigly does…" and "Run your campaigns from your pocket"'],
  ['/legal-compliance/', { text: '2', align: AlignmentType.CENTER, color: AMBER }, '"Legal Compliance" and "Fully Compliant with TCPA, HIPAA, FCC…"'],
  ['/ai-strategies-for-maximizing-sales/', { text: '5', align: AlignmentType.CENTER, color: RED }, 'Five competing H1s — section headings were marked up as H1 instead of H2'],
]));
children.push(SPACER(140));
children.push(RP([['What to do: ', { bold: true }], ['keep the first H1 on each page and demote the rest to H2. The five-H1 article is the clearest case: those are section headings and belong at H2.']]));
children.push(RP([['Independently confirmed: ', { bold: true, color: GREEN }], ['Google Lighthouse separately flagged "heading elements are not in a sequentially-descending order" on the homepage (Section 7.1). Two different tools found the same structural problem by different means, which raises confidence that this is real and worth fixing. One correction improves both search clarity and screen-reader navigation.']]));

children.push(H2('6.5 What is already correct'));
children.push(P('Worth stating plainly, because it shows the foundations are sound:'));
children.push(BULLET('The homepage is well optimised — a 51-character title, a 145-character description, exactly one H1, and 1,429 words of content.'));
children.push(BULLET('Structured data is rich and valid on the homepage: Organization, SoftwareApplication, FAQPage, VideoObject, WebSite, and Person markup all present, with no validation errors.'));
children.push(BULLET('Blog articles are substantial — many run 3,000 to 6,500 words. Only one page across the whole site was flagged for thin content.'));
children.push(BULLET('No duplicate content, duplicate title, or duplicate H1 issues were detected anywhere on the site.'));
children.push(BULLET('HTTPS is correctly enforced, and www.biglysales.com properly redirects to the main domain.'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 7. ACCESSIBILITY ----------
children.push(H1('7. Medium priority: accessibility'));
children.push(RP([['Severity: ', { bold: true }], ['MEDIUM', { bold: true, color: AMBER }]]));
children.push(P('Google Lighthouse scores the homepage 94 out of 100 for accessibility — a good result with three genuine failures. Accessibility matters for three reasons: real users with visual or motor impairments are excluded by these faults, they carry legal exposure under the ADA and equivalent legislation, and several of them overlap with SEO.'));

children.push(H2('7.1 The three failures'));
children.push(table([2600, 4200, 3280], ['Issue', 'What it means', 'Who it affects'], [
  [{ text: 'Insufficient colour contrast', bold: true }, 'Background and foreground colours do not meet the minimum contrast ratio. Usually light-grey body text, or text placed over a busy hero image.', 'Anyone with low vision, colour blindness, or reading on a phone in sunlight — a large share of visitors.'],
  [{ text: 'Headings not in sequential order', bold: true }, 'Heading levels skip or repeat rather than descending in order. Confirms the multiple-H1 problem in Section 6.4.', 'Screen-reader users, who navigate by jumping between headings. Also affects how Google interprets page structure.'],
  [{ text: 'Skip links are not focusable', bold: true }, 'The "skip to content" link cannot receive keyboard focus, so it does not work.', 'Keyboard-only and screen-reader users, who must otherwise tab through the entire navigation on every page.'],
]));
children.push(SPACER(160));
children.push(RP([['What to do: ', { bold: true }], ['all three are contained, front-end fixes. Raise the text colour contrast to at least 4.5:1 for body text (a free contrast checker will confirm exact values), correct the heading order as already planned in Section 6.4, and make the skip link keyboard-focusable. Together these are perhaps two hours of work and would take the score close to 100.']]));

children.push(H2('7.2 What is already correct'));
children.push(BULLET('All heading elements contain content — no empty headings.'));
children.push(BULLET('Twenty-four accessibility checks pass, and the image alt-text situation is a single template fix (Section 6.1) rather than a widespread editorial problem.'));
children.push(BULLET('Video elements were checked for caption tracks. If the homepage video carries meaningful spoken content, confirm captions are present — this is one of the items Lighthouse cannot judge automatically.'));

children.push(H2('7.3 An important limit on this score'));
children.push(P('A 94 is not a clean bill of health. Automated tools can only test roughly half of the recognised accessibility criteria — Lighthouse itself lists ten additional items for this site that require a human to check, covering things like keyboard navigation order, focus visibility, and whether interactive elements are genuinely operable. If accessibility compliance matters to the business, a manual audit is the necessary next step; this section is a floor, not a ceiling.'));

// ---------- 8. SOCIAL ----------
children.push(H1('8. Low priority: social sharing previews'));
children.push(RP([['Severity: ', { bold: true }], ['LOW', { bold: true, color: GREY }]]));
children.push(P('Open Graph tags control how a link looks when shared on LinkedIn, Facebook, Slack, or WhatsApp. Where the image tag is missing, the link appears as a bare text row with no picture, which measurably reduces clicks.'));
children.push(table([5040, 2520, 2520], ['Issue', 'Pages affected', 'Effect when shared'], [
  ['Open Graph image missing', { text: '45', align: AlignmentType.CENTER }, 'No picture in the preview'],
  ['Open Graph tags missing entirely', { text: '4', align: AlignmentType.CENTER }, 'No preview at all'],
  ['X / Twitter card missing', { text: '4', align: AlignmentType.CENTER }, 'Plain link on X'],
]));
children.push(SPACER(140));
children.push(P('Affected pages are mainly the blog category pages, /affiliates/, /affiliate-login/, and /blog-news/. The tags are partly present — titles and URLs are set correctly — but the image is absent. The homepage is configured correctly and uses a large summary card, so the mechanism works; it simply is not applied elsewhere.'));
children.push(RP([['What to do: ', { bold: true }], ['set a default fallback Open Graph image in your SEO plugin so any page without a specific image inherits a branded one. That is a single setting and resolves most of the 45.']]));

// ---------- 9. MINOR ----------
children.push(H1('9. Low priority: external links, security hardening and minor items'));

children.push(H2('9.1 Eight external links point to pages returning errors'));
children.push(P('These outbound links appear to be broken. Note an important caveat: several of these domains routinely block automated crawlers, so some will work fine in a normal browser and are false positives. Each needs a manual click to confirm.'));
children.push(table([6600, 3480], ['External link target', 'Assessment'], [
  ['elevenlabs.io/blog/ai-vs-traditional-call-centers-cost-comparison', 'Likely genuinely moved'],
  ['gartner.com/reviews/market/workforce-management-applications', 'Probably blocks crawlers — verify'],
  ['gartner.com/reviews/market/contact-center-as-a-service', 'Probably blocks crawlers — verify'],
  ['indeed.com/career-advice/career-development/call-abandonment', 'Probably blocks crawlers — verify'],
  ['support.apple.com/en-gb/guide/safari/welcome/mac', 'Probably blocks crawlers — verify'],
  ['customercontactweek.com/ccw-lasvegas/', 'Likely genuinely moved (event page)'],
  ['help.opera.com/en/latest/security-and-privacy/', 'Likely genuinely moved'],
  ['rirealtors.org/…/Homebuyers_and_sellers_trend_2025.pdf', 'Likely genuinely moved (PDF)'],
]));

children.push(H2('9.2 Three security hardening gaps'));
children.push(P('Lighthouse scores the site 96 out of 100 for Best Practices and lists three security items. An important qualification: these are informational checks that do not affect the score and are not vulnerabilities in themselves. They are defence-in-depth measures — worth adding when convenient, not urgent.'));
children.push(table([3400, 3400, 3280], ['Missing protection', 'What it would guard against', 'Priority'], [
  ['Content Security Policy effective against XSS', 'Limits which scripts the browser will execute, reducing the damage if a malicious script is ever injected — for example through a compromised plugin.', { text: 'Low', color: GREY }],
  ['Cross-Origin Opener Policy (COOP)', 'Stops other sites that open yours in a window from retaining a reference to it.', { text: 'Low', color: GREY }],
  ['Trusted Types for DOM-based XSS', 'Prevents scripts writing unsafe content directly into the page.', { text: 'Low', color: GREY }],
]));
children.push(SPACER(140));
children.push(P('For a WordPress site handling lead-generation forms, a Content Security Policy is the most worthwhile of the three, and most security plugins can add one. Apply it carefully: an overly strict policy can break analytics and embedded scripts.'));

children.push(H2('9.3 Browser console errors'));
children.push(P('Lighthouse reports that browser errors were logged to the console on the homepage. This is worth ten minutes of a developer\'s attention, because console errors occasionally indicate something functional failing quietly — a form handler, a tracking pixel, or a chat widget. Open the homepage in Chrome, press F12, and read the Console tab. It may be harmless third-party noise; it may be a broken conversion path. Given that this audit could not test whether forms actually submit, this is the closest available signal.'));

children.push(H2('9.4 Other minor items'));
children.push(BULLET('payment.biglysales.com blocks all crawling in its robots.txt. For a payment subdomain this is very likely deliberate — just confirm it is intended.'));
children.push(BULLET('159 pages have not been submitted via IndexNow. With the indexation problems in Section 2, enabling IndexNow gives Bing and Yandex a faster signal when pages change. Minor, but nearly free.'));
children.push(BULLET('Structured data was reported valid by Lighthouse, and the homepage carries rich, error-free schema markup. The two pages flagged by Ahrefs for schema validation warnings returned no actual errors on inspection, so this appears to be a non-issue — worth one spot check in Google\'s Rich Results Test.'));
children.push(BULLET('Lighthouse scores the homepage 100 out of 100 for SEO. That is a meaningful result: it means on-page technical SEO is not what is suppressing this site, which supports the Section 2 conclusion that the cause lies in indexation or content quality rather than page-level optimisation.'));
children.push(BULLET('Ahrefs\' AI-content detection is switched off for most pages. The handful that were scanned came back "Low" or "Moderate". This is too small a sample to draw any conclusion about content quality — see Section 10.'));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 9. GAPS ----------
children.push(H1('10. What could not be checked, and how to enable it'));
children.push(P('Performance data, originally a gap in this audit, has since been supplied by PageSpeed Insights and is covered in Section 4. Four gaps remain.'));
children.push(table([2900, 3540, 3640], ['Missing data', 'Why it is unavailable', 'How to enable it'], [
  ['Real-user (field) Core Web Vitals', 'Google reports "No Data" — the site no longer receives enough traffic for Google to publish real-visitor performance measurements. This is a symptom of the Section 2 traffic collapse, not a configuration error.', 'This returns on its own once traffic recovers. Until then, the laboratory figures in Section 4 are the best available. Consider adding your own real-user monitoring.'],
  ['Page text, spelling, grammar, and copy review', 'Ahrefs blocks content-level access because the project is marked unverified.', 'Verify domain ownership for the "Bigly Sales" project in Ahrefs (it currently shows verified: false, owned by social@biglysales.com).'],
  ['Google Search Console data for May–July 2026', 'Search Console data stops at April 2026 — three months missing.', 'Re-authorise the Search Console connection in Ahrefs, and confirm the property is still verified in Search Console itself.'],
  ['Form behaviour, visual layout, and full security review', 'This audit environment was blocked by network policy from opening biglysales.com directly. Lighthouse covered performance and accessibility, but cannot test whether a form actually submits.', 'Submit each key form manually and confirm the lead arrives. Section 9.3 (console errors) is the nearest available proxy in the meantime.'],
]));
children.push(SPACER(160));
children.push(callout(
  'A note on the AI-content question',
  [
    'Given the pattern in Section 2, content quality is a plausible cause and needs to be assessed properly. Ahrefs\' AI-content detection is currently switched off for nearly all pages, so this report cannot judge it.',
    'Enabling that feature, plus verifying ownership so page text becomes readable, would let a follow-up audit answer the question directly rather than by inference.',
  ],
  NAVY, 'EFF6FF'
));

children.push(new Paragraph({ children: [new PageBreak()] }));

// ---------- 10. ACTION PLAN ----------
children.push(H1('11. Prioritised action plan'));
children.push(P('Ordered by impact against effort. The first block matters far more than everything after it.'));

children.push(H2('Do this week — diagnose and stop the bleeding'));
children.push(table([700, 4340, 2520, 2520], ['#', 'Action', 'Effort', 'Why it matters'], [
  ['1', 'Check Search Console → Security & Manual Actions, and Indexing → Pages exclusion reasons.', { text: '30 minutes', align: AlignmentType.CENTER }, { text: 'Determines the cause of a 99% traffic loss', color: RED, bold: true }],
  ['2', 'Fix the 7 canonical tags pointing to 404 pages (Section 3.1).', { text: '1 hour', align: AlignmentType.CENTER }, 'Makes 7 invisible pages eligible again'],
  ['3', 'Remove noindex from the 2 real content pages that have 14 and 6 internal links (Section 3.2).', { text: '15 minutes', align: AlignmentType.CENTER }, 'Unblocks genuine content'],
  ['4', 'Remove the _wp_link_placeholder link from the Privacy Policy and fix the broken link in the hot-call article.', { text: '15 minutes', align: AlignmentType.CENTER }, 'Removes visible errors'],
], { centerFrom: 2 }));

children.push(SPACER(200));
children.push(H2('Next two weeks — recover crawl efficiency and indexation'));
children.push(table([700, 4340, 2520, 2520], ['#', 'Action', 'Effort', 'Why it matters'], [
  ['5', 'Change the site-wide /try-now link to /try-now/ in the template (Section 5.1).', { text: '10 minutes', align: AlignmentType.CENTER }, 'Fixes 174 links at once; speeds up your main CTA'],
  ['6', 'Regenerate and resubmit the sitemap covering all 49 missing pages (Section 3.4).', { text: '1 hour', align: AlignmentType.CENTER }, 'Tells Google explicitly what to index'],
  ['7', 'Add alt text to the repeated template image (Section 6.1).', { text: '15 minutes', align: AlignmentType.CENTER }, 'Clears ~175 warnings; accessibility fix'],
  ['8', 'Rewrite the category meta description template to remove "and this is of" (Section 6.2).', { text: '1 hour', align: AlignmentType.CENTER }, 'Removes broken English from 18 pages'],
  ['9', 'Fix titles, H1s and descriptions on the 4 app.biglysales.com pages, including the "Sign Up" login title.', { text: '1 hour', align: AlignmentType.CENTER }, 'Corrects a factually wrong page title'],
  ['10', 'Demote extra H1s to H2 on the 3 affected pages (Section 6.4).', { text: '30 minutes', align: AlignmentType.CENTER }, 'Clarifies page topic for Google'],
  ['11', 'Trim the 3 over-long landing page titles and remove the duplicated "| Bigly".', { text: '20 minutes', align: AlignmentType.CENTER }, 'Stops titles being truncated in results'],
], { centerFrom: 2 }));

children.push(SPACER(200));
children.push(H2('Next month — speed, accessibility and resilience'));
children.push(table([700, 4340, 2520, 2520], ['#', 'Action', 'Effort', 'Why it matters'], [
  ['12', 'Eliminate render-blocking CSS and JavaScript (Section 4.4).', { text: 'Developer, 3–4 hours', align: AlignmentType.CENTER }, { text: 'Recovers ~1 second on mobile — biggest speed win', bold: true }],
  ['13', 'Fix the mobile layout shift causing CLS 0.11 (Section 4.5).', { text: '1–2 hours', align: AlignmentType.CENTER }, 'Brings mobile within Core Web Vitals threshold'],
  ['14', 'Preload the mobile Largest Contentful Paint image with high fetch priority (Section 4.3).', { text: '30 minutes', align: AlignmentType.CENTER }, 'Targets the 4.7-second mobile render directly'],
  ['15', 'Fix colour contrast, heading order and skip-link focus (Section 7.1).', { text: '2 hours', align: AlignmentType.CENTER }, 'Accessibility compliance; overlaps with item 10'],
  ['16', 'Trim unused JavaScript and CSS, starting with the 407 KiB desktop bundle (Section 4.4).', { text: 'Developer, half day', align: AlignmentType.CENTER }, 'Reduces desktop blocking time of 320 ms'],
  ['17', 'Set longer cache lifetimes on static assets (Section 4.4).', { text: '30 minutes', align: AlignmentType.CENTER }, 'Server config — quick and safe'],
  ['18', 'Check the browser console for errors on the homepage (Section 9.3).', { text: '10 minutes', align: AlignmentType.CENTER }, 'May reveal a silently failing form or script'],
  ['19', 'Investigate the 11–13 second server response on the 2 slow pages (Section 4.2).', { text: 'Host support', align: AlignmentType.CENTER }, 'Those pages are effectively unusable'],
  ['20', 'Set a fallback Open Graph image in the SEO plugin (Section 8).', { text: '10 minutes', align: AlignmentType.CENTER }, 'Fixes 45 pages with one setting'],
  ['21', 'Add internal links to /services/ and /resources/ from the main navigation (Section 3.5).', { text: '30 minutes', align: AlignmentType.CENTER }, 'Makes orphaned pages reachable'],
  ['22', 'Manually verify the 8 dead external links and update or remove them (Section 9.1).', { text: '1 hour', align: AlignmentType.CENTER }, 'Some are false positives — check first'],
  ['23', 'Manually submit each key form and confirm the lead arrives (Section 10).', { text: '30 minutes', align: AlignmentType.CENTER }, 'This audit could not test form delivery'],
  ['24', 'Verify Ahrefs ownership and reconnect Search Console (Section 10).', { text: '1 hour', align: AlignmentType.CENTER }, 'Closes the remaining blind spots'],
  ['25', 'Review blog content quality across the ~200 articles, once Search Console confirms the cause.', { text: 'Ongoing', align: AlignmentType.CENTER }, 'Only if Section 2 points to content'],
], { centerFrom: 2 }));
children.push(SPACER(160));
children.push(RP([['A note on sequencing: ', { bold: true }], ['items 12 to 17 improve page experience and conversion rate, but they will not by themselves recover the lost traffic. A fast, accessible page that Google is not indexing still receives no visitors. Complete the first block before investing developer time here.']]));

children.push(SPACER(300));
children.push(H2('Closing summary'));
children.push(P('The site is well built. The server responds in 90 milliseconds, structured data is rich and valid, content is substantial, there is no duplicate content, HTTPS is properly enforced, Lighthouse scores it 100 out of 100 for SEO and 96 for best practices, and the crawl health score of 92 out of 100 is genuinely respectable. The individual faults in this report are all small and fixable — most in under an hour.'));
children.push(P('Two real weaknesses sit alongside that: the mobile experience fails Core Web Vitals, with content taking 4.7 seconds to appear, and three accessibility faults exclude some visitors. Both deserve fixing and both are contained pieces of front-end work.'));
children.push(RP([
  ['But none of that is the story. ', { bold: true }],
  ['The site has lost more than 99% of its Google visibility since January 2025, and the evidence points to pages being dropped from the index rather than outranked. The technical faults in Section 3 are real contributors and must be fixed — but they are not large enough on their own to explain a fall from 650,942 monthly impressions to 3,957.', {}],
]));
children.push(P('That is why the first action matters more than the other twenty-four combined: open Google Search Console, read the Manual Actions report and the page-level exclusion reasons, and confirm which of the three causes in Section 2.5 applies. A faster, more accessible site is worth having — but it earns nothing while Google is not showing it. Fix the indexation first, then make the pages excellent.'));

children.push(SPACER(240));
children.push(new Paragraph({
  spacing: { before: 200 },
  border: { top: { style: BorderStyle.SINGLE, size: 6, color: 'D1D5DB' } },
  children: [new TextRun({
    text: 'Findings are drawn from the Ahrefs Site Audit crawl of 26 July 2026 (452 URLs), Ahrefs Site Explorer, Google Search Console data through April 2026, and Google PageSpeed Insights mobile and desktop tests of the homepage run on 31 July 2026. Live interaction testing was not possible; see Section 1 and Section 10 for the resulting limitations.',
    size: 17, italics: true, color: GREY, font: 'Calibri',
  })],
}));

// ============================================================
const doc = new Document({
  creator: 'Website Audit',
  title: 'Website Audit Report — biglysales.com',
  description: 'Technical, SEO, content and usability audit of biglysales.com',
  numbering: {
    config: [
      {
        reference: 'bullets',
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360, hanging: 200 } } } },
          { level: 1, format: LevelFormat.BULLET, text: '◦', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 200 } } } },
        ],
      },
      {
        reference: 'numbers',
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360, hanging: 220 } } } },
        ],
      },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, bottom: 1080, left: 1080, right: 1080 },
      },
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: 'Website Audit Report — biglysales.com   |   Page ', size: 16, color: '9CA3AF', font: 'Calibri' }),
            new TextRun({ children: [PageNumber.CURRENT], size: 16, color: '9CA3AF', font: 'Calibri' }),
          ],
        })],
      }),
    },
    children,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(process.argv[2] || 'Bigly-Sales-Website-Audit.docx', buf);
  console.log('written:', (buf.length / 1024).toFixed(1), 'KB');
});
