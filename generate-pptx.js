/**
 * generate-pptx.js
 * ─────────────────────────────────────────────────────────────────
 * Generates benchmark-presentation.pptx — a PowerPoint deck that
 * mirrors benchmark-presentation.html (light IBM Carbon theme,
 * same slide order and content, updated benchmark numbers from
 * results_20260313_080437.json).
 *
 * Usage:
 *   npm install          # installs pptxgenjs (first time only)
 *   npm run generate-pptx
 *   # → benchmark-presentation.pptx is written to the repo root
 *
 * Requirements: Node.js >= 18
 * Dependency: pptxgenjs ^3.12.0
 */

'use strict';

const PptxGenJS = require('pptxgenjs');

// ── IBM Carbon light-theme palette ──────────────────────────────
const C = {
  blueDark:   '001141',   // hero slide background
  blue:       '0F62FE',   // IBM Blue
  blueLight:  'D0E2FF',   // blue tint
  orange:     'FF832B',   // naive bar / naive metrics
  green:      '24A148',
  greenLight: 'DEFBE6',
  red:        'DA1E28',
  redLight:   'FFF1F1',
  yellow:     'F1C21B',
  bg:         'F4F4F4',   // slide background
  surface:    'FFFFFF',
  surface2:   'F2F4F8',
  border:     'E0E0E0',
  textPri:    '161616',
  textSec:    '525252',
  textHelper: '6F6F6F',
  white:      'FFFFFF',
};

// Slide dimensions: 13.33 × 7.5 in (widescreen 16:9)
const W = 13.33;
const H = 7.5;

const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE';
pptx.author  = 'IBM webMethods Engineering';
pptx.subject = 'JMH Microbenchmarking';
pptx.title   = 'JMH Microbenchmarking · IBM webMethods';

// ── helpers ──────────────────────────────────────────────────────
function slideTag(slide, text, y = 0.55) {
  slide.addText(text.toUpperCase(), {
    x: 0.6, y, w: 12, h: 0.2,
    fontSize: 7, bold: true, color: C.blue,
    charSpacing: 2,
  });
}

function slideTitle(slide, plain, bold, y = 0.8) {
  slide.addText([
    { text: plain + ' ', options: { bold: false } },
    { text: bold,        options: { bold: true  } },
  ], {
    x: 0.6, y, w: 12, h: 0.55,
    fontSize: 26, color: C.textPri,
  });
  // blue rule
  slide.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: y + 0.6, w: 0.55, h: 0.04,
    fill: { color: C.blue },
    line: { color: C.blue },
  });
}

function card(slide, x, y, w, h, title, body, opts = {}) {
  // card background
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w, h,
    fill: { color: opts.fillColor || C.surface2 },
    line: { color: C.border, width: 0.5 },
  });
  // left accent bar
  slide.addShape(pptx.ShapeType.rect, {
    x, y, w: 0.04, h,
    fill: { color: opts.accentColor || C.blue },
    line: { color: opts.accentColor || C.blue },
  });
  if (opts.tag) {
    slide.addText(opts.tag, {
      x: x + 0.12, y: y + 0.1, w: w - 0.2, h: 0.18,
      fontSize: 6.5, bold: true, color: C.blue, charSpacing: 1.5,
    });
  }
  if (title) {
    slide.addText(title, {
      x: x + 0.12, y: opts.tag ? y + 0.28 : y + 0.12, w: w - 0.2, h: 0.25,
      fontSize: 10, bold: true, color: C.textPri,
    });
  }
  if (body) {
    slide.addText(body, {
      x: x + 0.12, y: opts.tag ? y + 0.52 : (title ? y + 0.38 : y + 0.12),
      w: w - 0.2, h: h - (opts.tag ? 0.6 : (title ? 0.46 : 0.2)),
      fontSize: 8.5, color: C.textSec, wrap: true,
    });
  }
}

// ── Slide 1 · Title / Hero ───────────────────────────────────────
(function slide1() {
  const s = pptx.addSlide();
  s.background = { color: C.blueDark };

  s.addText('IBM WEBMETHODS · ENGINEERING EXCELLENCE', {
    x: 0.6, y: 0.55, w: 12, h: 0.22,
    fontSize: 7.5, bold: true, color: '78A9FF', charSpacing: 2.5,
  });

  s.addText([
    { text: 'JMH ',              options: { bold: false } },
    { text: 'Microbenchmarking', options: { bold: true, color: '78A9FF' } },
  ], {
    x: 0.6, y: 1.1, w: 11, h: 1.4,
    fontSize: 44, color: C.white,
  });

  s.addText('Measuring what actually matters — with precision', {
    x: 0.6, y: 2.65, w: 10, h: 0.4,
    fontSize: 16, color: 'C6C6C6',
  });

  // meta pills
  const meta = [
    ['Framework',  'OpenJDK JMH 1.37'],
    ['Runtime',    'Eclipse OpenJ9 · JDK 21.0.9'],
    ['Platform',   'IBM webMethods Integration'],
    ['Date',       'March 2026'],
  ];
  meta.forEach(([label, value], i) => {
    const x = 0.6 + i * 3.15;
    s.addText(label.toUpperCase(), {
      x, y: 3.4, w: 3, h: 0.18,
      fontSize: 6.5, color: '8D8D8D', charSpacing: 1.5,
    });
    s.addText(value, {
      x, y: 3.62, w: 3, h: 0.22,
      fontSize: 10, color: 'F4F4F4',
    });
  });
})();

// ── Slide 2 · Why Microbenchmarking? ────────────────────────────
(function slide2() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Motivation');
  slideTitle(s, 'Why', 'Microbenchmarking?');

  const points = [
    ['1', 'Baselining Performance',
      'Establish a quantitative performance baseline for critical code paths before shipping. Compare across JDK versions, JVM implementations, and hardware without guessing — commit jmh-results.json as the single source of truth.'],
    ['2', 'Failing Early',
      'Shift performance validation left into the CI pipeline. Catch regressions as required PR status checks — when fixes are cheapest — using a threshold such as ops/s ≥ baseline × 0.95.'],
    ['3', 'Reproducing Rare Concurrency Bugs',
      'Amplify lock contention and shared-state races with JMH @Group benchmarks and configurable thread counts — making sporadic production bugs reproducible on a developer\'s laptop.'],
    ['4', 'System Qualification',
      'Verify that integration components meet SLA targets on target hardware before go-live. Microbenchmarks expose hot-path bottlenecks far earlier than load tests or production APM monitoring.'],
    ['5', 'Objective Code Reviews',
      'Replace "this feels faster" with numbers. Attach JMH result JSON to pull requests so reviewers immediately see the throughput and allocation impact of an algorithmic change.'],
  ];

  points.forEach(([num, title, body], i) => {
    const y = 1.6 + i * 1.08;
    // row background
    s.addShape(pptx.ShapeType.rect, {
      x: 0.6, y, w: 12.1, h: 0.98,
      fill: { color: C.surface2 },
      line: { color: C.border, width: 0.5 },
    });
    // blue left accent
    s.addShape(pptx.ShapeType.rect, {
      x: 0.6, y, w: 0.04, h: 0.98,
      fill: { color: C.blue }, line: { color: C.blue },
    });
    // number circle
    s.addShape(pptx.ShapeType.ellipse, {
      x: 0.78, y: y + 0.28, w: 0.38, h: 0.38,
      fill: { color: C.blueLight }, line: { color: C.blueLight },
    });
    s.addText(num, {
      x: 0.78, y: y + 0.28, w: 0.38, h: 0.38,
      fontSize: 9, bold: true, color: C.blue, align: 'center', valign: 'middle',
    });
    // title
    s.addText(title, {
      x: 1.32, y: y + 0.1, w: 11.2, h: 0.26,
      fontSize: 10.5, bold: true, color: C.textPri,
    });
    // body
    s.addText(body, {
      x: 1.32, y: y + 0.38, w: 11.2, h: 0.52,
      fontSize: 8.5, color: C.textSec, wrap: true,
    });
  });
})();

// ── Slide 3 · What is JMH? ───────────────────────────────────────
(function slide3() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Introduction');
  slideTitle(s, 'What is', 'JMH?');

  const cards = [
    ['01 · PRECISION',     'JVM Warm-Up Aware',          'Runs configurable warm-up iterations so the JIT compiler reaches steady state before measurements begin, eliminating cold-start noise.'],
    ['02 · RELIABILITY',   'Dead-Code Elimination Guard', 'Uses Blackhole sinks and annotation-driven state to prevent the JIT from optimising away the code you are measuring.'],
    ['03 · FLEXIBILITY',   'Multiple Benchmark Modes',    'Supports Throughput, Average Time, Sample Time, and Single Shot. Combine modes in one run using @BenchmarkMode.'],
    ['04 · REPRODUCIBILITY','Fork Isolation',             'Each fork spawns a fresh JVM process, preventing profile pollution between test methods. Results include confidence intervals.'],
    ['05 · OBSERVABILITY', 'Rich Secondary Metrics',      'Pluggable profilers (GC, perf, async-profiler) expose allocation rates, cache misses, and flame graphs alongside throughput.'],
    ['06 · INTEGRATION',   'Maven / Gradle Friendly',     'Runs as a standard Maven/Gradle artefact. JSON, CSV, and text output formats integrate directly with CI dashboards.'],
  ];

  const cols = 3;
  const cw = 4.1, ch = 1.55, gap = 0.08;
  const startX = 0.6, startY = 1.65;

  cards.forEach(([tag, title, body], i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x = startX + col * (cw + gap);
    const y = startY + row * (ch + gap);
    card(s, x, y, cw, ch, title, body, { tag });
  });
})();

// ── Slide 4 · Annotations & Modes ───────────────────────────────
(function slide4() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Configuration');
  slideTitle(s, 'JMH', 'Annotations & Modes');

  const rows = [
    ['@Benchmark',        'Marks a method as a benchmark entry point',                                     'Wrap hot-path methods: serialisation, routing lookups'],
    ['@BenchmarkMode',    'Select Throughput / AverageTime / SampleTime / SingleShot',                     'Throughput for pipeline steps; AverageTime for single-doc transforms'],
    ['@Warmup',           'Configure warm-up iterations and time',                                         '5 iterations × 1 s — matches staging JVM warm-up profile'],
    ['@Measurement',      'Configure measurement iterations and time',                                     '5 iterations × 1 s — keeps CI runs under 10 min'],
    ['@Fork',             'Number of JVM forks (fresh JVM per fork)',                                      '2 forks for stable confidence intervals'],
    ['@State',            'Lifecycle of benchmark state objects (Thread / Benchmark / Group)',              'Scope.Benchmark for shared document fixtures'],
    ['@OutputTimeUnit',   'Unit for result display (SECONDS, MILLISECONDS, MICROSECONDS)',                  'SECONDS for throughput, MICROSECONDS for latency'],
    ['@Setup / @TearDown','Fixture initialisation/cleanup outside measurement window',                      'Pre-load XML docs, open DB connections before the hot loop'],
  ];

  // header
  const colX = [0.6, 3.0, 7.6];
  const colW = [2.35, 4.55, 5.12];
  const headerY = 1.6;

  ['Annotation', 'Purpose', 'webMethods usage'].forEach((h, i) => {
    s.addShape(pptx.ShapeType.rect, {
      x: colX[i], y: headerY, w: colW[i], h: 0.32,
      fill: { color: C.blue }, line: { color: C.blue },
    });
    s.addText(h, {
      x: colX[i] + 0.08, y: headerY, w: colW[i] - 0.1, h: 0.32,
      fontSize: 8, bold: true, color: C.white, valign: 'middle',
    });
  });

  const rowH = 0.56;
  rows.forEach(([ann, purpose, usage], i) => {
    const y = headerY + 0.32 + i * rowH;
    const fill = i % 2 === 0 ? C.surface : C.surface2;
    [0, 1, 2].forEach(col => {
      s.addShape(pptx.ShapeType.rect, {
        x: colX[col], y, w: colW[col], h: rowH,
        fill: { color: fill }, line: { color: C.border, width: 0.5 },
      });
    });
    const texts = [ann, purpose, usage];
    texts.forEach((t, col) => {
      s.addText(t, {
        x: colX[col] + 0.08, y: y + 0.04, w: colW[col] - 0.14, h: rowH - 0.08,
        fontSize: col === 0 ? 8 : 8.5,
        bold: col === 0,
        color: col === 0 ? '6929C4' : C.textPri,
        fontFace: col === 0 ? 'Courier New' : 'Calibri',
        wrap: true, valign: 'middle',
      });
    });
  });

  s.addText('Run via Maven: mvn verify -Pbenchmark  ·  Output: JSON to target/jmh-results.json', {
    x: 0.6, y: 7.1, w: 12, h: 0.2,
    fontSize: 7, color: C.textHelper, italic: true,
  });
})();

// ── Slide 5 · Code diff ──────────────────────────────────────────
(function slide5() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Implementation');
  slideTitle(s, 'Naive vs', 'Optimised String Concatenation');

  const panelY = 1.55, panelH = 5.1, panelW = 6.1;

  // Naive panel
  s.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: panelY, w: panelW, h: panelH,
    fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
  });
  s.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: panelY, w: panelW, h: 0.04,
    fill: { color: C.red }, line: { color: C.red },
  });
  s.addText('NAIVE', {
    x: 0.68, y: panelY + 0.1, w: 0.7, h: 0.22,
    fontSize: 7.5, bold: true, color: C.red,
    fill: { color: C.redLight }, line: { color: C.redLight },
  });
  s.addText('naiveConcatenation', {
    x: 1.42, y: panelY + 0.1, w: 5.2, h: 0.22,
    fontSize: 8, color: C.textSec, fontFace: 'Courier New',
  });

  const naiveCode =
`@Benchmark
@BenchmarkMode(Mode.Throughput)
@OutputTimeUnit(TimeUnit.SECONDS)
public String naiveConcatenation() {
  String result = "";
  for (int i = 0; i < items.size(); i++) {
    result += items.get(i); // new String each iter
  }
  return result;
}

// Alloc: ~22.5 KB/op
// Each += creates a new String object
// GC pressure grows with list length`;

  s.addText(naiveCode, {
    x: 0.7, y: panelY + 0.42, w: 5.9, h: panelH - 0.52,
    fontSize: 8.5, color: C.textPri, fontFace: 'Courier New',
    wrap: true, valign: 'top',
  });

  // Optimised panel
  const ox = 6.83;
  s.addShape(pptx.ShapeType.rect, {
    x: ox, y: panelY, w: panelW, h: panelH,
    fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
  });
  s.addShape(pptx.ShapeType.rect, {
    x: ox, y: panelY, w: panelW, h: 0.04,
    fill: { color: C.green }, line: { color: C.green },
  });
  s.addText('OPTIMISED', {
    x: ox + 0.08, y: panelY + 0.1, w: 0.9, h: 0.22,
    fontSize: 7.5, bold: true, color: C.green,
    fill: { color: C.greenLight }, line: { color: C.greenLight },
  });
  s.addText('optimizedConcatenation', {
    x: ox + 1.02, y: panelY + 0.1, w: 4.9, h: 0.22,
    fontSize: 8, color: C.textSec, fontFace: 'Courier New',
  });

  const optCode =
`@Benchmark
@BenchmarkMode(Mode.Throughput)
@OutputTimeUnit(TimeUnit.SECONDS)
public String optimizedConcatenation() {
  StringBuilder sb = new StringBuilder();
  for (String item : items) {
    sb.append(item); // reuses buffer
  }
  return sb.toString();
}

// Alloc: ~5.8 KB/op
// Single buffer; no intermediate Strings
// 74% less GC pressure`;

  s.addText(optCode, {
    x: ox + 0.1, y: panelY + 0.42, w: 5.9, h: panelH - 0.52,
    fontSize: 8.5, color: C.textPri, fontFace: 'Courier New',
    wrap: true, valign: 'top',
  });

  s.addText('@State(Scope.Benchmark)  ·  items = 100-element List<String>  ·  Forks: 2  ·  Warmup: 5 × 1 s  ·  Measurement: 5 × 1 s  ·  JVM: OpenJ9 JDK 21.0.9', {
    x: 0.6, y: 7.1, w: 12.1, h: 0.2,
    fontSize: 7, color: C.textHelper, italic: true,
  });
})();

// ── Slide 6 · Benchmark Results ──────────────────────────────────
(function slide6() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Results  ·  results_20260313_080437.json');
  slideTitle(s, 'Benchmark', 'Results');

  // ── Bar chart (left half) ────────────────────────────────────
  const chartLeft = 0.6, chartTop = 1.6;

  // Naive label + value
  s.addText('Naive (String +=)', {
    x: chartLeft, y: chartTop, w: 5, h: 0.22, fontSize: 9, color: C.textSec,
  });
  s.addText('450,792 ops/s', {
    x: chartLeft + 4.8, y: chartTop, w: 1.5, h: 0.22,
    fontSize: 9, bold: true, color: C.textPri, align: 'right',
  });
  // bar bg
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 0.25, w: 6.3, h: 0.35,
    fill: { color: C.border }, line: { color: C.border },
  });
  // naive bar (57% of full)
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 0.25, w: 6.3 * 0.57, h: 0.35,
    fill: { color: C.orange }, line: { color: C.orange },
  });

  // Optimised label + value
  s.addText('Optimised (StringBuilder)', {
    x: chartLeft, y: chartTop + 0.75, w: 5, h: 0.22, fontSize: 9, color: C.textSec,
  });
  s.addText('790,224 ops/s', {
    x: chartLeft + 4.8, y: chartTop + 0.75, w: 1.5, h: 0.22,
    fontSize: 9, bold: true, color: C.textPri, align: 'right',
  });
  // bar bg
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 1.0, w: 6.3, h: 0.35,
    fill: { color: C.border }, line: { color: C.border },
  });
  // opt bar (100%)
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 1.0, w: 6.3, h: 0.35,
    fill: { color: C.blue }, line: { color: C.blue },
  });

  // Speedup badge
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 1.55, w: 2.4, h: 0.38,
    fill: { color: C.blueLight }, line: { color: 'A6C8FF', width: 0.5 },
  });
  s.addText('⚡  ~1.75× faster throughput', {
    x: chartLeft + 0.08, y: chartTop + 1.55, w: 2.25, h: 0.38,
    fontSize: 10, bold: true, color: C.blue, valign: 'middle',
  });

  // Variance callout
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 2.05, w: 6.3, h: 0.58,
    fill: { color: 'FFF8E1' }, line: { color: C.yellow, width: 0.5 },
  });
  s.addShape(pptx.ShapeType.rect, {
    x: chartLeft, y: chartTop + 2.05, w: 0.04, h: 0.58,
    fill: { color: C.yellow }, line: { color: C.yellow },
  });
  s.addText('⚠  Run-to-run variance: 1.72×–1.77× across 3 independent runs.\nResults are stable; report the midpoint 1.75×.', {
    x: chartLeft + 0.12, y: chartTop + 2.12, w: 6.1, h: 0.44,
    fontSize: 8.5, color: '5C4A00', wrap: true,
  });

  // ── Stat cards (right half) ──────────────────────────────────
  const statData = [
    { label: 'Naive throughput',     value: '450,792', unit: 'ops/s', color: C.orange },
    { label: 'Optimised throughput', value: '790,224', unit: 'ops/s', color: C.blue   },
    { label: 'Naive alloc/op',       value: '22.53',   unit: 'KB/op', color: C.orange },
    { label: 'Optimised alloc/op',   value: '5.84',    unit: 'KB/op', color: C.blue   },
  ];

  const scLeft = 7.55, scTop = 1.6, scW = 2.75, scH = 1.22, scGap = 0.12;
  statData.forEach(({ label, value, unit, color }, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = scLeft + col * (scW + scGap);
    const y = scTop  + row * (scH + scGap);
    s.addShape(pptx.ShapeType.rect, {
      x, y, w: scW, h: scH,
      fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
    });
    s.addText(label.toUpperCase(), {
      x: x + 0.1, y: y + 0.12, w: scW - 0.2, h: 0.2,
      fontSize: 6.5, color: C.textHelper, charSpacing: 1, align: 'center',
    });
    s.addText([
      { text: value, options: { fontSize: 20, bold: true, color } },
      { text: ' ' + unit, options: { fontSize: 10, color: C.textSec } },
    ], {
      x: x + 0.1, y: y + 0.38, w: scW - 0.2, h: 0.6, align: 'center', valign: 'middle',
    });
  });

  // Alloc reduction
  s.addShape(pptx.ShapeType.rect, {
    x: scLeft, y: scTop + 2.57, w: 5.62, h: 0.36,
    fill: { color: C.greenLight }, line: { color: C.green, width: 0.5 },
  });
  s.addText('✓  74% less heap allocation per operation', {
    x: scLeft + 0.12, y: scTop + 2.57, w: 5.4, h: 0.36,
    fontSize: 9.5, bold: true, color: C.green, valign: 'middle',
  });

  s.addText('Config: 2 forks · 5 warmup · 5 measurement · 1 s each  ·  JVM: Eclipse OpenJ9 21.0.9  ·  Mode: Throughput (ops/s)', {
    x: scLeft, y: scTop + 3.05, w: 5.62, h: 0.28,
    fontSize: 7.5, color: C.textSec, wrap: true,
  });
})();

// ── Slide 7 · Memory & GC Impact ─────────────────────────────────
(function slide7() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Memory Analysis');
  slideTitle(s, 'Memory &', 'GC Impact');

  // Naive alloc card
  s.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: 1.55, w: 5.9, h: 2.2,
    fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
  });
  s.addText('Naive · String +=', {
    x: 0.72, y: 1.65, w: 5.6, h: 0.28,
    fontSize: 10, bold: true, color: C.textSec,
  });
  s.addText([
    { text: '22.53 ', options: { fontSize: 28, bold: true, color: C.orange } },
    { text: 'KB / op', options: { fontSize: 12, color: C.textSec } },
  ], {
    x: 0.72, y: 2.0, w: 5.5, h: 0.6,
  });
  s.addText('Each iteration allocates a new String object. For a 100-item list that is ~100 discardable strings plus final concatenation overhead, driving frequent Young-GC collections.', {
    x: 0.72, y: 2.68, w: 5.6, h: 0.9,
    fontSize: 8.5, color: C.textSec, wrap: true,
  });

  // Optimised alloc card
  s.addShape(pptx.ShapeType.rect, {
    x: 6.83, y: 1.55, w: 5.9, h: 2.2,
    fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
  });
  s.addText('Optimised · StringBuilder', {
    x: 6.95, y: 1.65, w: 5.6, h: 0.28,
    fontSize: 10, bold: true, color: C.textSec,
  });
  s.addText([
    { text: '5.84 ', options: { fontSize: 28, bold: true, color: C.green } },
    { text: 'KB / op', options: { fontSize: 12, color: C.textSec } },
  ], {
    x: 6.95, y: 2.0, w: 5.5, h: 0.6,
  });
  s.addText('A single StringBuilder grows its internal char array in-place. Only one result String is created per operation at the very end — dramatically reducing GC pressure.', {
    x: 6.95, y: 2.68, w: 5.6, h: 0.9,
    fontSize: 8.5, color: C.textSec, wrap: true,
  });

  // Reduction badge
  s.addShape(pptx.ShapeType.rect, {
    x: 0.6, y: 3.92, w: 8, h: 0.38,
    fill: { color: C.greenLight }, line: { color: C.green, width: 0.5 },
  });
  s.addText('✓  ~74% reduction in heap allocation (22.53 → 5.84 KB/op)  ·  ~3.9× less GC pressure', {
    x: 0.72, y: 3.92, w: 7.8, h: 0.38,
    fontSize: 9, bold: true, color: C.green, valign: 'middle',
  });

  // "Why This Matters" card
  card(s, 0.6, 4.45, 12.1, 1.7,
    'Allocation → GC Pause → Latency Spike',
    'At 790,000 ops/s the optimised implementation saves roughly 13.2 GB/s of allocation pressure compared to the naive approach. That translates directly to fewer Young-GC pauses and more predictable tail latency — critical for IBM webMethods message-processing pipelines.',
    { tag: 'WHY THIS MATTERS AT SCALE' });

  s.addText('Profiler: gc.alloc.rate.norm (JMH GC profiler)  ·  Measured in steady state after JIT warm-up', {
    x: 0.6, y: 7.1, w: 12, h: 0.2,
    fontSize: 7, color: C.textHelper, italic: true,
  });
})();

// ── Slide 8 · CI/CD Integration ──────────────────────────────────
(function slide8() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Engineering Workflow');
  slideTitle(s, 'Integrating JMH in', 'CI/CD');

  // Pipeline steps
  const steps = [
    { icon: '📝', label: 'PR Opened',        sub: 'Developer pushes change' },
    { icon: '⚙️',  label: 'mvn verify',      sub: '-Pbenchmark · JSON out' },
    { icon: '📊', label: 'Threshold Check',  sub: 'ops/s ≥ baseline × 0.95' },
    { icon: '🔴🟢', label: 'Pass / Fail',   sub: 'Block merge on regression' },
    { icon: '📈', label: 'Trend Dashboard',  sub: 'Historical ops/s chart' },
  ];

  const stepW = 2.0, stepH = 1.0, stepY = 1.55, arrowW = 0.25;
  const totalW = steps.length * stepW + (steps.length - 1) * arrowW;
  const startX = (W - totalW) / 2;

  steps.forEach((step, i) => {
    const x = startX + i * (stepW + arrowW);
    s.addShape(pptx.ShapeType.rect, {
      x, y: stepY, w: stepW, h: stepH,
      fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
    });
    s.addText(step.icon, {
      x, y: stepY + 0.08, w: stepW, h: 0.38, fontSize: 18, align: 'center',
    });
    s.addText(step.label, {
      x, y: stepY + 0.5, w: stepW, h: 0.24,
      fontSize: 8.5, bold: true, align: 'center', color: C.textPri,
    });
    s.addText(step.sub, {
      x, y: stepY + 0.74, w: stepW, h: 0.2,
      fontSize: 7, align: 'center', color: C.textSec,
    });

    if (i < steps.length - 1) {
      s.addText('→', {
        x: x + stepW, y: stepY + 0.3, w: arrowW, h: 0.4,
        fontSize: 16, align: 'center', color: C.border,
      });
    }
  });

  // 3 bottom cards
  const cardData = [
    ['GITHUB ACTIONS',   'Benchmark Gate',
      'Run JMH as a required status check. Store jmh-results.json as a build artefact and compare against the baseline committed in the repo.'],
    ['JENKINS / TEAMCITY', 'Performance Plugin',
      'Parse JMH JSON output with the Performance Plugin. Define pass/fail thresholds per benchmark method; fail the build on any regression > 5%.'],
    ['GRAFANA / SONARQUBE', 'Trend Visualisation',
      'Feed JSON results into Grafana custom dashboards or SonarQube custom metrics for long-term performance trend tracking across releases.'],
  ];

  const cw = 3.9, cy = 2.8, gap = 0.14;
  cardData.forEach(([tag, title, body], i) => {
    card(s, 0.6 + i * (cw + gap), cy, cw, 4.35, title, body, { tag });
  });
})();

// ── Slide 9 · Key Takeaways ──────────────────────────────────────
(function slide9() {
  const s = pptx.addSlide();
  s.background = { color: C.surface };

  slideTag(s, 'Summary');
  slideTitle(s, 'Key', 'Takeaways');

  const takeaways = [
    ['🎯', 'Trust the Numbers',
      'JMH eliminates JIT noise, dead-code removal, and warm-up bias. The 1.75× speedup is a real, reproducible measurement — not an estimate.'],
    ['🏎️', 'Throughput Uplift',
      'StringBuilder delivers 790,224 ops/s vs 450,792 ops/s — a ~1.75× throughput gain on OpenJ9 JDK 21.0.9 for 100-item list concatenation.'],
    ['♻️', '74% Less GC Pressure',
      'Allocation drops from 22.53 KB/op to 5.84 KB/op. Fewer GC pauses mean more predictable tail latency in production pipelines.'],
    ['🔁', 'Shift Left',
      'Gate PRs on benchmark thresholds using GitHub Actions or Jenkins. Catch regressions before staging — when they are cheapest to fix.'],
    ['🔬', 'Profiler Insights',
      'Use gc.alloc.rate.norm, async-profiler, and Linux perf to go beyond ops/s and understand why code is fast or slow.'],
    ['📂', 'Commit Results',
      'Store JMH JSON artefacts in the repo alongside benchmark code. Make performance a first-class, version-controlled artefact.'],
  ];

  const cols = 3, cw = 4.06, ch = 1.85, gap = 0.08;
  const startX = 0.6, startY = 1.55;

  takeaways.forEach(([icon, title, body], i) => {
    const col = i % cols;
    const row = Math.floor(i / cols);
    const x = startX + col * (cw + gap);
    const y = startY + row * (ch + gap);

    s.addShape(pptx.ShapeType.rect, {
      x, y, w: cw, h: ch,
      fill: { color: C.surface2 }, line: { color: C.border, width: 0.5 },
    });
    s.addText(icon, {
      x: x + 0.15, y: y + 0.15, w: 0.5, h: 0.45, fontSize: 18,
    });
    s.addText(title, {
      x: x + 0.15, y: y + 0.65, w: cw - 0.3, h: 0.3,
      fontSize: 10.5, bold: true, color: C.textPri,
    });
    s.addText(body, {
      x: x + 0.15, y: y + 1.0, w: cw - 0.3, h: ch - 1.1,
      fontSize: 8.5, color: C.textSec, wrap: true,
    });
  });

  s.addText('Source data: results_20260313_080437.json · benchmark-results-1.json · benchmark-results-2.json  ·  JMH 1.37  ·  Eclipse OpenJ9 21.0.9', {
    x: 0.6, y: 7.1, w: 12, h: 0.2,
    fontSize: 7, color: C.textHelper, italic: true,
  });
})();

// ── Write file ───────────────────────────────────────────────────
const OUTPUT = 'benchmark-presentation.pptx';
pptx.writeFile({ fileName: OUTPUT })
  .then(() => {
    console.log(`✅  ${OUTPUT} generated successfully (${pptx.slides.length} slides)`);
  })
  .catch(err => {
    console.error('❌  Failed to generate PPTX:', err);
    process.exit(1);
  });
