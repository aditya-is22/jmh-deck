# jmh-deck

> **JMH Microbenchmarking at IBM webMethods** — presentation slide deck (HTML + PPTX)

## Files

| File | Description |
|------|-------------|
| `benchmark-presentation.html` | Self-contained HTML slide deck (light IBM Carbon theme, 9 slides, keyboard navigation) |
| `benchmark-presentation.pptx` | PowerPoint version — mirrors the HTML deck exactly |
| `generate-pptx.js` | Node.js script (PptxGenJS) used to regenerate the `.pptx` |
| `package.json` | Node.js dependencies |
| `performance_benchmark.md` | Source content for the "Why Microbenchmarking?" slide |
| `results_20260313_080437.json` | Primary JMH benchmark results (source of truth for numbers in the deck) |
| `benchmark-results-1.json` | Independent run 1 (~1.77× speedup) |
| `benchmark-results-2.json` | Independent run 2 (~1.72× speedup) |

## Viewing the presentation

Open `benchmark-presentation.html` directly in any modern browser.  
Navigate slides with **← →** arrow keys or the **Prev / Next** buttons.

## Slides

1. **Title** — JMH Microbenchmarking at IBM webMethods
2. **Why Microbenchmarking?** — 5 business/engineering motivations
3. **What is JMH?** — Key framework capabilities
4. **JMH Annotations & Modes** — Configuration reference table
5. **Naive vs Optimised** — String concatenation code diff
6. **Benchmark Results** — Animated bar chart, updated numbers from JSON
7. **Memory & GC Impact** — Allocation metrics and implications
8. **Integrating JMH in CI/CD** — Pipeline workflow + tooling options
9. **Key Takeaways** — Summary cards

## Benchmark numbers (from `results_20260313_080437.json`)

| Method | Throughput | Alloc/op |
|--------|-----------|----------|
| Naive (`String +=`) | **450,792.77 ops/s** | ~22.53 KB/op |
| Optimised (`StringBuilder`) | **790,224.89 ops/s** | ~5.84 KB/op |
| **Speedup** | **~1.75×** | **~74% less** |

Run-to-run variance across 3 independent runs: **1.72×–1.77×** (stable; report 1.75×).

## Regenerating the PPTX

```bash
# First time
npm install

# Generate / re-generate benchmark-presentation.pptx
npm run generate-pptx
```

Requires **Node.js ≥ 18**.  The script reads no external files; all slide content is embedded in `generate-pptx.js`.  Edit that file to update copy or numbers, then re-run.

## Theme

Light IBM Carbon–inspired palette:

- **Background**: `#f4f4f4` / `#ffffff`
- **Primary accent**: IBM Blue `#0f62fe`
- **Naive metric colour**: IBM Orange `#ff832b`
- **Optimised metric colour**: IBM Green `#24a148`
- **Hero slide**: IBM Blue Dark `#001141`
- **Typography**: IBM Plex Sans / IBM Plex Mono (system fallbacks provided)

