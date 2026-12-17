# Changes

## 1.0.25 (2026-12-17)

- Accents set as separate marks in TeX-made PDFs are put back on their letters (Solé, Magalhães, Tecnología), in tagging and in Word export. Footnotes under an author note get a notes block of their own, and a footnote that carries on into the next column or page is joined to its note.

## 1.0.24 (2026-12-17)

- Smarter auto tag: two-column pages read one column at a time, repeated page clutter (journal name, page numbers, margin lines) left out, drop caps joined, heading levels from the whole document, captions and author lines not headings, paragraphs cut by a column or page end joined in Word (side panel checkbox), significance stars stay with their numbers. New tools/autotag-test to score tagging.

## 1.0.23 (2026-12-17)

- Math blocks: no results tables or chart axes as formulas, page columns kept apart, continued lines and equation numbers below a formula kept with it; fewer false page-wide tables.

## 1.0.22 (2026-12-17)

- Word equations: limits under and over sums, products and unions in display formulas, as in print.

## 1.0.21 (2026-12-17)

- Word equations: a sum followed by more than one piece (∑ R · Pr[…]) no longer shows an empty box; max, min, lim and log are upright.

## 1.0.20 (2026-12-17)

- Math in Word: symbols that math fonts (MathType, Symbol, TeX) draw with no text mapping are read from the font's glyph names (≠, ε, Φ, ′, ∗, ∈, ∑), so exported Word files are never damaged by stray control characters. Subscripts, powers, primes and stars on letters are kept (τᵢ, MVPᵢ⁰, U′, τ∗) and become Word equations. Formulas not checked yet go to Word as equations from the first guess (Export setting). Scripts no longer split off onto their own line, and powers like MVP⁰ are no longer read as note 0.

## 1.0.19 (2026-12-17)

- New math reader: whole formulas found on the page, and the first guess reads fractions, roots, scripts, limits, brackets, matrices and multi-line formulas from the PDF layout. Tagged PDF adds missing font character mappings.

## 1.0.18 (2026-12-16)

- Word (.docx) files can be opened, auto tagged from Word's styles, and exported as a new, clean accessible Word file.

## 1.0.17 (2026-12-16)
- Side panel sections fold up (remembered). Fixed the window scrolling so the header and toolbar no longer slide out of view.

## 1.0.16 (2026-12-16)
- axe audit of all screens (light and dark): order-list label contrast, accessible names match visible text, toolbar region, Export custom pages label, unset key contrast.

## 1.0.15 (2026-12-16)
- Name shown as just DocuA11y (title, header, splash, PDF Producer).

## 1.0.14 (2026-12-16)
- Menu bar reorganised into File, Edit, View, Tools and Help. Start screen shows plain file-type tags. Explanatory text trimmed across the side panel and windows.

## 1.0.13 (2026-12-16)
- Report a problem (Help menu): email, summary, details, up to 5 screenshots (file, paste or window capture), app version and optional technical details, sent as a ticket to the private support list. Save-as-file fallback.

## 1.0.12 (2026-12-16)
- Custom layouts: ready-made layouts, move/hide toolbar buttons, side panel left or right with adjustable width, reorder panel sections, toolbar top or bottom, icons-only, slim title bar, compact spacing, save and share layouts as files.

## 1.0.11 (2026-12-16)
- Every window fits without scrolling: Verify text pictures sized to fit, Export in two columns, Settings tabs, shortcut list in columns, manual contents in two columns, table/list/form editors compacted.

## 1.0.10
- Fillable PDF forms in tagged PDF export: fields from the PDF in reading order, Find form fields for printed forms, Form field tool, unique names, tooltips, required or optional, comb boxes, Form fields window and checks, embedded field fonts.

## 1.0.9
- Recent files, Ready to export checklist, welcome tour, more settings (text size, animations, export defaults), Saved indicator, progress bars and messages, new header logo and splash, window size remembered, open PowerPoint and pictures from Windows.

## 1.0.8
- New DocuA11y icon.

## 1.0.7
- Renamed to DocuA11y. Saved work and settings carry over.

## 1.0.6
- Updates install silently and the app reopens by itself.

## 1.0.5
- Appearance setting: Light, Dark or Match my computer.

## 1.0.4
- Settings with a shortcut editor: change any key, combine keys with +, see conflicts, reset to defaults.
- New shortcuts for zoom, open file, manual and Settings.
- Built-in user manual (F1) with search.
- Help button and menu.

## 1.0.3
- Word view shows the whole page without scrolling, like the page view.
- Zoom out, zoom in and fit work in Word view.
- The update box shows what's new.

## 1.0.2
- Pages open fitted to the window, with no scrolling. New Fit button.
- Table editor: press and hold to see a line's outline, release to place it.
- Table editor: grid toggle (G) with snap to grid.

## 1.0.1
- New, calmer layout: one toolbar row, an Auto tag menu, a Tools menu and a right-side panel. Everything works the same way.

## 1.0.0
- First Windows release, with automatic updates.
