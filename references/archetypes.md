# Archetypes — fields and limits

Common optional fields on every slide: `kicker` (small accent label above the title), `section` (header label), `tone` (base | inverse | accent), `notes` (speaker notes), `overlays` (free-placed images), `chrome: false` (hide footer).

Word limits per density: **minimal / light / detailed**. "T" = title words, "I" = items, "w/i" = words per item.

| type | fields | limits (min / light / detailed) | notes |
|---|---|---|---|
| cover | title, subtitle?, kicker?, meta[]? (type variant: up to 3 lines opposite the subtitle, e.g. presenter, date, url), image?, variant type\|image\|split, dim? | T 2-6 · subtitle 0 / 12 / 20 | `\n` in title for a deliberate 2-line break. image variant = full-bleed photo with dim + gradient scrim behind the text. |
| statement | title, kicker?, text?, image?, dim?, width? | T 3-8 / 5-12 / 8-16 · text 0 / 20 / 35 | One sentence the room should remember. Photo optional. |
| section | title, number?, kicker?, text?, cutout?, cutout_x/y/w? (inches) | T 1-4 · text 0 / 15 / 25 | Giant numeral in accent; flips to inverse tone by default. A transparent cut-out can stand in front of the numeral. |
| agenda | title, text?, items[str \| {title, text?, meta?}] | I 3-5 / 4-7 / 4-8 · w/i 2-4 / 2-6 / 4-10 | meta = duration or time. |
| kpi | title, text?, metrics[{value, label}], highlight[] | 2-4 metrics · label 2-4 / 3-6 / 4-8 words | Values short ("41%", "18 days"). Highlight the one that matters. 4 metrics sit in one row (scoreboard), not a 2x2. |
| process | title, text?, steps[{title, text}], highlight[], note? | 3-5 steps · text 0 / 8-12 / 12-20 | Step titles = verbs. Base layout: big step numerals on a ruled line, the highlighted step in accent (default: first). |
| timeline | title, text?, events[{when, title, text?}], highlight[] | 3-8 events · ≤4 events gives big type, >4 zig-zags | Highlight the next milestone or the goal. ≤4 events: dates set as display numerals above the line, kept on one line (short `when`: "2024", "Today"). |
| comparison | title, text?, left{title, items[]}, right{title, items[]} | 3-6 items each · 3-8 words per item | Right side = the good side (filled panel). |
| cards | title, text?, cards[{title, text, n?}], highlight[] | 2-6 cards · text 0 / 10-15 / 15-25 | 3 or 6 look best; highlight one at most. One row (2-3 cards): tall tiles filling the slide, numeral on top, title + text on the bottom; cards get a soft shadow on light grounds. |
| image-text | title, image, kicker?, text?, bullets[]?, image_side left\|right, image_share? | text 0 / 20 / 40 · bullets ≤4 | Image full-height. Best for people, product, place. |
| quote | quote, name?, role?, image? \| cutout? | quote 6-25 words | Real quotes only; attribute honestly. |
| team | title, text?, people[{name, role, photo}] | 2-4 people | Same crop and light for all photos. |
| chart | title, text?, chart column\|bar\|line\|doughnut, categories[], series[{name, values[]}], highlight?, takeaway?, takeaway_label?, format?, labels?, clean? | ≤12 categories, ≤3 series | Native, editable chart. Bars start at 0. Single-series bar/column charts are `clean` by default (no axis/gridlines, big value labels); `clean: false` brings the axis back. `format` e.g. `0%`, `€#,##0`. Title = the insight. `takeaway` = a figure or 2-6 words (longer phrases drop to headline size and warn). |
| pricing | title, text?, plans[{name, price, unit?, period?, features[], cta?, badge?}], highlight[], points[]? | 1-3 plans · ≤6 features | One plan = argument on the left (title, text, up to 4 `points`), the offer on a full-height panel in the inverse ground on the right (display price, `cta` as a pill button). 2 plans = title column + two tall cards. 3 plans = full-width cards, the highlighted one raised; `badge` (e.g. "Most popular") adds a pill. Without any `cta`, cards hug their content and stand on the footer line. |
| gallery | title, text?, images[path \| {path, caption}], weights? | 2-3 images | weights e.g. [2,1] for a hero + side image. |
| closing | title, title2?, kicker?, contacts[[label, value]], note?, image?, variant split? | title 1-4 words each line | title2 renders in accent. One ask. With an image: default = full-bleed + dim; `variant: split` mirrors the split cover (photo right, ask left). |

### Long-text archetypes (use them for "detailed" decks, PDFs sent without a presenter, reports, proposals)
| type | fields | limits | notes |
|---|---|---|---|
| text | title, body (string with blank lines between paragraphs, or a list of paragraphs), kicker?, lead?, quote?, quote_by?, variant essay\|columns | body 80-220 words, 2-4 paragraphs | essay = title + lead on the side, one long column. columns = two columns; with a `quote` the text becomes one wide column and the quote sits beside it. |
| case | title, challenge, approach, result, metric?: {value, label}, *_label? (rename the three headings) | 30-70 words per part | Case study / pilot / story. Result column is marked in accent. |
| bullets | title, points: [{lead, text}], kicker?, text? | 3-6 points · text 12-35 words | Bold lead + full sentences. ≤3 points: columns headed by a display numeral; 4+ points: two columns of rows (`variant: list` forces rows). |
| faq | title, items: [{q, a}], kicker?, text? | 3-6 pairs · answers 15-45 words | Objections, board questions, onboarding questions. |

Body text in these never goes below 12pt; if a WARN appears, cut words or split the slide in two.

## Choosing between similar archetypes
- Numbers that stand alone → **kpi**; numbers over time or by category → **chart**.
- Ordered steps → **process**; dated milestones → **timeline**; equal options/features → **cards**.
- Before/after, us/them, old/new → **comparison**.
- A person's words → **quote**; your own claim → **statement**.
