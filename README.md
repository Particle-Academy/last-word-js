# @particle-academy/last-word

## Archive read settings

Small ZIP64 archives from streaming writers are supported. The same configurable
archive limits apply to their actual sizes; inconsistent metadata is refused.

`read()` and its bytes alias pass these existing archive budgets to the DOCX
and ODT readers. Defaults and document results are unchanged. Pass the settings
as read options (Python: keyword arguments):

| Setting | Default | What it limits |
| --- | ---: | --- |
| `maxArchiveBytes` | 67,108,864 | Input archive bytes; also local path bytes where supported. |
| `maxEntries` | 16,384 | ZIP members. |
| `maxPartBytes` | 67,108,864 | Uncompressed bytes in one member. |
| `maxExpandedBytes` | 268,435,456 | Uncompressed bytes across all members. |
| `maxCompressionRatio` | 1,000 | Uncompressed/compressed ratio of one member. |

All are positive integers. A refusal names the camelCase setting in `limit`,
its configured value in `max`, and the required value in `actual`. Increase
that setting only for a trusted file after measuring the app's memory budget.
Where the API accepts a local filename, `maxArchiveBytes` bounds the file before
it is loaded; raising it for a tiny file does not allocate that ceiling.

The Markdown reader keeps the format's existing ceiling of 120 nested quotes.
That follows the writable document format, rather than an app resource setting.


## XML and model budgets

Before constructing an XML tree, reads and template operations count the unique
parts they read. All four limits are configurable positive integers:

| Option | Default | What counts |
| --- | ---: | --- |
| `maxModelElements` | 400,000 | Model-bearing paragraphs, runs and cells outside style metadata (`p`, `r`, `tc`; also `h`, `span`, `table-cell`, `a` in ODT `content.xml`). This is an input count, not an exact returned-object count. |
| `maxStructureElements` | 2,000,000 | All XML elements outside style metadata, including the model-bearing elements above. |
| `maxStyles` | 100,000 | All elements in styles, numbering, font tables and themes, and in inline styles/automatic-styles scopes; not just style definitions. |
| `maxTotalAttributes` | 2,500,000 | All attributes, including namespace declarations, in every part read. |

These budgets overlap: a paragraph counts toward both the model-bearing and
structure budgets. Cached parts count once; each archive starts new counts.
Malformed markup is counted conservatively. The existing archive byte, per-tag,
namespace, depth and repeated-output limits remain separate.

Exceeding one raises `ArchiveRefused` with reason `archive_limit`; `limit`,
`max` and `actual` identify the budget (the limit names are camelCase in all
runtimes). Pass options to `read()`, `fromBytes()`, `toBytes()`, `write()`
or `convertTemplate()`.

### Repeated content

The existing repeated-byte budget defaults to 20,000,000 bytes across one read
(`maxRepeatedBytes` in PHP/Node, `max_repeated_bytes` in Python). Stored first
uses are free; only additional uses count. For DOCX, repeated model content is
counted as compact JSON without image data, and derived chart text beyond that
series' stored text shares the budget. Content past it is left out and counted
in `unrepresented`, as before.

For ODT, extra row/cell copies count as compact JSON and additional explicit
spaces count as UTF-8 bytes. For legacy DOC, repeated readable source bytes and
the shells of additional records share the budget. Exceeding it refuses the
file with `ArchiveRefused`, reason `archive_limit`, limit `maxRepeatedBytes`.
Existing cell, per-repeat and depth bounds still apply. Metadata caches and
budgets reset for each read. This bounds repeated work rather than promising a
universal memory or time ceiling; the XML budgets above remain independent.

Lower **all four options** above for a server with less memory. Read large
documents in a background job with an app-owned time and memory limit. Raise a
named limit only for a document you trust and after measuring it. These counts
are not a universal memory or time guarantee: strings, images, runtime and
model shape still matter.

A fresh v24.22.1 process on Windows reading a 6,200,374-byte
DOCX near all four defaults measured **1,634,750,464 bytes private peak** and
**1,651,355,648 bytes working-set peak** (decimal GB: 1.635 /
1.651), in 14.070 seconds. This is one
stress measurement, not a bound for every accepted file. A large document
can still need substantially more RAM than its compressed size.

[![Fancified](art/fancified.svg)](https://particle.academy)

Zero-dependency, **isomorphic** (browser + Node) `.docx` writer + reader for
agentic word-processing documents — a JSON document model with **markdown
bridges**. The Node/TypeScript mirror of the PHP
[`particle-academy/last-word`](https://github.com/Particle-Academy/last-word).
Sister to [`holy-sheet`](https://github.com/Particle-Academy/holy-sheet-js)
(xlsx) and [`dark-slide`](https://github.com/Particle-Academy/dark-slide-js)
(pptx).

DOCX, ODT and template archives enforce 64 MiB input/part, 256 MiB expanded data,
16,384 members, 1000:1 expansion, 256 attributes on one XML element and 250 million
namespace lookups (the namespace declarations in scope, added up over the elements
and attributes of a file; files from Office and LibreOffice take a few for each byte
of XML at most). Invalid, duplicate, unsafe or unsupported entries raise the exported
`ArchiveRefused` with a constant `reason`. The options `maxAttributes` and
`maxNamespaceLookups` of `read()`, `toBytes()` and `convertTemplate()` raise the last
two for a file you trust. A function that takes a document, such as `toMarkdown()`,
takes the one you read that way; in place of the command `template:convert`, call
`convertTemplate()`. Templates
retain it as `TemplateException.reason`; Node template file input is bounded
to 64 MiB too. Advanced callers can pass `ArchiveLimits` to `unzipSync()`.
These archive checks do not promise support for every document XML construct.

The point is the **Editor round-trip**: a WYSIWYG editor (react-fancy
`Editor`) speaks markdown; Word speaks `.docx`. LastWord bridges the two
through one JSON model — `fromMarkdown → toBytes` to export a real Word file,
`read → toMarkdown` to import one — with no converter sandwich
(mammoth/turndown/docx) in between.

```ts
import { Agent } from "@particle-academy/last-word";

// Markdown in…
const doc = Agent.fromMarkdown(`# Q3 Report

Revenue was **up 12%** — see the [dashboard](https://example.com).

- Wins
  - Enterprise renewals
- Risks
`);

// …Word file out.
const bytes: Uint8Array = Agent.toBytes(doc); // universal
await Agent.write(doc, "report.docx"); // Node only

// And back: .docx → model → markdown for the editor.
const imported = Agent.read(bytes);
const markdown = Agent.toMarkdown(imported);
```

<!-- fancy-agents-note:start -->
> **For agents.** This package is listed on the Fancy MCP catalog server at
> `https://ui.particle.academy/mcp` (streamable HTTP, no API key; MCP id `fancy-ui`),
> with install commands and docs, alongside the rest of the kit. How an agent
> installs and uses this package is in [AGENTS.md](https://github.com/Particle-Academy/last-word-js/blob/main/AGENTS.md).
<!-- fancy-agents-note:end -->

## User-supplied contents

Pass bytes for document contents, not a string pathname. The typed byte readers
already keep those inputs separate; their behavior is unchanged. The shared
guide also documents the PHP host's explicit source selection.

## The document model

A `Doc` is `{ title?, meta?, page?, blocks }`. Blocks are JSON-friendly discriminated
unions — exactly what an agent emits:

| Block | Shape |
| --- | --- |
| heading | `{ type: "heading", level: 1-6, runs }` |
| paragraph | `{ type: "paragraph", runs, align? }` |
| list | `{ type: "list", ordered?, items: [{ runs, children? }] }` (nesting ≥ 3 deep) |
| table | `{ type: "table", rows: [{ header?, cells: [{ blocks }] }] }` |
| code | `{ type: "code", language?, text }` |
| quote | `{ type: "quote", blocks }` |
| image | `{ type: "image", src: "data:image/png;base64,…", widthPx?, heightPx?, alt? }` |
| chart | `{ type: "chart", option: <ECharts option>, widthPx?, heightPx?, width? (% of column), numberFormat?, alt? }` — a native, editable Word chart (bar / column / line / pie) with an embedded workbook; `option` is the same field dark-slide's chart takes |
| pageBreak | `{ type: "pageBreak", page? }` |
| hr | `{ type: "hr" }` |

A `Run` is an inline span: `{ text, bold?, italic?, underline?, strike?,
code?, link?, color?, highlight? }` (colors are `#RRGGBB`), or a footnote:
`{ text: "", footnote: { blocks } }` (see Footnotes below).

### Footnotes

A footnote is a run with `text: ""` and a `footnote`, placed where the
reference mark goes:

```jsonc
{ "type": "paragraph", "runs": [
  { "text": "Revenue grew 18%" },
  { "text": "", "footnote": { "blocks": [
    { "type": "paragraph", "runs": [{ "text": "Audited figures, FY2026." }] }
  ] } },
  { "text": " on the prior year." }
] }
```

The model carries no number: Word numbers the marks 1, 2, 3 in document order
and sets each footnote at the foot of the page its mark is on, under a short
rule and above the footer. A footnote's `blocks` are the body's vocabulary less
`chart` and `pageBreak` (at any depth); a footnote may sit in a heading, a
paragraph, a list item, a table cell or a quote, but not inside another
footnote and not in a header or footer (validation refuses both;
`validateAndRepair` drops them with a note, and moves text typed on the mark
into a run of its own before it).

The writer emits `word/footnotes.xml` with the separator (`w:id` -1) and
continuation separator (0) Word requires, `w:footnotePr` in settings, the
`FootnoteText` / `FootnoteReference` styles, and the footnotes part's own
relationships for its links and images. A document without a footnote is
byte-identical to before. `read()` returns the same run for a `.docx`
footnote from any producer; the `.doc`, `.odt` and `.rtf` readers still skip
footnotes. Markdown export does not carry them yet: the mark vanishes there
and the footnote's text is not exported.

### Page geometry

`page.margins` takes `top`, `right`, `bottom`, `left` and the header and
footer **distances**, `header` / `footer`: points from the top edge of the page
to the header and from the bottom edge to the footer (Word's `w:pgMar`
`header` / `footer`). Defaults: 72 a side, 36 a distance.

`read()` returns only the values that differ from those defaults, and no `page`
at all when nothing does, so an absent margin means the default, not "none". A
viewer gets all six numbers from `Schema.pageMargins(doc)`. Where Word puts
things: the header at `header` from the top, the body from `top`, the footer's
last line at `footer` from the bottom, footnotes at the foot of the body (above
`bottom`); Word pushes the body down when a header is taller than `top - header`
leaves room for, and up when a footer is.

### Headers, footers and the first page

`page.header` / `page.footer` are one line with three slots:
`{ left?, center?, right?, size?, color? }` (9pt grey by default).
`page.firstHeader` / `page.firstFooter` replace them on the first page only
(Word's "Different first page"); `page.evenHeader` / `page.evenFooter` on even
pages (Word's "Different odd and even pages"), making `header` / `footer` the
odd pages'. A kind with no variant shows its default on those pages too, and
`{ "blocks": [] }` (or a band with no text) leaves that page blank when the kind
has a default:

```jsonc
"page": {
  "firstHeader": { "left": "ACME LTD", "right": "{date:d MMMM yyyy}" },
  "header": { "left": "Acme | Proposal 42", "right": "Page {page} of {pages}" },
  "firstFooter": { "blocks": [] },
  "footer": { "left": "{author}", "right": "{title}" }
}
```

Parts are numbered by slot: `{kind}1.xml` the default, `2` the first page, `3`
even pages, with `w:titlePg` / `w:evenAndOddHeaders` set accordingly. `read()`
returns the variants from any producer while the switch that makes Word show
them is on.

Band text takes live Word fields: `{page}`, `{pages}`, `{section}`,
`{sectionpages}`, `{author}` (`meta.author`), `{title}` (the document `title`),
`{filename}`, `{date}` and `{time}` in the reader's locale, or
`{date:FORMAT}` / `{time:FORMAT}` with a Word picture (`{date:yyyy-MM-dd}`,
`{time:HH:mm}`). Names are lower-case and exact; anything else in braces is
literal, and in the body every token is literal. The cached result is
deterministic: `1` for the page numbers, the section's number for `{section}`, the author and title for
AUTHOR and TITLE, nothing for DATE, TIME and FILENAME. `Schema.splitFieldTokens()`
and `Schema.fieldTokenOf()` are the grammar.

`meta: { author }` is `docProps/core.xml` `dc:creator`. The title stays the
top-level `title` (`dc:title`); there is no `meta.title`, which validation
refuses and `validateAndRepair` moves to `title`.

A header or footer can also hold blocks, `{ blocks: [...] }` -- the body's
vocabulary less chart and pageBreak -- for a letterhead's logo and address, with
the field tokens live in its run text.

### Named images

The host registers images by name; the model places them by name, in the body
or a header or footer, and never carries the bytes:

```ts
const images = { logo: { data: logoPngBytes, widthPx: 150, heightPx: 50, alt: "Acme Ltd" }, seal: sealDataUrl };

Agent.guide({ images });      // the guide, plus a section listing image:logo and image:seal
Agent.jsonSchema({ images }); // image src takes exactly those names, or a data URL
Agent.toBytes({ page: { header: { blocks: [{ type: "image", src: "image:logo" }] } }, blocks }, { images });
```

Each image is PNG or JPEG bytes, a data URL, or `{ data, widthPx?, heightPx?, alt? }`,
checked as it is registered against `imageLimits` (`maxBytes` 5 MiB, `maxWidthPx`
and `maxHeightPx` 4096, `maxImages` 32 by default); a refused one throws
`ImageRefused` with a stable `reason`. An `image:` name nobody registered is a
validation error with `code: "image_unknown"`. A named image writes exactly what
the same image as a data URL writes, and the PHP package does the same thing
byte for byte.

### Writing onto a letterhead

`toBytes(doc, { template })` takes a .docx template's styles and theme.
`templateParts` says which parts to take, any of `styles`, `headers`, `footers`
and `page` (its size and margins); a header or footer is carried byte for byte,
with its images and links. The document's own values win.
`templateFirstPageOnly: true` keeps the letterhead on page one:

```ts
Agent.toBytes(doc, { template, templateParts: ["styles", "headers", "footers", "page"], templateFirstPageOnly: true });
```

`read()` returns a header or footer with a picture, a table or more than one
line as `{ blocks: [...] }`, and a one-line one as its three slots.

## API

`Agent` (static) mirrors the PHP surface:

- `validate(doc)` → structured errors `{path, message}[]` (empty = valid)
- `validateAndRepair(doc)` → `{ok, schema, errors}` (coerces strings to runs,
  clamps heading levels, drops unknown block types with the error retained)
- `toBytes(doc)` → `Uint8Array` (universal, deterministic output)
- `toBytes(doc, { template, templateParts?, templateFirstPageOnly? })` → render onto a house template:
  its styles and theme, and its headers, footers and page when asked for
- `write(doc, path)` → `{path, bytes, blocks}` (Node only)
- `read(bytes, { refuseTrackedChanges?, preserveTrackedChanges?, maxRepeatedBytes?, maxAttributes?, maxNamespaceLookups? })` / `fromBytes(...)` → `Doc` (universal; reads `.docx`,
  legacy `.doc`, `.odt` and `.rtf`, decided from the bytes; tolerates
  Word-authored files — outlineLvl headings, named highlights, footnotes (any
  ids; Word's own separators skipped), unknown constructs degrade to
  paragraphs)
- `toMarkdown(doc)` / `fromMarkdown(md)` → the Editor bridge (GFM: headings,
  `**`/`*`/`~~`, inline code, links, nested lists, tables, fenced code,
  blockquotes, images, `---`)
- `describe(doc)` → plain-text summary (title, block counts, word count)
- `styles(doc?)` → every size and space the document is written with, in the shape of its `styles`; without a document, the defaults
- `jsonSchema()` → JSON Schema for LLM tool-use
- `diff(a, b)` / `reduce(doc, opOrOps)` / `reduceWithReport(doc, opOrOps)` /
  `opSchema()` / `equivalent(a, b)` → document versions as ops (see below)
- `version()` → package version

Markdown is lossy only where GFM has no syntax: underline / color / highlight
decorations, paragraph alignment, image pixel sizes, and page breaks are
dropped on `toMarkdown`; everything else round-trips.

Images are embedded from data URLs (PNG/JPEG); when `widthPx`/`heightPx` are
omitted the intrinsic size is sniffed from the bytes (PNG IHDR / JPEG SOF)
and capped at 6.5in width keeping aspect.

## Rendering onto a house template

Every document used to come out in the built-in look, so an automation that
produced a structurally correct `.docx` still needed a human to re-apply the
house style. Pass a `.dotx` (or `.docx`) and it renders onto that template's
typography instead:

```ts
Agent.toBytes(doc, { template: dotxBytes });           // universal — bytes
await Agent.write(doc, path, { template: "/t/house.dotx" }); // Node — bytes or a path
```

It **binds by style name**, with nothing to configure. The document model already
uses Word's own style ids, so a template that defines `Normal`, `Heading1..n`,
`Quote` and `Hyperlink` binds on its own. The template's `word/styles.xml` and
`word/theme/theme1.xml` are carried through verbatim; definitions it does not have
(`CodeBlock`, `InlineCode`, heading levels it omits) are supplied from the
built-in set.

The theme travels **with** the styles deliberately. A style that names a theme
colour or font resolves against whatever theme is in the package, so taking styles
alone would give you the template's structure in the default's colours — a wrong
answer that looks deliberate.

**What the template does NOT bring, yet:** `w:sectPr` (page size, margins,
headers, footers), `word/numbering.xml` (your lists reference numbering ids this
package defines) and `word/settings.xml`. So list markers and page setup are still
ours; the typography, colours and theme are the template's. A cover page is a
`sectPr`-and-headers job and is not here.

**An unusable template throws `TemplateException` rather than falling back.** A
document that silently comes out in the wrong style is the failure this option
exists to end — and it gives a host a way to validate a customer-supplied template
at upload time rather than at render time.

> **One difference from the PHP engine.** This port does not emit a
> `ListParagraph` paragraph style on lists and defines no `Title` or
> `ListParagraph` style, where PHP does both. So a template's *List Paragraph* and
> *Title* styles bind under PHP and have nothing to bind to here. It is recorded in
> the parity suite's divergence list; reconciling it changes rendered output for
> existing consumers either way.

Output stays deterministic: the same document and the same template always produce
the same bytes.

## Document versions as ops

A version history cannot keep a .docx per edit, and hashing the bytes cannot
keep a one-word edit small. `Agent.diff(a, b)` is the op list that turns
document `a` into document `b`; store `diff(newer, older)` and a version is the
ops that restore it.

```ts
import { Agent, type DocOp } from "@particle-academy/last-word";

const ops: DocOp[] = Agent.diff(before, after);
// [{ op: "blocks.replace", path: "/blocks/4/rows/1/cells/1/blocks", index: 0, block: {...} }]

Agent.reduce(before, ops); // equals `after`, key order aside
Agent.diff(doc, Agent.read(Agent.toBytes(doc))); // [] — a save without a change records nothing
```

- **Exact.** `reduce(a, diff(a, b))` equals `b`. The ops are verified by
  replaying them; if they do not reproduce `b`, the diff is one `doc.replace`.
- **Small.** Every list is aligned by content — the blocks, a quote's blocks, a
  list's items and children, a table's rows, a row's cells, a cell's blocks — so
  rewording a paragraph inside a table cell is one `blocks.replace` at that
  cell's path, and moving a block is one `blocks.move`.
- **Same file, no ops.** Documents that write the same file (`equivalent(a, b)`:
  merged runs, a header row's bold, a dropped empty paragraph) diff to `[]`.
  Both documents must be valid, because that check writes them.
- **Interchangeable with PHP.** The same two documents give the same ops, in the
  same order, as `particle-academy/last-word`'s `Agent::diff`, so a history
  written by either runtime replays in the other.

Blocks have no ids, so a list op names the list by JSON Pointer and the item by
index:

| op | `path` ends in | value key |
|---|---|---|
| `blocks.insert` / `remove` / `move` / `replace` | `blocks` | `block` |
| `items.*` | `items` or `children` | `item` |
| `rows.*` | `rows` | `row` |
| `cells.*` | `cells` | `cell` |
| `doc.set` `{key, value}` | — (null removes; `blocks` refused) | `value` |
| `doc.replace` `{doc}` | — | `doc` |

`insert` clamps its index and creates a missing list; `remove`, `replace` and
`move` skip an index out of range; `move` removes at `from`, then inserts at
`to`. `reduce` never modifies its input and skips any op whose path, position
or key does not resolve. `opSchema()` is the JSON Schema for one op, for
validating ops on the wire or registering the vocabulary as an LLM tool.

`reduce` says nothing about an op it skipped. `reduceWithReport` returns the
same document plus one entry per skipped op:

```ts
const { document, skipped } = Agent.reduceWithReport(doc, ops);
// document: exactly what Agent.reduce(doc, ops) returns
// skipped:  [{ index: 2, op: "items.replace", code: "wrong-list-kind",
//              reason: "items ops edit a list whose path ends in /items or /children." }]
```

`index` is the op's position in the list (0 for a single op). The codes are a
closed list, `DocReducer.SKIP_CODES`: `unknown-op`, `invalid-doc`,
`invalid-key`, `invalid-path`, `wrong-list-kind`, `path-unresolved`,
`not-a-list`, `missing-value`, `invalid-index` and `index-out-of-range`, with
the same messages PHP's `Agent::reduceWithReport` gives.

## Sizes and spacing

A document's `styles` set the size and spacing of each kind of text once, instead of on every block:

```json
{
  "defaultSize": 11,
  "styles": {
    "heading1": { "size": 20, "spaceBefore": 18, "spaceAfter": 9 },
    "paragraph": { "spaceAfter": 6, "lineHeight": 1.15 },
    "list": { "spaceAfter": 3, "indentLeft": 18 }
  },
  "blocks": []
}
```

In points; `lineHeight` is a multiple. What you leave out keeps its default, and these defaults are the
same in the PHP, Node and Python packages:

| Key | `size` | `spaceBefore` | `spaceAfter` | `lineHeight` | `indentLeft` | `indentRight` |
|---|---|---|---|---|---|---|
| `title` | 28 | 0 | 12 | 1.079 | | |
| `heading1` to `heading6` | 18, 16, 14, 13, 12, 11 | 12 | 6 | 1.079 | | |
| `paragraph` | `defaultSize` (11) | 0 | 8 | 1.079 | | |
| `list` | `defaultSize` | 0 | 0 | the paragraph's | 36 a level | |
| `quote` | `defaultSize` | the paragraph's | the paragraph's | the paragraph's | 36 | 0 |
| `codeBlock` | 10 | 0 | 0 | 1 | 0 | 0 |
| `inlineCode` | 10 | | | | | |
| `footnote` | 10 | 0 | 0 | 1 | | |

`Agent.styles(doc)` answers with every one of these values as the document is written, and `Agent.styles()` with the
defaults. The answer has the shape of `styles`: show it in a settings form, change a value, set it back.

- **A block or a run wins over `styles`, and `styles` win over the default.**
- Body text has no `size` here: `defaultSize` is that setting. `paragraph` also covers table cells and
  the text of headers and footers that hold blocks.
- List items touch, and the space after the last one is the paragraph's, until the list's `spaceBefore` or
  `spaceAfter` is more than 0. Then every item has both.
- `title` changes the Title style in the file. No title is put on the page by itself, so nothing else shows it.
- An unknown key or a value Word does not take (a size outside 1 to 1638, a space or indent outside 0 to
  1584, a line outside 0.06 to 132) is refused, and dropped by repair.
- **With a `template`, its own styles win where `styles` say nothing.** What `styles` do say is written on the
  paragraphs and runs themselves, because the template's styles are copied byte for byte. Such a file reads
  back with the values on its blocks, not in `styles`.
- `read()` returns the sizes and spacing of a file's own styles here, once, where they are not the defaults.
- Page margins are set in `page.margins`.

## Formatting that comes from styles

Most Word documents are set by their styles. `read()` works out what each paragraph and run ends
up with: the document defaults, the theme's fonts, the table style, the paragraph style and
everything it is based on, the list level, the character style, then what the text states itself. A
value is returned only where it differs from what the writer would use unasked, so a plain document
stays short. The size and spacing of the file's own styles come back once, in `styles`. Written back, the
document looks like the file.

`false` is a real value for `bold`, `italic`, `underline` and `keepNext`: a heading that is not bold
reads as `bold: false`, because the writer's headings are bold.

What is still lost, and reported in `unrepresented`:

| Lost | Kind |
|---|---|
| all caps, hidden text, super- and subscript, raised or stretched text, double strike, outline and shadow, any underline but a single one; in a one-line header or footer, everything but its size and colour | `run-style-dropped` |
| first-line and hanging indents, tab stops, the numbers of numbered headings, a page break set by a style where the model has none, exact line heights and automatic spacing (the nearest value is used) | `layout-not-preserved` |
| lines that only a part of a table style draws (under its header row, say); a header row without shading, which is written grey | `format-approximated` |

What is still lost without a report:

- empty paragraphs, and with them the height of an empty table cell;
- the gap between a paragraph's border and its text;
- the font and colours of code blocks: only their size and spacing are kept, in `styles`;
- the bullet characters and number formats of a list;
- a table no wider than what it holds: it is written as wide as the text column;
- frames.

Styles of the file's own making are not kept by name: their look is on the text itself. To keep a house
style as styles, write onto it as a `template`.

## One page setup, for now

**Mixed pages.** A `pageBreak` carrying `page` changes the page from there on:
`{"type": "pageBreak", "page": {"orientation": "landscape", "margins": {"left": 28.8, "right": 28.8}}}`.
It is `fine-print`'s vocabulary, and there is no `sections` key. `margins` merge side
by side and every other key is replaced whole; `firstHeader` / `firstFooter` are never
inherited; `{"type": "pageBreak", "page": {}}` starts a new stretch with nothing changed.
`page.background` on a break, `page` on a break in a quote or a table cell, page keys
straight on a break and a top-level `sections` are refused; repair moves page keys into
`page`, with a note. In the file each stretch is a Word section.

Reading works the other way round: top-level `page` is the FIRST section, and each later
one a break holding only what differs from the page before it. `oddPage` / `evenPage` read
as a break and a report, `continuous` with the same size and orientation as no break and a
report, `continuous` with another size or orientation as a break. `w:cols` above 1, a
page-number restart and a paper other than letter, legal or A4 are dropped and reported:
`"unrepresented": [{"where": "/blocks/2", "kind": "layout-not-preserved", "count": 1}]`, at
`/page` for the first section.

## Reading .doc, .odt and .rtf

`Agent.read()` decides the format from the bytes, never a file name, and
returns the same document shape for all four:

| Format | Comes through | Does not |
|---|---|---|
| `.docx` | everything above | — |
| `.doc` (Word 97-2003) | paragraphs, headings (by built-in style, so localised names work), direct bold / italic / underline / strike, hyperlinks, nested bulleted and numbered lists, tables with header rows, page breaks | style-inherited formatting, fonts / sizes / colours, images, text boxes, headers / footers / footnotes / comments, merged cells, title |
| `.odt` | headings, paragraphs, bold / italic / underline / strike, hyperlinks, nested lists, tables with header rows and merged cells, spaces / tabs / line breaks, page breaks, title | images and frames, footnotes, comments, tracked deletions, fonts / sizes / colours |
| `.rtf` | headings (style name or outline level), direct bold / italic / underline / strike, hyperlinks, nested lists, tables (header rows where `\trhdr` marks them), Unicode, `\ansicpg` code pages, title | images and objects, footnotes, headers / footers, fonts / sizes / colours, merged cells, double-byte code pages written as raw bytes |

The compound-file (MS-CFB) and Word binary (MS-DOC) readers are this
package's own code: still zero dependencies. A document converted from
`.docx` to `.doc` and `.odt` by LibreOffice reads back identical to the
`.docx`; the `.rtf` differs only in a header-row flag LibreOffice does not
write. The PHP and Python engines assert the same result on the same bytes
(`test/fixtures/formats/report.read.json`).

What it cannot read it refuses with `UnsupportedFormatException`, whose
`format` names what the bytes are: `doc` for a Word 6/95 or encrypted file,
`xls`, `ppt`, `msg` or `cfb` for another compound file, `xlsx`, `pptx`,
`ods`, `odp`, or `unknown`. A damaged file in a supported format throws a
plain `Error` instead.

## Word and LibreOffice templates (.dotx, .ott)

A `.dotx` is a `.docx` whose main part is declared a template; an `.ott` is an
`.odt` whose `mimetype` (and manifest root entry) says `text-template`.
`Agent.read()` reads both exactly as it reads their twins and adds
`sourceKind: "template"`. A document read has no `sourceKind` key, as before.

```ts
import { Agent, convertTemplate } from "@particle-academy/last-word";

Agent.read(dotxBytes).sourceKind;     // "template"
convertTemplate(dotxBytes);           // .docx bytes ("document" | "template" | null = flip)
```

```
npx last-word template:convert letterhead.dotx letterhead.docx
npx last-word template:convert memo.odt memo.ott --to=template
```

Conversion rewrites only the declaration: the content-type value in
`[Content_Types].xml`, or the ODF `mimetype` entry plus the manifest's root
`media-type` (ODF 1.3 requires the two to match). Every other member is copied
as its original zip record, byte for byte, and `mimetype` stays first and
stored. No reader or writer is in the path.

Refused with `OfficeTemplateRefused` (a constant `reason`): macro-enabled
templates `.dotm` (`macro_enabled`; never read, never converted, and a `.docm`
is not converted either), a package declaring a template of another family or
whose parts disagree with its declaration (`family_mismatch`). The archive
guards apply first, so bombs and unsafe names throw `ArchiveRefused` as for any
document. Same behaviour, reasons and output bytes as the PHP package.

## Cross-language parity

As of 0.2.0 the metadata slots match the PHP mirror exactly: the title is
carried in `docProps/core.xml` (`dc:title`) and the code block `language` in
a `lastword:code:{lang}` content-control tag (quotes use `lastword:quote`),
so the **same file opens in either engine** — title and code language
round-trip Node ↔ PHP in both directions. Files written by PHP 0.1.x
(Title-styled paragraph, `LastWordCode_{lang}` bookmark) still read fine;
the sibling repo's canonical fixture is frozen into each test suite as a
cross-read vector.

---

## ⭐ Star Fancy Dev Kit

If this package is useful to you, a quick ⭐ on the repo really helps us build a better kit. Thank you!
