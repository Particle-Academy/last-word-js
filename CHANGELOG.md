# Changelog

All notable changes to `@particle-academy/last-word` are documented here.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.21.2] - 2027-01-02

### Security

- Reads now honor the archive settings supplied by the app. Very large or
  deeply nested files are refused before they use too much memory. Refusals
  identify the setting and its value. **Consumer action:** raise the named
  read setting deliberately for trusted files that need a larger budget;
  the existing defaults are unchanged. Local path reads use `maxArchiveBytes`.

### Fixed

- Files whose writer streams its output (small ZIP64 archives) open again.

## [0.21.1] - 2027-01-01

### Security

- A small crafted document could consume far more memory or time than
  its size suggests. Additional content now shares the existing repeated-byte
  budget across DOCX, ODT and legacy DOC; ODT and DOC refuse a file that
  exceeds it. Repeated metadata lookups avoid unnecessary work. Stored
  first uses remain unchanged. **Consumer action:** upgrade if you read
  documents from other people; raise a limit only for trusted files
  after measuring them.

### Fixed

- `Agent.diff()` compares documents with more than 4,096 blocks. It refused them as nested too
  deeply. **Consumer action:** none.

## [0.21.0] - 2026-12-31

### Security

- **A small document from somebody else could use up the server's memory.** The readers had no limit on
  how much a document may contain once it is unpacked. They have one now: a document over it is refused with the existing
  `ArchiveRefused` limit error. Readers count model-bearing elements,
  structure, style metadata and attributes before constructing XML trees.
  Defaults across unique parts read are 400,000 model-bearing elements,
  2,000,000 structure elements, 100,000 style elements and 2,500,000
  attributes. These are independent of the existing archive byte limits.
  **Consumer action:** upgrade when accepting documents from other people.
  Lower all four configurable limits on smaller servers; raise the named
  limit only for trusted documents after measuring them. See the README
  for what each limit counts and the measured memory requirements.

### Changed

- Docs: how to read contents that somebody sent. The readers take contents only, so there is nothing to do.

## [0.20.0] - 2026-12-30

### Added

- **Sizes and spacing are settings of the document.** A new optional `styles` object sets the size, the
  space before and after, the line height and the indent of `title`, `heading1` to `heading6`,
  `paragraph`, `list`, `quote`, `codeBlock`, `inlineCode` and `footnote`, once for the whole document:
  `{"styles": {"heading1": {"size": 20}, "paragraph": {"spaceAfter": 6}}}`. The names and the defaults are
  the same in the PHP, Node and Python packages. A block or run that says otherwise wins. The
  README has the table. Three defaults changed in this package: see the default look below.
  **Consumer action:** none.
- `Agent.styles(doc)` gives every size and space a document is written with, in the shape of `styles`, and
  `Agent.styles()` the defaults, for a settings form.

### Changed

- **BREAKING: `read()` returns the formatting a .docx takes from its styles.** It used to read only what a
  paragraph or run states itself, so a document set by its styles came back in this package's own look,
  with nothing in `unrepresented`. Now the document defaults, the theme's fonts, paragraph, character and
  table styles, everything they are based on and the levels of a list are resolved, and a value is
  returned where it differs from what the writer uses unasked. A document this package wrote reads as
  before, but one written before this release says its old look: `heading1` at 20 and `inlineCode`
  at its old size in `styles`, and `spaceAfter: 8` on list items (see the default look below).
  What you may see that you did not:
  - `styles` (new, see above) with the size and spacing of the file's own headings, body text, lists, quotes
    and so on, where they are not the defaults. Blocks carry only what differs from that.
  - runs, paragraphs, headings, tables and cells with more of the keys they already had (`size`, `font`,
    `color`, `spaceAfter`, `borders`, `cellPadding`, `shading` and so on), and `defaultFont` and
    `defaultSize` from the default paragraph style. A file that names no font or size at all is in Times
    New Roman 10, as Word shows it.
  - `bold`, `italic`, `underline` or `keepNext` as `false`, where the style this package writes would turn it on.
    **Consumer action:** test these for being true, not for being there.
  - a list where a style numbers its paragraphs, a heading where a style is one by name (`heading 1`) or by
    outline level, a paragraph where the outline level is 9 (body text; it was a heading 6), and a
    `pageBreak` before a paragraph whose style starts a page.
  - a header or footer line with the `size` and `color` its style gives it.
  - more entries in `unrepresented`: `run-style-dropped`, `layout-not-preserved` and `format-approximated`
    for what the model cannot hold. The README lists it.

  **Consumer action:** none to write a document back; it now looks like the file. If you want your own look
  on a document you read, drop the formatting keys, `styles`, `defaultFont` and `defaultSize` before you write it.
- **BREAKING: `read()` returns a list item's paragraph properties** (`align`, `spaceBefore`, `indentLeft`,
  `shading` and so on), which were already written. **Consumer action:** none.
- **BREAKING: `bold`, `italic` and `underline` set to `false` are written**, so they win over the style of a heading,
  a quote or a link, and over the bold of a header row; so is `keepNext: false` on a heading. They used to
  do nothing. **Consumer action:** leave the key out where you do not mean it.
- **BREAKING: a document that does not say how it looks now looks as it does from PHP and Python.** Three
  defaults of this package differed: heading 1 is 18pt (was 20pt), inline code is 10pt (was the size of the
  text around it), and the items of a list stand against each other (were 8pt apart). List items use the
  `ListParagraph` style, so a template's own list style applies to them. The same model must look the same
  from each package, now that `read()` returns the formatting of a file's styles.
  **Consumer action:** none if the new look is fine. To keep the old one, set this on the document:
  `styles: { heading1: { size: 20 }, list: { spaceAfter: 8 }, inlineCode: { size: 11 } }`. Give `inlineCode` your
  `defaultSize` if you set one. Inline code used to take the size of the text around it, so code inside a
  heading or a footnote also needs a `size` on its run.

### Security

- **BREAKING: a file with more than 256 attributes on one XML element is refused** with `ArchiveRefused`:
  `reason` is `archive_limit`, and the new `limit`, `max` and `actual`, and the message, name the limit
  `maxAttributes`, its value and what the file needs. This package reads such a file quickly, but not every
  reader does, and the PHP, Node and Python packages give one file one answer. A part in an encoding that
  these files do not use (UTF-7 or EBCDIC, say) is refused too, with the reason `archive_unsupported`. Files
  from Office, LibreOffice and this package are far below the limit and read as before.
  **Consumer action:** none. If a file you trust is refused, raise the limit:
  `Agent.read(bytes, { maxAttributes: 1000 })`. `fromBytes()`, `toBytes()` (for a template) and
  `convertTemplate()`, in a new last argument, take it too. A template over it throws `TemplateException`,
  as for the other limits.
- **BREAKING: a file with more than 250 million namespace lookups is refused** the same way, with the limit
  `maxNamespaceLookups`: the declarations in scope, added up over the elements and attributes of the file.
  Files from Office, LibreOffice and this package are far below it.
  **Consumer action:** none. If a file you trust is refused, raise the limit:
  `Agent.read(bytes, { maxNamespaceLookups: 1_000_000_000 })`, wherever `maxAttributes` goes.

## [0.19.2] - 2026-12-30

### Fixed

- **What a table cell holds can no longer end its cell or its row in markdown.** Code, a link's address or a table
  in the cell split the column where a backslash stood before a pipe, and a `\r` began a new row.
  A pipe in code or in a link's address is now written `\|`. Where an odd number of
  backslashes stands before it, GFM has no way to write it, so in code that one backslash and
  the pipe become plain text between two code spans, and in an address the pipe becomes `%7C`.
  A line end (`\r`, `\r\n` or `\n`) in a run is a space, in headings and lists too; in an address in a cell it is
  `%0D` or `%0A`.
  `fromMarkdown()` reads `\|` in a cell as a pipe in code and addresses too, as GFM does; it
  kept the backslash. **Consumer action:** none, unless you compare the markdown of such cells.

### Security

- **A small hostile file or text can no longer keep a reader busy.** `trim` was a pattern that
  took time with the square of the length on a long run of spaces inside a text: 60 KB of
  spaces in a .doc, .odt or .rtf paragraph or title, or in a .docx header, took 5 to 11
  seconds, as did `;` in an RTF style name, and writing such a text in a table of contents or
  a field. In `fromMarkdown()` the same went for a long run of `[` or `![` and for spaces in
  the second line of a table. All of them now take the time their length takes (milliseconds),
  and read the same. **Consumer action:** none; update if you read files or markdown from others.
- **Quotes in quotes in markdown end at 120 deep.** What is quoted deeper is read as text of
  the 120th quote. Past 120 such a document could not be written, and past a few thousand the call threw.
  **Consumer action:** none.

## [0.19.1] - 2026-12-27

### Changed

- Tests: the fancy-conformance pin moved from 0.71.0 to 0.72.0 (dev-only). No runtime change; nothing to do.
- Tests: the fancy-conformance pin moved from 0.70.0 to 0.71.0 (dev-only). No runtime change; nothing to do.
- Tests: the fancy-conformance pin moved from 0.64.0 to 0.70.0 (dev-only). No runtime change; nothing to do.

### Fixed

- `describe()` counts blocks and block types on the accepted text, matching its
  word count; pending changes keep their separate line. Accepting deleted or
  moved-away text retains its bookmark as an empty point in both the default
  reader and `Revisions.accepted()`, so internal links still have a destination.
  Hidden and non-body bookmarks remain excluded. No consumer action is needed.
- CI builds before testing so the built CLI end-to-end check runs on fresh
  checkouts. No consumer action is needed.

## [0.19.0] - 2026-12-23

### Added

- **`read(bytes, { maxRepeatedBytes })`** sets how much of the result may be repeats of what a .docx holds once: a header many sections show, a footnote marked twice, a chart drawn twice. It counts bytes of compact JSON, without image data; the default is 20,000,000. Anything but a whole number above 0 throws a `TypeError`. See *Security*. **Consumer action:** none; raise it if a very large document you trust reports `layout-not-preserved` or `chart`.
- **Tracked changes in the model.** `Agent.read(bytes, { preserveTrackedChanges: true })` keeps a .docx's insertions, deletions, moves and formatting changes as `revision` on runs, paragraphs, headings and list items, and writing the document produces them again. Validated with a `code` per kind of mistake; repaired without ever dropping one; `describe()` gains a `Tracked changes:` line. What the model has no slot for is accepted and counted in `unrepresented` (`tracked-change`). `Revisions` is exported, with `Revisions.accepted(blocks)` for a renderer that has no notion of them. See AGENTS.md. **Consumer action:** none; it is off by default.
- **`read()` says when it flattened tracked changes.** The result carries `trackedChanges: {present: true, insertions, deletions, moves, formatChanges}`, absent for a file with none. `{ refuseTrackedChanges: true }` throws `TrackedChangesRefused` with the same counts instead. **Consumer action:** check it before writing a read document back over the original: that erases a person's pending changes.
- **Review comments, with replies and resolved state.** The document's `comments` list holds them (`id`, `author`, `initials`, `date`, `text`, `replyTo`, `done`); a run's `comments` names the ones it is about, and a run with `text: ""` is a point. Written as `word/comments.xml` and, for a reply or a resolved comment, `word/commentsExtended.xml`; read back, with everything dropped counted in `unrepresented` (`comment`). Validated with a `code` per kind of mistake and repaired. `describe()` gains a `Comments:` line, and `Comments` is exported. See AGENTS.md. **Consumer action:** none to keep working.
- **Shapes and text boxes.** A `shape` block draws a preset geometry with a fill and an outline; with `blocks` it is a text box. An `anchor` (`horizontal`, `vertical`, `wrap`, `allowOverlap`) floats it beside the text; without one it is inline. Written as `wps:wsp`, read from DrawingML and, approximately, from VML; validated with a `code` per kind of mistake; repaired without losing text; capped at 1,000 shapes a document, 500 blocks and 32,768 characters a box. `describe()` gains a `Shapes:` line, and `Shapes` and `Anchor` are exported. See AGENTS.md. **Consumer action:** none to keep working.
- **Bookmarks, internal links, body fields and a table of contents.** `run.bookmark` names a place and `run.link: "#name"` jumps to it; `run.field` is one field token (`{page}`, `{date:yyyy-MM-dd}` ...) as a live Word field in body text; `{"type": "toc", "levels": 2}` is a table of contents Word fills in when the file opens. All four are written as PHP writes them, read back to the same model, validated and repaired. A TOC whose end is missing, one in a table cell or a quote, and fields that do not balance inside a paragraph read as their text and are counted in `unrepresented` as `structure-not-recovered`. `describe()` gains a `Bookmarks:` line. See AGENTS.md. **Consumer action:** none to keep working.
- `describe()` says what PHP's says: a `Page header: n blocks (...)` line for each `{blocks}` band, and `Not represented (...)` with what `read()` could not keep. **Consumer action:** none, unless you compare the whole text.
- **`page.background` and `page.border`: a page colour and a frame around the page.** `background` is a hex colour behind every page; `border` is `{width, style, color, inset}`, as PHP and Python have had it. Both are read back, a `pageBreak.page` may carry a `border` of its own (`{"style": "none"}` removes it), and the validation codes and messages are PHP's. **Consumer action:** none.
- **`templateParts`: write onto a letterhead.** `toBytes(doc, { template, templateParts: ["styles", "headers", "footers", "page"] })` carries the template's own headers and footers byte for byte, with their images and links, and its page size and margins. The document's own values win. `templateFirstPageOnly: true` keeps the letterhead on page one. A part that could fetch, run or point outside the package (a linked image, an embedded object, an SVG, an `INCLUDEPICTURE` field, a DOCTYPE) is refused with `TemplateException`, as in PHP. Default: the styles and theme only, as before. **Consumer action:** none.
- **`{blocks}` headers and footers are read back.** What `toBytes()` writes from `page.header: {blocks}` now reads as those blocks, and so does a Word letterhead with a logo, a table or several paragraphs; what blocks cannot hold (a linked or VML picture, a chart) is counted in `unrepresented` at `/page/header` or `/page/footer`. **Consumer action:** none; see the breaking note under *Changed*.
- **Text columns, column breaks and continuous breaks.** `page.columns` (on the document or a break) is `{count, space?, separator?, widths?, spaces?}`; a `{"type": "columnBreak"}` block moves on to the next column; `pageBreak.page.start: "continuous"` changes columns on the same page. Written, read back, validated and repaired as PHP does, with its codes: `columns_invalid`, `columns_count_exceeded`, `columns_space_invalid`, `columns_width_invalid`, `columns_too_wide`, `section_start_invalid`, `section_continuous_invalid`, `column_break_nested`, `column_break_outside_columns`. Tables and charts lay out against the narrowest column (an image is capped at 6.5in, 624px, only), and `describe()` gains a `Columns:` line. See AGENTS.md "Columns". **Consumer action:** none to keep working.

### Changed

- **BREAKING: how deep blocks may nest has a limit**, and a document past it is invalid, with `code: "nesting_too_deep"`. A quote counts 2, a table 3 and a text box 9, and the blocks around any one block may add up to 240 (120 quotes, or 80 tables); a header, a footer and a footnote start again. There was no limit: 0.18.0 wrote 500 quotes one inside another and read them back. The limit keeps what is written within the 257 levels of elements a part may now have (next entry). It belongs to the format and is not an option. **Consumer action:** if you hold documents nested deeper than that, `toBytes()` now throws for them: run `validateAndRepair()` first. It puts what the block past the limit holds in that block's place, so the text stays and the deepest quotes or tables around it go.
- **BREAKING: `read()` throws `Could not parse word/document.xml.` for a document part whose elements nest past 257 levels.** 0.18.0 read such a file with its text, at any depth; now none of it is read. That is a file it wrote from 127 or more quotes, or 85 or more tables, one inside another, and any file with 127 or more content controls around one paragraph. A file within 257 levels whose blocks nest past the limit above reads with all of its text: the quotes or tables past it are replaced by what they hold, counted in `unrepresented` as `nested-block`. **Consumer action:** none for documents people write. If you store files nested that deep, read them with 0.18.0, flatten them and write them again before you upgrade.
- **Each distinct picture is stored in the file once**, however many times the document shows it, named by the first drawing that shows it. Each drawing keeps its own relationship. **Consumer action:** none, unless you compare the bytes of a document that shows one picture twice.
- **The 32 MiB limit on header and footer images counts each distinct image once**, however many headers and footers show it. **Consumer action:** none.
- **A number that is not finite is invalid everywhere.** An image's `widthPx` / `heightPx` and a header or footer's `size` took `Infinity`. A finite number larger than the format holds is written as the most it holds. **Consumer action:** none.
- **BREAKING for TypeScript: the `Block` union has three more members** (`toc`, `columnBreak`, `shape`), so an exhaustive `switch (block.type)` (one that ends in a `never` check) no longer compiles. **Consumer action:** add a case for each, or a `default`. For a renderer: a `toc` is a list of the headings, a `columnBreak` can be skipped, and a `shape`'s `blocks` are ordinary blocks to show. JavaScript and a `switch` with a `default` need nothing.
- **BREAKING: `read()` returns only what `validate()` accepts.** A border style, colour, size, line height, table width, header distance or list level outside the model is dropped, or brought into range where there is a nearest value (a list level is held to 0-5), and what is dropped is counted in `unrepresented`. The value used to be passed on, and writing the document back threw. **Consumer action:** none, unless you read such a value yourself.
- **BREAKING: a template whose header, footer, styles or theme part is not well-formed XML is refused** with `TemplateException` (`The template's ... part is not well-formed XML.`): a bare `&`, a repeated, unquoted or valueless attribute, a control character, bytes that are not UTF-8 and the like. The parts are copied as they are, so the document could not be opened. **Consumer action:** open such a template in Word and save it again.
- **BREAKING: `Agent.jsonSchema()` is PHP's own schema** (draft 2020-12), so a model gets the same instructions from either package. It now has one node per block type, each with its own required keys, and covers columns, shapes, contents, comments and tracked changes. Definitions are under `$defs` and not `definitions`, `$defs.block` is a `oneOf`, the title is `LastWord Document`, and an image's `src` has a pattern (png and jpeg data URLs; `validate()` is unchanged). PHP's `portable` input node is left out: this package does not read it. **Consumer action:** none if you hand the schema to a model whole. If your code reaches into it, replace `definitions` with `$defs` and find a block by `properties.type.const` in `$defs.block.oneOf`.
- **BREAKING: `revision` on a run, a paragraph, a heading or a list item is validated and written.** It used to be an unknown key, ignored. `toMarkdown()` and `describe()` leave deleted and moved-away text out. **Consumer action:** if you kept data of your own under that name, rename it.
- **BREAKING: `read()` returns a Word file's review comments** in `doc.comments`, and splits a paragraph's runs where a comment starts or ends, each covered run naming it in `comments`. **Consumer action:** writing a read document back now writes its comments: delete `doc.comments` and every run's `comments` first if it must go out clean. Code that finds text by run index must allow the extra runs.
- **BREAKING: `comments` on a document or a run is validated.** It used to be an unknown key, ignored. **Consumer action:** if you kept data of your own under that name, rename it.
- **BREAKING: `read()` returns `shape` blocks** for the shapes and text boxes of a Word file's body, which it used to skip along with their text. Of an `mc:AlternateContent` holding both a DrawingML shape and its VML copy, one is read. **Consumer action:** allow the new block type; a renderer that cannot draw one must show its `blocks` as ordinary blocks.
- **BREAKING: `link: "#name"` without a bookmark of that name (ignoring case) is invalid**, with `code: "bookmark_unknown"`. It used to be written as an external link that went nowhere. **Consumer action:** put `"bookmark": "name"` on the run to jump to, or run `validateAndRepair()`, which drops the link and keeps its text.
- **BREAKING: `read()` drops an internal link to a bookmark the document does not hold**, in every format, keeps its text and counts it in `unrepresented` as kind `link`. The .odt, .rtf and .doc readers read no bookmarks, so every internal link from those formats goes. **Consumer action:** if you used those links, read the `link` count and add them again with a `bookmark` on the target.
- **BREAKING: `read()` returns a `toc` block and `field` / `bookmark` runs** where it used to return Word's cached entries and values as plain text. **Consumer action:** if you reject unknown block types or join runs yourself, allow them; a field's `text` is still the value Word showed.
- `describe()`'s word count includes the title and code blocks, as PHP's does. **Consumer action:** none, unless you store the number.
- **BREAKING: `read()` returns columns and continuous section breaks instead of dropping them.** `page.columns` appears, a continuous section reads as a `pageBreak` whose `page.start` is `"continuous"`, and a column break in a section with columns splits its paragraph around a `columnBreak` block. **Consumer action:** if you treat every `pageBreak` as a new page, check `page.start`; if you reject unknown block types, allow `columnBreak`.
- **BREAKING: `page.columns` and `pageBreak.page.start` are validated.** Both used to be ignored. **Consumer action:** run `validateAndRepair()` and branch on `code`.
- `validateAndRepair()` drops a chart or page break from a `{blocks}` header or footer, as PHP does, instead of leaving the document invalid. **Consumer action:** none.
- `describe()`'s "Layout not preserved" line lists what it counts in PHP's new words. **Consumer action:** none, unless you match that text.
- Dev: fancy-conformance `^0.64.0` (was `^0.45.0`); no row is skipped. Test-only.
- **BREAKING: `read()` returns a header or footer of more than one line, or with a picture, as `{blocks: [...]}`** instead of flattening its text into `left` / `center` / `right`. **Consumer action:** if you read `page.header.left`, check for `page.header.blocks` first. A one-line header reads as before.

### Security

- **The bytes of a picture are worked through once, however many times it is shown,** to read, validate, repair and write, also where a file's pictures are of one size and differ by a byte. Each further drawing adds a small, constant time that does not depend on the size of the picture or on how many drawings came before it. The same holds for each run that shares a long link target. **Consumer action:** none.
- **What a file holds once and shows many times adds up to a limited model.** Each section has its own copy of its headers and footers, each footnote mark of its footnote and each drawing of its chart, so changing one never changes another. The first use of each is free; the repeats share one budget a read (`maxRepeatedBytes`, 20,000,000 bytes of compact JSON without image data). Past it a break keeps the header or footer the page before it had and a repeated footnote mark is dropped (`layout-not-preserved` in `unrepresented`), and a repeated chart is dropped (`chart`). A header or footer a section only inherits is not a repeat. Each part is parsed once, also one that cannot be read. Paragraphs nested in a comment no longer repeat the text inside them. **Consumer action:** none; 100 sections that each show the same 400 KB letterhead stay far below it.
- **A package whose `[Content_Types].xml` nests past 257 levels is refused** with `OfficeTemplateRefused` (`refused_declaration`), so a macro-enabled type cannot be declared out of sight. **Consumer action:** none.
- **No value reaches the XML unescaped.** A border style is escaped where it is written, the borders in `revision.format.from` are validated as strictly as any others, and an image type from a data URL names a file and a content type only when it is a plain type name (else `bin`). Markup in one could add content to the document. **Consumer action:** none.
- **A hostile file cannot exhaust the stack or hold the process.** Reading takes time in proportion to the file for unbalanced fields, open move ranges, table rows and merged cells; an element with 200,000 children no longer overflows the stack; a list level of a billion no longer builds a billion lists. **Consumer action:** none.
- **Attributes are scanned in one pass.** The patterns both XML parsers used to find `name="value"` retried a long run without a `=` from every character, so one start tag of a few hundred kilobytes in an uploaded file could hold a process for minutes. **Consumer action:** none.

### Fixed

- **Text, pictures, footnotes, comments, bookmarks and page breaks beside a table of contents are kept** when they share a run, a tracked insertion, a link or any other wrapper with its field, or only its paragraph. The paragraph's own tracked change goes with the part after the contents. A contents field in a text box, or in a branch of `mc:AlternateContent` that is not read, no longer counts as the paragraph's. **Consumer action:** none.
- **A footnote mark in a paragraph with only a picture or a page break is kept.** **Consumer action:** none.
- **A page break in a footnote is dropped and counted** (`layout-not-preserved`): a footnote holds none, and the document read from it was invalid. **Consumer action:** none.
- **More of what a file can say reads as a valid model:** a VML shape with a negative size has the default one; a line that holds a text box, even an empty one, is a rectangle at least 1 px across; columns are fitted to the page the model has, not to a paper it cannot name; a page border that leaves no room inside it, and a picture or chart size no drawing has, are dropped and counted. **Consumer action:** none.
- **`validateAndRepair()` and `describe()` never throw on an object where text goes,** such as one whose `toString` is not a function: it is empty text. **Consumer action:** none.
- **Control characters XML 1.0 forbids (such as U+0001) are left out of every text and attribute written.** One used to make the file unreadable. A vertical tab or a form feed between two words of one run becomes a space, so they stay two words; beside a space, or at either end of a run, it is left out. Tab and line breaks are kept. **Consumer action:** none.
- **A character reference to something that is not an XML character** (`&#0;`, `&#xD800;`, `&#x110000;`) is refused cleanly: in the document part `read()` throws `Could not parse word/document.xml.`, and any other part counts as unreadable. **Consumer action:** none.
- **A document read with comments writes back.** A comment over a bookmark, over another comment's point or over a field covers it without a gap, and one with nothing left in the model to be about is dropped and counted (`comment`): a comment on a picture alone, or on a code block, is one of those. **Consumer action:** none.
- **A footnote whose first paragraph has a formatting change is valid XML:** its number goes after all of the paragraph's properties. A footnote mark inside a field is kept, after the field. **Consumer action:** none.
- **A tracked change with nothing to be about** (an inserted mark on a paragraph holding only a bookmark, an inserted field with no value) is accepted and counted (`tracked-change`) by `read()` with `preserveTrackedChanges`, instead of giving a document that does not validate. Text inserted and then moved away reads as inserted and deleted. **Consumer action:** none.
- **Ids and names such as `constructor` are ordinary ones** for a relationship, a list, a highlight or a footnote. One used to throw or be misread. **Consumer action:** none.
- **A JPEG with fill bytes before its frame header is measured.** `sniffImageSize()` and `jpegSize()` returned null for one, so a picture without `widthPx` / `heightPx` was embedded at a default size. **Consumer action:** none.
- **A paragraph whose mark is deleted joins the one after it** when `read()` accepts tracked changes, as Word's Accept All joins them. It used to stay a paragraph of its own. The joined paragraph has the following one's properties. An empty paragraph after it is joined as well, and the joining stops there. It is the same in a header, a footnote, a text box and a code block. A mark that was moved away counts the same. **Consumer action:** none, unless you store block positions of a file with such a change: they shift.
- **A second mark on a footnote that holds tracked changes shows it with them accepted**, and they are counted (`tracked-change`) by `read()` with `preserveTrackedChanges`. The first mark the document keeps has them, so writing it back makes each change once; a mark in a code block, which holds no footnote, does not count. **Consumer action:** none.
- **Deleted text in what a field shows is not live text.** With `preserveTrackedChanges`, a simple or complex field shows what is left, and each deletion in it is counted (`tracked-change`). A field that is deleted as a whole stays, as deleted text. **Consumer action:** none.
- **A chart the reader does not support is counted** in `unrepresented` as `chart`, wherever it stands: another type than bar, line or pie, one of the newer chart types, or a part that cannot be read. It was skipped with no word of it. **Consumer action:** none.
- `validateAndRepair()` keeps the text of `{"type": "paragraph", "text": "..."}` (a heading and a list item too) as a run, as PHP does; it used to leave the block empty. **Consumer action:** none.
- **Element nesting past 257 levels is refused in every part of a `.docx`**, as PHP and Python refuse it, and as the ODT parser here already did. A header, footnotes or other part nested 258 deep counts as one that cannot be read, where 0.18.0 read it; for the document part see *Changed*. **Consumer action:** none, unless you make files that nest that deep.
- **`mc:AlternateContent` reads one branch, and never drops its text.** The first `mc:Choice` this package understands, else `mc:Fallback`; a choice it does not understand and that has no fallback is read as its text and counted in `unrepresented` as `shape`. Its text used to be read twice or not at all, depending on where it stood. **Consumer action:** none; read a document again if it may have lost or doubled such text.
- **Text the reader dropped in silence is kept:** text after a page break in the same paragraph, the shown value of a `w:fldSimple` field, and text inside inline wrappers the reader does not know. **Consumer action:** none.

## [0.18.0] - 2026-12-22

### Added

- **`Agent.reduceWithReport(doc, ops)` says which ops `reduce()` skipped, and why** (Particle-Academy/last-word#14). `reduce()` skips an op it cannot place (an `items.replace` at `/blocks`, a value under `block` where `item` is expected, an index past the end, an unknown `op`) and returns the document unchanged without a word. `reduceWithReport()` returns `{document, skipped}`: `document` is exactly what `reduce()` returns, and each skipped op is `{index, op, code, reason}` (types `SkippedOp`, `SkipCode`). Codes, a closed list in `DocReducer.SKIP_CODES`: `unknown-op`, `invalid-doc`, `invalid-key`, `invalid-path`, `wrong-list-kind`, `path-unresolved`, `not-a-list`, `missing-value`, `invalid-index`, `index-out-of-range`. The report comes from the same decision that skips the op, so the two cannot disagree; `DocReducer.applyAllWithReport()` is the same at the reducer level. Codes and messages are PHP's: `tests/doc-ops-parity.test.ts` now compares the PHP report on every parity case, so the test helper `scripts/php-diff.php` needs a PHP last-word with `reduceWithReport` (its `main`). `reduce()` is unchanged. The agent guide names the new method (new hash). **Consumer action:** none.

### Security

- Patch the Vite development dependency tree for GHSA-p4f5-76q4-ffq7; dev-server only; the published package is unchanged.

### Changed

- **CI: the lab-certificate gate verifies against the lab's rotated key list.**
  The lab's first signing key is retired: certificates it already issued still
  verify, and nothing new it signs ever can. Consumers do nothing.

- Rebranded the display name to Fancy Dev Kit (README and package description). Package names, the npm scope, URLs and the `fancy-ui` MCP id are unchanged.
- **Docs:** `AGENTS.md` added: the guide to using this package (install, its entries on the Fancy MCP catalog server, API essentials, traps), and it ships in the package. `CONTRIBUTING.md` added for the contributor notes, with `CLAUDE.md` as a symlink to it. The README points to the MCP server and to `AGENTS.md`. No code changed; nothing to do.
- CI: re-pin org third-party allowlist to 2614224

## [0.17.0] - 2026-11-14

### Added

- **Named images (CC-fancy-0039), at parity with PHP `particle-academy/last-word`.** The host registers images with the writer by name, `Agent.toBytes(doc, { images: { logo: <PNG/JPEG bytes or data URL>, seal: { data, widthPx: 150, heightPx: 50, alt: "Acme Ltd" } } })`, and the model places one with `{"type": "image", "src": "image:logo"}`: in the body, a footnote, or a header or footer that holds `blocks`, so a letterhead carries the logo. Resolved at write time to exactly what the same image as a data URL writes. A block's own `widthPx` / `heightPx` / `alt` win over the registered ones. `write()` takes the same option.
- `imageLimits` (`maxBytes` 5 MiB, `maxWidthPx` and `maxHeightPx` 4096, `maxImages` 32 by default; positive integers), checked as each image is registered. A refused one throws the new `ImageRefused`, whose `reason` is a stable code shared with PHP: `image_option_invalid`, `image_name_invalid`, `image_data_invalid`, `image_type_unsupported`, `image_too_large`, `image_dimensions_unreadable`, `image_dimensions_too_large`, `image_count_exceeded`, `image_limits_invalid`.
- `Agent.guide(options)` and `Agent.jsonSchema(options)` take `images`: the guide gains the same section PHP appends, listing each name with its type, pixel size, placed size and alt, and the image `src` gets a pattern taking exactly those names and PHP's description. **Without images both are what they were**; the guide's shared hash does not move.
- `Agent.validate(doc, options)` and `Agent.validateAndRepair(doc, options)` take `images`: a name nobody registered is an error with `code: "image_unknown"` (`ValidationError` gains an optional `code`), and `toBytes()` throws `SchemaException` carrying it.
- **`{blocks}` headers and footers are written** (PHP 0.14.0, last-word#6): the body's blocks less chart and pageBreak, in their own part with their own relationships, wrapped in the `lastword:band` content control, with field tokens live in run text. Validated as PHP validates them: never mixed with `left` / `center` / `right` / `size` / `color`, no chart, page break or footnote at any depth, images PNG or JPEG matching their type, at most 16 MiB each and 32 MiB across the header and footer. Every part matches PHP's byte for byte; conformance rows `0061` and `0069` now pass here. The reader does not yet return a band's blocks (rows `0064` and `0065` stay skipped, with that reason).
- `NamedImages`, `IMAGE_PREFIX`, `DEFAULT_IMAGE_LIMITS` and the `NamedImage` / `ImageLimits` / `ImageOptions` types are exported.
- Dev: `test/fixtures/named-images.json`, byte-identical to PHP's (both pin its sha256): four documents, among them the letterhead (logo, name and contact block in the header, page-numbered footer), the guide and schema text, every refusal and its code, and PHP's sha256 of every part each document writes, asserted here without PHP. `parity.test.ts` also diffs every part against a live PHP, and `named-images.test.ts` opens the letterhead in LibreOffice where it is installed. `scripts/php-tobytes.php` takes an optional options file (`images` / `imageLimits` only).

### Changed

- **A `{blocks}` header or footer with content used to be ignored here; it is now written.** **Consumer action:** if you passed one expecting nothing (it never rendered), drop it or expect it in the file; a malformed one now fails validation as it does in PHP.
- **An image `src` starting `image:` is now a named image.** Without `images` such a src was refused as "not a data URL" and `validateAndRepair()` dropped the image; it is now an `image_unknown` error, and repair keeps the block so the model can correct the name. **Consumer action:** none, unless you match that message; branch on `code`.
- `jsonSchema()`: every band key (`header`, `footer` and the first and even variants) is `oneOf` the one-line band or the new `blocksBand` definition, which replaces `blankBand` (its `{"blocks": []}` is a `blocksBand` with no blocks). **Consumer action:** none, unless you read `definitions.blankBand` by name.
- **Releases need a lab-run certificate.** `publish.yml` gains a read-only
  `lab-certificate` job that every publishing job needs: a tag is published only
  when the fancy-labs lab has certified that exact version and commit. Consumers
  do nothing; this changes how releases are cut, not what the package does.

## [0.16.2] - 2026-11-10

### Changed

- **The agent guide (`Agent.guide()`) covers the whole Agent surface.** Byte-identical to the PHP package's: it gains a "Working from an existing document" section (`read` / `fromBytes` and how a multi-section file reads, `describe`, editing by ops with `opSchema` / `reduce` / `diff` / `equivalent`, the markdown bridges, `convertTemplate`, and the PHP-only exchange surface), and step 3 names `validateAndRepair`. **Consumer action:** none; a guide-only change.

### Added

- Dev: `tests/agent-guide-covers-the-api.test.ts` fails when a function on `Agent` exists that the guide never names as code, unless it is on the test's allowlist with a reason (today `guide` and `version`).

## [0.16.1] - 2026-11-04

### Security

- **A chart's cached number is read in linear time.** The pattern could backtrack badly on a very long run of digits in a hostile file's chart cache. Every value it read is still read the same. **Consumer action:** none.

## [0.16.0] - 2026-11-04

### Fixed

- The test suite no longer leaves its parity folders and LibreOffice profiles in the temp folder. Nothing about the package changes.

**What you must do: only if you read a `.docx` with more than one section, or wrote a page key straight on a break.** Otherwise a document writes exactly what it did, byte for byte, and reads what it did.

### Added

- **Mixed page orientation in `.docx`.** A `pageBreak` carrying `page` starts a new Word section: the vocabulary `fine-print` already has, with no new element and no `sections` key. `margins` merge side by side; every other key is replaced whole; `firstHeader` / `firstFooter` are never inherited; `page.background` on a break and `page` on a nested break are refused; `{"type": "pageBreak", "page": {}}` is valid. Each text width gets its own header and footer parts, because one-line bands hard-code tab stops; the first stretch keeps `header1`-`header3` and `footer1`-`footer3`, so a document without such a break writes the same bytes. Later parts number from 5.
- `Schema.stretches()` and `Schema.isPageObject()`: the same reading of a document as `fine-print`'s.
- `describe` says `Stretches: 3 (portrait, landscape, portrait)` for such a document.

### Changed

- **BREAKING: reading a multi-section file.** Top-level `page` is now the FIRST section (it was the last), and each later section is a `pageBreak` holding only what differs, instead of the blocks running together. **Consumer action:** if you relied on `page` being the last section, read it from the last break's `page`, or merge them with `Schema.stretches()`. A file with one section reads as before.
- **BREAKING: `pageBreak.page` is no longer refused**, and repair keeps it: a document that was `ok: false` for that reason alone is now written. **Consumer action:** none, unless you relied on the refusal.
- Repair moves a page key written straight on a break into `page`, with a note, as `fine-print` does; a background goes, also with a note, and a `page` on a nested break or one that is not an object is removed with a note. Those were `ok: false` before. Validation still refuses all of them by name, and a top-level `sections`.
- Reading reports more through `unrepresented`, kind `layout-not-preserved`: `w:cols` above 1, a page-number restart and a paper size other than letter, legal or A4 are dropped, as they always were, and now say so, in a one-section file too. `oddPage` / `evenPage` starts read as a break and a report; `continuous` with the same size and orientation reads as no break and a report. **Consumer action:** none; if you treat any report as a failure, a custom paper size now is one.
- `{section}` caches its section's number rather than 1 in each later section's part. Word computes it; LibreOffice shows the cached one.

### Removed

- The refusal `pageBreak.page is not implemented in last-word yet`, and the `/page` report counting flattened section breaks. **Consumer action:** none. `/page` still reports what the first section drops.

### Security

- Every XML part of a file, read or carried, now goes through one gate
  (`reader/part-xml.ts`), which refuses a part declaring a DOCTYPE. A refused part reads as
  an unparsable one: an ODT part throws as it did, a template part throws
  `TemplateException`, and any other part reads as absent. **Consumer action:** none; no
  Word or ODF file has a DOCTYPE. A part that merely mentions the word in its text is no
  longer refused.
- A package whose `[Content_Types].xml` declares a DOCTYPE, or is in an encoding this port
  cannot read, is refused whole, with `OfficeTemplateRefused` reason
  `refused_declaration`, as a macro-enabled template is. **Consumer action:** none, unless
  you branch on `reason`. A merely malformed one reads as it did.

### Fixed

- Parts are read in their true encoding (UTF-16, or what the XML declaration names),
  as the PHP and Python packages read them, and the parser refuses any `<!` declaration
  instead of skipping to its first `>`.

## [0.15.0] - 2026-11-03

**What you must do: only if you write a table cell with a `colSpan` above 1000.**
That is far past what Word itself makes (Microsoft documents 63 columns). `validate()`
now refuses it and ``validateAndRepair()`` clamps it to 1000 with a note and keeps the text. Every other
document writes exactly what it did, byte for byte.

### Added

- `Schema.MAX_COL_SPAN` (1000), also the `maximum` of `colSpan` in `jsonSchema()`.

### Changed

- **BREAKING: `colSpan` above 1000 is a validation error**
  (``Cell `colSpan` must be at most 1000.``). **Consumer action:** none unless you
  write such a span; `validateAndRepair()` clamps it. `rowSpan` has no ceiling:
  nothing costs more than the rows that exist.

### Fixed

- The `.docx` reader truncates a fractional `w:gridSpan` and treats a negative one
  as 1, as PHP and Python always have, so what it returns validates.

### Security

- A table cell's column span had no upper limit, so a very small document could
  cost memory out of proportion to its size in `toBytes()` and `write()`. The
  validator, the repairer, the writer and the `.docx` reader now all hold it to
  1000. Reading a `.docx` clamps and keeps the text; it never refuses for this.
  **Consumer action:** upgrade, especially if you accept documents or `.docx` files
  from users or agents.

## [0.14.0] - 2026-11-03

**What you must do: only if your documents carry `pageBreak.orientation`,
`pageBreak.margins` (or any page key straight on a break) or a top-level
`sections`.** Those were silently ignored and are now errors. Remove them, or
use `pageBreak.page`, which `fine-print` honours for PDFs today and `last-word`
will honour in a later release. Until then `last-word` refuses it. A document
without those keys writes exactly what 0.13.0 wrote, byte for byte. Mirrors PHP
`particle-academy/last-word` [Unreleased], with the same messages.

### Changed

- **BREAKING: `pageBreak.orientation`, `pageBreak.margins`, `.size`, `.header`,
  `.footer`, `.firstHeader`, `.firstFooter`, `.evenHeader`, `.evenFooter`,
  `.background`, `.border` and a top-level `sections` were silently ignored and
  are now errors.** The document came out all portrait and looked fine, with no
  word that the request had been lost. The message names the form to use:
  `a pageBreak has no orientation key; use pageBreak.page`, and
  `there is no sections key; use pageBreak.page`. Every other extra key on a break
  stays lenient. **Consumer action:** remove those keys, or for mixed pages use
  `pageBreak.page`, which is not honoured here until a later release (below).

### Added

- **`pageBreak.page` is refused until it can be written** (mixed page orientation,
  stage 1): `pageBreak.page is not implemented in last-word yet; remove page to
  keep one page setup, or write this document as a PDF with fine-print`. It applies
  at any depth, to `validate`, `toBytes` and `write`. `validateAndRepair` keeps the
  key and returns `ok: false`.
- **Reading a file with section breaks now says what it flattened.** `read()` has
  always taken one page setup from such a file, the last section's, silently. It
  now adds `unrepresented: [{where: "/page", kind: "layout-not-preserved", count}]`,
  `count` being the section breaks lost, and `describe()` gains a line for it. Not
  breaking: blocks, `page` and everything else read as before, and the key appears
  only on such a file. `Doc` gains the optional `unrepresented` and the new
  `UnrepresentedNote` type. This is the first use of `unrepresented` in this
  package; PHP also reports what a header or footer could not hold, which this
  reader does not yet.

## [0.13.0] - 2026-11-01

**What you must do: nothing, unless you want first or even bands, the new
header/footer fields or `meta.author`.** With no variant band, no `meta` and
none of the new tokens, every document writes exactly what 0.12.0 wrote, part
for part. Two read-side changes and one write-side change can touch an existing
document; see Changed. Mirrors PHP `particle-academy/last-word` 0.16.0, less the
letterhead option (see Notes). Pre-1.0: a minor release may carry breaking
changes, and this one carries none that need action.

### Added

- **First-page and even-page bands: `page.firstHeader`, `page.firstFooter`,
  `page.evenHeader`, `page.evenFooter`** (MOIC, 2026-11-01), each the same
  shape as `page.header`. `page.header` stays "every page"; with a
  `firstHeader` it is every page but the first, with an `evenHeader` the odd
  pages. A kind with no variant shows its default on those pages too. An empty
  variant (`{"blocks": []}`, or a band with no text) blanks that page when the
  kind has a default band, and asks for nothing otherwise. Written as Word's
  `first` / `even` header references (`w:titlePg`, `w:evenAndOddHeaders` in
  settings), parts numbered by slot: `{kind}1.xml` default (unchanged),
  `{kind}2.xml` first, `{kind}3.xml` even, ids `rId{Kind}N`. `read()` returns
  them from any producer: a first (even) variant only while `w:titlePg`
  (`w:evenAndOddHeaders`) is on, never one naming the default's own part, and
  `{"blocks": []}` for a missing or empty variant part while the default has
  content. Footnotes stay refused in every band. Every header, footer, settings
  and document part is byte-identical to PHP's (pinned by the parity suite).
- **Field tokens in header and footer text**: `{section}`, `{sectionpages}`,
  `{author}`, `{title}`, `{filename}`, `{date}`, `{time}`, and
  `{date:FORMAT}` / `{time:FORMAT}` with a Word date-time picture (one or more
  characters, none of `{`, `}`, `"` or a backslash), beside `{page}` /
  `{pages}`. Each is a live complex field, written by the same code `{page}`
  already used, instruction between single spaces (` DATE \@ "FORMAT" ` for a
  picture). The cached result is deterministic: `1` for page and section
  numbers; `meta.author` and the `title` for AUTHOR and TITLE (empty without
  one); no result run for DATE, TIME and FILENAME (no clock: the same document
  still writes the same bytes). Without a picture, DATE and TIME show in the
  reader's locale. Anything else in braces stays literal, and every token stays
  literal in the body. `read()` returns any producer's field as its token,
  matching the first word in any case, keeping a `\@` picture the grammar can
  hold and dropping every other switch. `Schema.FIELD_TOKEN`,
  `Schema.FIELD_INSTRUCTIONS`, `Schema.splitFieldTokens()` and
  `Schema.fieldTokenOf()` are the grammar.
- **`meta.author`**: `docProps/core.xml` `dc:creator`, written after `dc:title`
  and read back (an empty `dc:creator` reads as no `meta`). The title stays the
  top-level `title`; there is no `meta.title` (validation refuses it and
  `validateAndRepair` moves it to `title`, or drops it when there is one), so
  `dc:title` has one slot.
- `Schema.PAGE_BANDS` / `Schema.PAGE_BAND_SLOTS`; the JSON schema's `meta`,
  the four variants and a `blankBand` definition; types `PageBand`, `DocMeta`,
  `FieldToken`, and `Page.header` ... `Page.evenFooter`.
- Agent guide: the first-page band, the letterhead option and the field tokens
  (the guide's bytes and hash changed; the PHP and Python packages carry the
  same bytes). New sha256:
  `6d70d774cf630c0c40813d70ddd00191cc8a0b57a2cd3c603cae54f64a9501fa`.

### Changed

- **`read()` of a document with `w:titlePg` on, or `w:evenAndOddHeaders` on,
  now returns `firstHeader` / `firstFooter` / `evenHeader` / `evenFooter`.**
  Before, only the default band was read and the first/even ones were lost.
  Consumer action: none to keep working; a document read and written back now
  keeps its different first page. If you compared `page` keys exactly, expect
  the new ones.
- **`read()` of a SECTIONPAGES field now returns `{sectionpages}`** (it was
  `{pages}`). Consumer action: none; in a one-section document both show the
  same number, and writing `{sectionpages}` back writes SECTIONPAGES again.
- **A header or footer whose text already contained one of the new tokens
  literally** (say `{date}`) now writes a live field there. Consumer action:
  only if you meant the braces literally; write `{Date}` or another non-token
  spelling.
- `docProps/core.xml` declaring a DOCTYPE is no longer read for the title (or
  the author), as in PHP.

### Fixed

- A field that is not a token, in a one-line header or footer from another
  producer (a STYLEREF, say), lost its cached result on read; it now keeps it
  as text. A `w:fldSimple` that is not a token keeps its text too.

### Notes

- **Not here, because of what this engine does not have yet:**
  - **`templateFirstPageOnly`** (PHP 0.16.0, the house letterhead on the first
    page only). It moves the header and footer that `templateParts` carries
    from a template's section (PHP 0.13.0, last-word#5); this engine takes a
    template's styles and theme only, so the option has nothing to act on. It is
    not in `WriteOptions`, and passing it changes nothing (pinned by a test).
  - **A `{blocks}` header or footer with content** (PHP 0.14.0, last-word#6) is
    still not written: as a first or even variant it is ignored (the default
    shows on that page), as a `{blocks}` `header` always was here; and the
    tokens in a blocks band's run text are not written either. The empty
    `{"blocks": []}` variant IS written (a blank page). Reading, a band is still
    its first paragraph's text, so a first or even part with none there (an
    image-only letterhead) reads as `{"blocks": []}` while the default has
    content, where PHP returns its blocks.
  - The agent guide is shared bytes and so mentions both; an agent following it
    on this engine gets the one-line forms only.
  - Validation paths keep this package's JSON-Pointer form (`/meta/title`,
    `/page/firstFooter/left`).
- `@particle-academy/fancy-conformance` (devDependency) moves to `^0.41.0`:
  `last-word/docx-constructs` rows 0054-0079 pin the letterhead option, the band
  variants, the field tokens and `meta`, with the new functions `bandParts`,
  `bandFields` and `coreProps` and a row input of `{doc, template?, options?}`
  (the template is a document model, written and passed as the template).
  15 of the 26 pass here; the other 11 are skipped by this package's harness,
  each with its reason printed in the run: 0054-0060 need `templateParts`, and
  0061, 0064, 0065 and 0069 write a `{blocks}` band. A skipped row that starts
  passing fails the build until its skip is removed. Dev only; nothing at
  runtime depends on it.
- LibreOffice 26 renders a three-page document written by this package with its
  first-page header on page one only (no footer there, from an empty
  `firstFooter`), the even header on page two and the default on page three, and
  computes PAGE, NUMPAGES, AUTHOR, TITLE and a pictured DATE on load. It shows
  SECTIONPAGES as its cached `1` rather than computing it.

## [0.12.0] - 2026-11-01

**What you must do: nothing, unless you want footnotes or the header/footer
distances.** No existing document writes or reads differently: a document
without a footnote is byte-identical, and `read()` output is unchanged for every
file that has no footnotes and default header/footer distances. Mirrors PHP
`particle-academy/last-word` 0.15.0.

### Added

- **Footnotes** (MOIC, 2026-11-01). A footnote is a RUN placed where the mark
  goes: `{"text": "", "footnote": {"blocks": [...]}}`, its blocks the body's
  vocabulary less `chart` and `pageBreak`. Word numbers the marks in document
  order; the model carries no number. Allowed in headings, paragraphs, list
  items, table cells and quotes; refused in a header or footer and inside
  another footnote (Word has neither). `validateAndRepair` sets a missing `text`
  to `""`, moves text typed on the mark into a run before it, wraps a string or a
  bare list of blocks, and drops a misplaced footnote with a note.
  - `toBytes` writes `word/footnotes.xml` with the separator (`w:id` -1) and
    continuation separator (0) Word requires, `w:footnotePr` naming them in
    `settings.xml`, a `FootnoteReference`-styled `w:footnoteReference` run, the
    relationship and content type, the `FootnoteText` / `FootnoteReference`
    styles (only when a footnote exists; a template's own definitions win), and
    `word/_rels/footnotes.xml.rels` for a footnote's links and images.
    LibreOffice renders the notes at the foot of the page, under the separator
    rule and above the footer, and its own `.docx` export of the file reads back
    with every footnote. The footnotes part, its relationships and settings are
    byte-identical to PHP's (pinned by the parity suite).
  - `read()` returns the same run for a `.docx` footnote from any producer: any
    ids, Word's separators and continuation notices skipped, the space after a
    footnote's own number stripped, a run holding text and a reference split in
    two. A reference whose footnote is missing reads as nothing. A footnotes part
    declaring a DOCTYPE is not read. `mergeRuns()` never merges or drops a
    footnote run.
  - Agent guide: one idiom and example (the guide's bytes and hash changed; the
    PHP and Python packages carry the same bytes).
- **Header and footer distances: `page.margins.header` / `page.margins.footer`**,
  points from the page edge to the header and to the footer (`w:pgMar` `header` /
  `footer`; 36 by default). Written and read symmetrically.
- **`Schema.pageMargins(doc)`**: all four margins and both distances, defaults
  filled in, for a paged viewer. `Schema.PAGE_MARGIN_DEFAULT` (72) and
  `Schema.PAGE_BAND_DISTANCE_DEFAULT` (36) name the defaults, and
  `Schema.FOOTNOTE_REFUSED_TYPES` the block types a footnote refuses. Types:
  `Footnote`, `PageMargins`, `ResolvedPageMargins`; `Run.footnote`.

### Notes

- **The margin rule is unchanged, and now documented.** `read()` omits any margin
  equal to its default (72pt a side, now also 36pt a distance) and omits `page`
  when nothing differs, so "no bottom margin" in a read document means one inch,
  not none. Emitting every side would have changed the read output of every
  existing document and fixture. **Consumer action for a viewer:** resolve with
  `Schema.pageMargins()` (or the same defaults in your language) instead of
  treating an absent margin as zero.
- **Not covered yet:** the `.doc`, `.odt` and `.rtf` readers still skip footnotes
  (as they always have; this release did not change them). Markdown export does
  not carry footnotes: the mark vanishes there and the footnote's text is not
  exported. (This package has no HTML, plain-text or portable export; in PHP
  those do not carry footnotes either.)
- **Where this engine differs from PHP 0.15.0, because of what it does not have
  yet, not because of footnotes:** it writes no `{blocks}` header or footer (PHP
  0.14.0, last-word#6), so a footnote can never reach one here; validation still
  refuses a footnote in a `page.header.blocks` / `page.footer.blocks` and
  `validateAndRepair` drops it, so an agent is told the same thing by both
  engines. And a template's section (`templateParts`, PHP 0.13.0) is not taken,
  so there is no template distance for the document's to override. Validation
  paths keep this package's JSON-Pointer form (`/blocks/0/runs/0/footnote`).
- `@particle-academy/fancy-conformance` (devDependency) moves to `^0.40.0`:
  `last-word/docx-constructs` rows 0045-0053 pin the footnote and page-geometry
  contract for all three engines, with the new `footnotesPart` extractor. Dev
  only; nothing at runtime depends on it.

## [0.11.0] - 2026-10-27

### Added

- **Word `.dotx` and LibreOffice `.ott` templates.** `Agent.read()` reads them
  exactly as their `.docx` / `.odt` twins and adds `sourceKind: "template"`.
  Document reads are unchanged and carry no `sourceKind` key, so nothing to do
  unless you want to tell the two apart. Mirrors PHP `particle-academy/last-word`.
- **`Agent.convertTemplate(bytes, to?)` / `convertTemplate()`** and a
  `last-word` bin: `npx last-word template:convert <in> <out> [--to=document|template] [--force]`
  turn a template into its document twin and back. Only the declaration is
  rewritten: the main part's content-type value (OOXML), or the `mimetype`
  entry plus the manifest root's `media-type` (ODF 1.3 Part 2 section 3.3
  requires them to agree). Every other zip member is copied as its original
  record, byte for byte; `mimetype` stays first and stored. The bin is a
  separate, Node-only build entry (`dist/cli.js`); the package index stays
  isomorphic.
- `OfficeTemplateRefused` with a constant `reason`, and the `SourceKind` type.

### Changed

- **A macro-enabled template (`.dotm`) is now refused** with
  `OfficeTemplateRefused` reason `macro_enabled`; it used to be read as a
  document with its VBA silently ignored. So is a `.dotx` carrying a
  `vbaProject.bin`. A `.docm` still reads as before but is never converted.
  Re-save a `.dotm` as `.dotx` if you need it read.
- A package that declares a template of another family (a PowerPoint or Excel
  template type, an ODF `presentation-template`, a `text-template` whose body is
  a spreadsheet) is refused with `family_mismatch` instead of being read as
  whatever its parts looked like.
- The ESM build now splits shared code into a chunk (`dist/chunk-*.js`) because
  it has two entries. Import paths are unchanged.

## [0.10.1] - 2026-10-26

### Security

- Harden public `unzipSync()`, DOCX/ODT readers and template reads against ZIP
  bombs, duplicate/unsafe names, CRC/size mismatch, inconsistent metadata and
  truncation. Inflation and Node template file input are bounded before allocation.
  `ArchiveRefused.reason` is typed; templates retain it as `TemplateException.reason`.
  `unzipSync()` accepts `ArchiveLimits`; valid fixtures and projections are
  unchanged. No runtime dependency added.

- Update Vitest to 4.1.12 for security fixes; dev toolchain only, nothing to do.

- **Dev toolchain only — no runtime change, nothing for consumers to do.** The
  lockfile now resolves `vite` 8.3.5 (was 8.2.2), whose bundled
  `launch-editor` fixes GHSA-587h-7wmj-h5pm (HIGH, `fs.existsSync()` check
  bypassable on Windows), GHSA-698v-4r3x-3vcv (`escapeCmdArgs()` omits `%`
  escaping on Windows) and GHSA-r825-w8mm-5pxw (editor CLI flag
  misinterpretation). `vite` is only reached through the test/dev toolchain
  and the published package does not ship our lockfile, so the exposure was
  this repo's own dev server.

## [0.10.0] - 2026-10-20

A minor release. Pre-1.0, breaking changes may land in a minor; this one has none.

### Added

- **A native `chart` block** (last-word#4), the same as `particle-academy/last-word`
  0.10.0. Bar (vertical columns or horizontal bars), line and pie charts are
  written as real Word charts: a `word/charts/chartN.xml` part inline in the
  text, with an embedded workbook so Word's "Edit Data" opens the numbers. The
  block takes an Apache ECharts `option`, the same field dark-slide's chart
  element takes, so one prompt teaches charts in both formats:
  `{ type: "chart", option: { xAxis: { type: "category", data: ["Q1", "Q2"] }, yAxis: { type: "value", name: "USD (k)" }, series: [{ type: "bar", name: "Revenue", data: [120, 135] }] }, numberFormat: "#,##0" }`.
  A category `yAxis` gives horizontal bars; a series `stack` stacks bars;
  `label.show` draws data labels; `itemStyle.color` and `option.color` colour a
  series, a slice or one highlighted point; `title`, `legend` and each axis
  `name` are honoured. Sized by `widthPx` / `heightPx`, or `width` as a
  percentage of the text column, or the full column at 0.6 of its width as
  tall. `numberFormat` is an Excel number format; `alt` the alternative text.
  New exported type `ChartBlock`, and the helpers `chartSpec`, `chartNum`,
  `chartLabel`, `chartParseNum`, `SUPPORTED_CHART_TYPES`, `DEFAULT_PALETTE`,
  `DEFAULT_ASPECT`.
- **The reader reads charts back** into the same block, in a canonical form
  (colours on each series, omitted when they are the default palette's;
  stacking as `stack: "total"`; the legend as `{ show: true }`; a percentage
  width as the `widthPx` / `heightPx` it resolved to). A chart it cannot map is
  skipped, never a failed read.
- **Agents learn it from the package**: `Agent.validate()`,
  `Agent.validateAndRepair()` (the `{chartType, categories, series: [{name, values, color}]}`
  shorthand and `series[].values`), `Agent.jsonSchema()`, `Agent.guide()` (the
  guide's hash moves in all three engines) and `Agent.toMarkdown()` (a chart
  renders as its data table) all know the block.
- Not supported, and a validation error: scatter, area and combination charts.

**Nothing to do**: a document without a chart writes the same bytes as before.
The parity suite holds every chart part, the embedded workbook's included,
byte-identical to the PHP writer.

## [0.9.0] - 2026-10-19

### Added

- **An agent guide ships with the package: `agent-guide/professional-documents.md`, and
  `Agent.guide()` returns it.** What makes a document professional and the schema
  idioms that produce it, distilled from rubric-judged agent builds in the
  Fancy document lab: every rule in it moved a measured score. Give it to a
  model together with the JSON schema; it works with any agent loop. The same
  bytes ship in the PHP, Node and Python packages (a test in each pins the
  hash). **Nothing to do**; nothing else changed.

## [0.8.0] - 2026-10-19

### Added

- **Running headers and footers with live page numbers**: `page.header` and
  `page.footer`, each one line with `left`, `center` and `right` slots (plus
  optional `size` and `color`); `{page}` and `{pages}` become live PAGE and
  NUMPAGES fields. The reader reads them back. **Nothing to do**: a document
  without them is byte-identical. Same as `particle-academy/last-word` 0.8.0 and
  `fancy-last-word` 0.4.0; parity holds (new `bands` parity fixture).

### Fixed

- `package-lock.json` carried `0.6.1` through the 0.7.0 release; it now matches.

## [0.7.0] - 2026-10-07

### Added

- **`{ template }` on `Agent.toBytes()` and `Agent.write()` — render onto a house
  template** (last-word#3), matching PHP `last-word` 0.7.0. The template's
  `word/styles.xml` and `word/theme/theme1.xml` are carried verbatim; definitions
  the template lacks — `CodeBlock`, `InlineCode`, heading levels it omits — come
  from the built-in set.

  **Binds by style name, with nothing to configure**, because the document model
  already uses Word's own style ids. Two Word behaviours shape it, and both fail
  SILENTLY rather than loudly: a `w:pStyle` naming an undefined style renders
  unstyled, so a template without `CodeBlock` would quietly produce unformatted
  code; and a duplicate definition is legal with the LATER one winning, so
  appending a style the template already has would override the house style for
  exactly the subset the two happen to share. Hence: append only what is missing.

  The theme travels with the styles deliberately — a style naming a theme colour
  or font resolves against whatever theme is in the package, so styles without
  their theme give the template's structure in the default's colours.

  **Not taken from the template:** `w:sectPr` (page size, margins, headers,
  footers), `word/numbering.xml` (this document's lists reference numbering ids
  defined here) and `word/settings.xml`. A cover page is not in this release.

  `toBytes()` takes the template as **bytes** — it is universal and a browser has
  no filesystem — and says so rather than failing with a confusing zip error.
  `write()` accepts bytes or a path.

  **Nothing changes for callers who do not pass it.** The built-in look is
  byte-for-byte what it was, which the determinism suite and the PHP parity suite
  both check.

- **`TemplateException`** (exported), thrown when a template is not a readable
  package or has no `word/styles.xml`. It REFUSES rather than falling back,
  because a document that silently comes out in the built-in style is the exact
  failure the option exists to end — and it gives a host a way to validate a
  customer-supplied template at upload rather than at render.

- **`WriteOptions`** is exported as a type.

### Fixed

- **The parity suite's `word/styles.xml` divergence entry named one cause and
  there are three.** Found while reading both engines' style sets side by side for
  the template work. It said only `w:eastAsia`; it now also records that
  **`Heading1` is 40 half-points here and 36 in PHP** (user-visible — the same
  document gets a different top heading size from each engine) and that **PHP
  defines `Title` and `ListParagraph` where this port defines neither**.

  Behaviour is unchanged: reconciling either changes rendered output for every
  existing consumer, which is the pair owner's call. But a divergence ledger is the
  one place anyone looks before trusting the pair, and an entry that understates is
  the thing that file exists to prevent. It matters for templates specifically: a
  house template's "Title" and "List Paragraph" styles bind in PHP and have
  nothing to bind to here.

- **`CHANGELOG.md` is now in the published tarball.** `files` did not whitelist it, so npm never shipped it — and this package puts breaking changes in MINOR releases and tells you in the README to read the entry before taking one. The instruction existed for the author, who has the file, and not for the consumer, who is the only one being instructed. Nothing for you to do; the file simply arrives from this release on.

### Security

- `source-map-js` is pinned forward to `^1.2.2` via `overrides`. Versions up to
  1.2.1 allow an event-loop denial of service through indexed source-map section
  offsets, and it arrives here transitively through the build toolchain.
  **Nothing for a consumer to do, and no runtime change**: an npm package does
  not ship a lockfile, so this governs builds OF this repo, not anything
  installed FROM it. Recorded rather than left silent because the override it
  sits beside — `shell-quote` `^1.9.0`, added for an earlier advisory — was
  carried with no note of why, and had drifted back inside the vulnerable range
  before anyone looked.

## 0.6.1 — 2026-09-14

### Fixed

Mirrors `particle-academy/last-word` 0.6.3, whose fixes this port's 0.6.0
reported. Each has a test that fails against 0.6.0, and the PHP parity suite
runs against 0.6.3.

- **`diff()` emits every `doc.set` `key` as a string.** 0.6.0 matched PHP 0.6.2,
  which stored a top-level key `"5"` as the int 5 and emitted `key: 5`; the
  reducer refuses a non-string key, so the replay check failed and the whole
  diff became one `doc.replace`. It is now a `doc.set` with `key: "5"`, as PHP
  0.6.3 emits.
- **An op whose path names a non-empty list by a key is skipped.** An insert at
  `/blocks/blocks` turned the top-level block list into an object holding the
  old blocks under `"0"`, `"1"`, … A list is reached by position only. An empty
  list still takes a name, as in PHP, which cannot tell `[]` from `{}`.
- **`opSchema()` requires a non-empty `doc.set` `key`** (`minLength: 1`), as the
  reducer does. The schema is still byte-identical to PHP's.

  **What you must do:** nothing. A stored op list replays as before unless it
  held one of the paths above, which no `diff()` emits; and a history that fell
  back to `doc.replace` for a numeric key still replays correctly.

## 0.6.0 — 2026-09-14

### Added

- **`Agent.diff()`, `Agent.reduce()`, `Agent.opSchema()` and `Agent.equivalent()`:
  a document's versions stored as ops** (last-word#2). Ported from
  `particle-academy/last-word` 0.6.2, which is the reference (its 0.6.0 design
  with the 0.6.1 and 0.6.2 fixes): the same algorithm, so the same two documents
  give the same ops in the same order in both runtimes, and an op history
  written by one replays in the other. A version history cannot keep a .docx
  per edit, hashing the bytes cannot keep a one-word edit small (it is a zip),
  and diffing `toMarkdown()` output would lose run formatting, tables and page
  breaks on restore. The diff is over Last Word's own model.
  - `reduce(a, diff(a, b))` equals `b`, key order aside. The ops are verified
    by replaying them; ops that do not reproduce `b` become one `doc.replace`.
  - Every list is aligned by content: the top-level blocks, a quote's blocks, a
    list's items and their children, a table's rows, a row's cells and a cell's
    blocks. Rewording one paragraph is one `blocks.replace` at its own path, even
    inside a table cell; moving one is one `blocks.move`. A container whose own
    properties changed is replaced whole.
  - Documents that write the same file diff to `[]`, so a save without a change
    records nothing, even where the reader normalises (merged runs, a header
    row's bold, a dropped empty paragraph).
  - Blocks have no ids, so ops address a list by JSON Pointer and an item by
    index: `blocks.*`, `items.*`, `rows.*` and `cells.*`, each with
    `insert`/`remove`/`move`/`replace`, plus `doc.set` and `doc.replace`.
  - `reduce()` skips an op whose position is not an integer or a digit string,
    or whose `op`, `path` or `doc.set` `key` is not a string, rather than reading
    junk as position 0 (PHP 0.6.2).
  - The equality `diff()` runs on throws a `TypeError` for a value JSON cannot
    hold — a non-finite number, a string with a lone surrogate, a function,
    symbol or bigint, or more than 4096 nested arrays and objects — rather than
    calling two different ones the same (PHP 0.6.1 throws `JsonException`).

  **What you must do:** nothing. This only adds methods.

- **`DocOp`**, a discriminated union on `op` (with a type per op), plus
  **`DocDiff`**, **`DocReducer`** and **`DocOpSchema`**, exported beside the
  other building blocks.

`tests/doc-ops-parity.test.ts` runs the PHP package's `Agent::diff` and
`Agent::reduce` on every case and requires the same ops, field for field and in
order, and the same replayed document: each edit PHP's own suite pins, both
ways; seeded random edits at every depth; one entry moved in each kind of list;
raw alignments, where ties decide the hunks; and reducer edge cases no diff
emits. The op schema is compared byte for byte. Two differences cannot be
removed, because JS values do not carry the distinction: PHP calls the JSON
number `1.0` different from `1` (and skips `2.0` as a position), where this port
sees one number; and PHP compares a map keyed 0..10 or more out of order as a
map, where a JS object is always in key order. No valid document hits either.

## 0.5.0 — 2026-09-13

### Added

- **`Agent.read()` reads legacy Word `.doc` (Word 97-2003), `.odt` and `.rtf`,
  not just `.docx`** (last-word#1), matching the PHP engine. The format is
  decided from the bytes, never a file name, and all four return the same
  document shape. The compound-file (MS-CFB) and Word binary (MS-DOC) readers
  are this package's own code; there is still no dependency.

  - `.doc`: paragraph text from every piece (8-bit and UTF-16), headings by
    built-in style id, direct bold / italic / underline / strike, `HYPERLINK`
    fields (other fields keep their result), nested bulleted and numbered
    lists, tables with header rows, page breaks. Not read: style-inherited
    formatting, fonts / sizes / colours, images, text boxes, headers / footers
    / footnotes / comments, merged cells, the title.
  - `.odt`: headings, paragraphs, bold / italic / underline / strike from
    automatic styles, links, nested lists, tables with header rows and merged
    cells, `text:s` / `text:tab` / `text:line-break`, page breaks, the title.
  - `.rtf`: a group-scoped tokenizer; headings by style name or outline level,
    direct formatting with style formatting subtracted, links, lists from the
    list table, tables (header rows where `\trhdr` marks them), `\uN` with
    `\ucN` skipping and surrogate pairs, `\'hh` in the `\ansicpg` code page
    (874 and 1250-1258 decoded; 932/936/949/950 double-byte characters become
    one U+FFFD each).

  One document written by last-word and converted by LibreOffice reads back
  from `.doc` and `.odt` IDENTICAL to the `.docx`, and from `.rtf` identical
  except the header-row flag that file does not carry.
  `legacy-formats.test.ts` asserts it against `report.read.json`, the same
  committed answer the PHP and Python suites assert, compared as JSON text.

- **`UnsupportedFormatException`**, with a `format` naming what the bytes are:
  `doc` (Word 6/95 or encrypted), `xls` / `ppt` / `msg` / `cfb` (another
  compound file), `xlsx` / `pptx` / `ods` / `odp`, or `unknown`. A damaged
  file in a supported format throws a plain `Error`, because "this file is
  broken" and "save it as .docx" send a person to do different things.

- `DocReader`, `OdtReader`, `RtfReader`, `Format` and `detectFormat` are
  exported beside `DocxReader`.

### Changed

- **`Agent.read()` of bytes that are not a docx throws
  `UnsupportedFormatException`** where it used to fail inside the zip reader
  with whatever error that produced. It extends `Error`, so a `catch` still
  catches it; do nothing unless you matched the old message.

### Fixed

- **A truncated DEFLATE stream is an error, not garbage.** Inflating read past
  the end of its input as zero bits and returned whatever those decoded to, so
  a cut-off `.docx` part could come back as nonsense instead of failing.

### Security

- **Legacy readers treat an upload as hostile.** Compound-file offsets are
  bounds-checked; sector chains, the DIFAT chain and the directory tree are
  followed at most once per node; a stream over 256 MB, or an allocation table
  naming more sectors than the file holds, is refused; the Word piece table
  must run forwards; an ODT part carrying a DOCTYPE is refused; only the three
  ODT parts read are inflated, each refused past 64 MB declared or actual (a
  zip bomb stops at the cap); ODT element nesting past 257 is refused, the
  limit libxml puts on the PHP engine; repeated rows and columns are capped at 1,000
  per repeat and 100,000 cells in total; RTF nesting is capped at 10,000 and
  `\bin` data is skipped by its length. Each guard has a test on a hand-built
  file (`tests/support/legacy-files.ts`).

## 0.4.0 — 2026-09-10

### Added

- **A premium-document composition suite.** `PremiumDocumentTest` /
  `premium-document.test.ts` writes one document using every formatting feature
  at once — all eight run properties in a single paragraph, styled headings, a
  repeating table header, resolved list numbering, A4 landscape geometry, a
  document default font — and asserts the unzipped OOXML rather than that a file
  appeared.

  The suites beside it prove each feature works ON ITS OWN. That is a different
  question from whether they compose, and a dropped feature is invisible: Word
  shows no error and the document is merely plain. Nobody files a bug against a
  report that looks boring; they conclude the library is boring.

  It found no defects here, which is the result worth recording. It includes a
  control that fails if the assertions could pass on an unformatted document,
  and it pins two decisions that read like gaps: `highlight` renders as `<w:shd>`
  rather than `<w:highlight>` (which takes sixteen named colours and could not
  carry a `#RRGGBB` schema), and `page.margins` are in POINTS.

- **A rich-layout surface, so a business one-pager is expressible.** The model
  was far narrower than the XML this engine already emitted: font size, font
  family, small caps, letter spacing, per-cell shading, borders, padding,
  vertical alignment and both merge directions were produced from hardcoded
  blocks or from `styles.xml` and were **unreachable from the model**. An agent
  could emit `size`, `colSpan` or `shading`, the validator returned no errors,
  and every one of them was silently dropped.

  | where | new keys |
  |---|---|
  | run | `size` (points, half-points exact) · `font` · `smallCaps` · `letterSpacing` (points, may be negative) |
  | paragraph, **heading** and list item | `spaceBefore` · `spaceAfter` · `lineHeight` · `indentLeft` · `indentRight` · `keepNext` · `shading` · `borders` · `align` (on headings too) |
  | table | `widths` (relative column weights) · `width` (% of the text column) · `align` · `borders` (incl. `insideH` / `insideV`) · `cellPadding` |
  | cell | `shading` · `borders` · `padding` · `valign` · `colSpan` · `rowSpan` |
  | document | `page` (`size`, `orientation`, `margins`) · `defaultFont` · `defaultSize` |

  Every key is validated, every key round-trips through the reader, and every
  key appears in `jsonSchema()` so an agent registering the tool is told it
  exists.

- **A heading is now a paragraph.** It takes the same properties, so a section
  label that needs spacing or alignment no longer has to be a bold paragraph
  impersonating a heading — and therefore appearing in no navigation pane and
  no table of contents.

- **Both merge directions**, written HTML-style: a `rowSpan` cell appears ONCE
  and the rows it covers list only their own remaining cells. The writer
  synthesises the `w:vMerge` continuations OOXML requires and the reader folds
  them back, so the model that comes out is the model that went in.

- **The table grid is computed from the section.** All three engines carried
  `9360` twips as a literal, so a document that narrowed its margins got a
  table that no longer matched its own page — too narrow, and silently so.

- **`last-word/docx-constructs` in `fancy-conformance`** — 44 shared rows
  pinning which construct emits which XML, in which order, and what the reader
  gives back. The rows are not transcribed into this repo: all three engines
  assert the same file, so a mapping that drifts in one fails there rather than
  quietly becoming that engine's behaviour.

### Fixed
- **`version()` reports the version this package actually ships as.** It
  returned `0.2.0` from a 0.4.0 release. The constant had drifted because
  nothing compared it to the packaging metadata — the same shape as every other
  two-copies-of-one-number failure in this estate.

  `VersionIsSingleSourcedTest` / `version.test.ts` now pins it, so the class is
  closed rather than the instance fixed. `dark-slide-py` already had that
  assertion and was the only engine in the family to catch itself.

- **Adjacent tables no longer merge into one in Word.** OOXML merges two
  `<w:tbl>` elements that touch, imposing the first table's column grid on the
  second. A stat band followed by a callout became a single two-row table.
- **A run's properties can no longer be lost to run-merging.** Adjacent runs
  are merged when their formatting matches, and the comparison listed only the
  properties that existed when it was written — so two differently-sized runs
  merged into one and took the first one's size.

- **The `LastWordTable` style is no longer emitted.** Nothing references it
  now that table properties are inline. If you were overriding it in a template,
  override the table's `borders` and `cellPadding` instead.

### Changed

- **Table properties are now written inline, not taken from a named style.**
  A named table style cannot vary per table instance, so per-table borders
  forced this. Also reconciled with it: header cells are one grey in all three
  engines, and header bold is one mechanism.

- **Document defaults name an East Asian font.** Without it Word picks its own
  face for CJK runs, which is exactly the text a mixed-script document
  contains.

  **What you must do: nothing.** No existing key changed meaning, nothing was
  removed and nothing was renamed. A document written before this release
  produces the same page. The visible differences are confined to tables, are
  small, and are listed above so a pixel comparison against an old build is not
  a surprise.

### Notes

- **A `header: true` row is not a round-trip fixpoint, and now says so.** The
  writer bolds the row's runs and the reader honestly reports the bold it
  finds, so the model that comes out is not the model that went in. The
  alternatives were to stop bolding header rows (changing every existing
  consumer's output) or to have the reader strip bold from header rows
  (discarding bold an author really asked for). Pinned as case `0042` rather
  than left as a surprise.

- **`fancy-conformance` is a dev dependency only.** The shared table is on the
  registry at `0.20.0` and this package requires `^0.20.0`, so nothing here is
  gated on it. (An earlier draft of this entry said the release was BLOCKED on
  `fancy-conformance` 0.7.0 reaching a registry. That was true when it was
  written and stopped being true thirteen minors ago — the note outlived the
  condition, which is the failure mode of writing a blocker down and not dating
  it.) Nothing about the runtime surface depends on it; only the test that
  asserts the shared rows.

- **What DOCX cannot do, so nobody chases it:** table corners are always
  square (there is no border radius in WordprocessingML), a background cannot
  bleed past the page margin without an anchored drawing, and naming a font is
  not shipping one — a reader without it substitutes. None of the three is
  worked around here; a layout that needs them needs a different format.

### Added

- **Cross-engine WRITER parity against the PHP `last-word`** — the guarantee
  this pair was missing. `cross-read.test.ts` already proved the Node *reader*
  restores a frozen docx PHP wrote; nothing compared the two *writers*. Both
  siblings in this family (`holy-sheet`, `dark-slide`) diff PHP output against
  Node's; this one did not, so the engines could drift apart on anything the
  frozen fixture happened not to contain.

  Five documents — minimal, every inline mark, structure (lists / table /
  quote), non-ASCII (CJK, emoji, combining marks), and empty-vs-zero values —
  written by both engines and diffed part by part. Containers are never
  byte-compared: PHP writes DEFLATE with real mtimes, this port writes STORE
  with a fixed 1980 date, so the files can never match and it would be wrong to
  try.

  **PHP is REQUIRED in CI**, and the suite throws rather than skipping when it
  is absent. A skip is a green build with zero parity coverage, which is how the
  other two suites in this family reported success over nothing for months.

### Notes

- **The pair is NOT at parity, and the first run of the new suite proved it.**
  Four parts differ, and they drift in BOTH directions — so this is not "the
  port is behind":

  | part | difference |
  |---|---|
  | `word/document.xml` | hyperlinks: port emits `w:history="1"`, PHP does not · lists: PHP emits `<w:pStyle w:val="ListParagraph"/>`, port does not · tables: port references `<w:tblStyle w:val="LastWordTable"/>`, PHP inlines `<w:tblBorders>` |
  | `word/styles.xml` | port emits `w:eastAsia="Calibri"` |
  | `word/numbering.xml` | port emits `<w:multiLevelType w:val="hybridMultilevel"/>` |
  | `[Content_Types].xml` | PHP declares png/jpeg defaults unconditionally |

  **The table difference is user-visible**: borders from a named style versus
  borders written into the table properties. A table written by one backend is
  not the same object as one written by the other.

  Recorded in `KNOWN_DIVERGENT_PARTS` rather than fixed, because reconciling
  them changes rendered output for every existing consumer, and in several cases
  the port is arguably the more correct side — so "make the port match PHP", the
  obvious move given PHP is the reference, would remove the better behaviour.
  That is the pair owner's decision, not a side effect of writing the suite that
  found it.

  The list ratchets both ways: a new divergent part fails, and an entry that
  stops being true fails too. `word/document.xml` for the *minimal* document is
  asserted identical unconditionally — whatever else drifts, the engines must
  agree on a single plain paragraph.

## 0.3.0 — 2026-08-07

### Changed

- **BREAKING — Node 18 is no longer supported.** `engines.node` moves from `>=18` to `>=22`.

  **What you must do:** on Node 22 or newer, nothing. Note npm only *warns* on an `engines` mismatch while **pnpm fails the install**, so this surfaces differently depending on your package manager. Node 18 is end-of-life and 20 is maintenance-only.

### Why

These are the kit 0.5 platform floors, applied across every package at once so a consumer never has to resolve a mix. **No API changed, nothing was removed, nothing was renamed** — only what the package requires.

## 0.2.0

Cross-language metadata parity with the PHP mirror
(particle-academy/last-word) — last-word-js#1.

- The two metadata slots that didn't cross languages now do, both
  directions: **title** (docProps/core.xml `dc:title`) and **code block
  `language`** (`lastword:code:{lang}` w:sdt tag — canonical on both
  sides now).
- Reader: back-compat fallback for the PHP ≤0.1.x legacy slot — an
  invisible `LastWordCode_{lang}` bookmark on the first code paragraph.
- New frozen cross-read vector: `test/fixtures/php-canonical.docx`
  (written by the PHP engine) + its JSON, asserted semantically
  deep-equal on read.

## 0.1.0

Initial release — the docx sibling of holy-sheet (xlsx) and dark-slide (pptx).

- JSON document model: heading / paragraph / list (nested) / table / code /
  quote / image / pageBreak / hr blocks with styled runs (bold, italic,
  underline, strike, inline code, link, color, highlight).
- `Agent` façade: `validate`, `validateAndRepair`, `toBytes`, `write`,
  `read`/`fromBytes`, `toMarkdown`, `fromMarkdown`, `describe`, `jsonSchema`,
  `version` — mirrors the PHP `particle-academy/last-word` surface.
- DOCX writer: deterministic OOXML output (styles, numbering, hyperlink +
  image rels, media parts, EMU extents with PNG IHDR / JPEG SOF sniffing).
- DOCX reader: round-trips its own output and tolerates Word-authored files
  (outlineLvl headings, named highlights, unknown numIds, unknown elements
  degrade to paragraphs).
- Markdown bridges: hand-rolled GFM emitter + parser (no external markdown
  dependency) for the react-fancy Editor round-trip.
