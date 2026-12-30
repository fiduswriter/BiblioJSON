
## Extracting Citations from ODT and DOCX Files

Word processor documents that use citation managers embed bibliographic data as structured fields or reference marks directly in the document XML — or, for some older managers, store only local-library identifiers plus rendered text. This document describes the formats used by citation managers and what BiblioJSON's `DocxCitationsParser` and `OdtCitationsParser` extract from them.

> **What BiblioJSON does and does not return**
> - `DocxCitationsParser` / `OdtCitationsParser` return a `BibDB` (`entries`), `errors`, `warnings`, and (for static methods with `retrieveMetadata=true`) citation-level `metadata` (entry keys, prefixes, suffixes, locators, author flags). They do **not** return the rendered field display text.
> - `fieldBibliography()` and `sdtBibliography()` are **detection helpers only**. They do not parse rendered bibliography paragraphs into `BibDB` entries and do not extract full bibliographic metadata from rendered reference lists.
> - When a field embeds complete records (standard Zotero, Mendeley, EndNote traveling-library XML, Citavi `Reference` objects, `REFMGR.CITE`, Bibus `BibusRef`), BiblioJSON can create full entries without access to the original manager library. When a field contains only pointers to a local library or abbreviated shorthand (Zotero local-URI-only fields, legacy binary `REFMAN`, RefWorks `RW.CITE`, Bookends `BEC`), full metadata is not available from that field alone. Consumers should therefore preserve the rendered field display and/or rendered bibliography text when keeping document fidelity matters.

This document covers two aspects of citation data:
1. **Bibliographic data**: The full metadata for each reference (author, title, year, etc.)
2. **Citation item metadata**: Per-citation modifiers such as page numbers (locators), prefixes, suffixes, and author suppression flags

**Observe:** This is work in progress and we do not have access to many of these formats, so it is based on what users are saying about these formats in forums. Some of it may therefore be wrong.

We hope that this document will also be useful to other projects with similar goals. Please help to improve it by submitting corrections or adding missing information.

### Background: DOCX field codes

DOCX files are ZIP archives. Citations are stored inside `word/document.xml` using Word field codes. A field consists of:
- `<w:fldChar w:fldCharType="begin"/>` — opens the field
- One or more `<w:instrText>` elements holding the field instruction
- `<w:fldChar w:fldCharType="separate"/>` — separates instruction from rendered text
- `<w:t>` elements containing the rendered display text
- `<w:fldChar w:fldCharType="end"/>` — closes the field

**Important for parsers:** To reconstruct the full field instruction, all `<w:instrText>` elements between the `begin` and `separate` markers must be concatenated — regardless of run boundaries or intervening `<w:rPr>` formatting. Word splits field instruction text into multiple runs whenever the character formatting changes. For example, a special character like `∼` (rendered in Cambria Math font) in a title embedded in an `ADDIN EN.CITE` payload will cause the `instrText` to be split across three runs:

```xml
<w:r><w:instrText>...&lt;title&gt;Article title (</w:instrText></w:r>
<w:r><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr><w:instrText>∼</w:instrText></w:r>
<w:r><w:instrText>660 BC)&lt;/title&gt;...</w:instrText></w:r>
```

A parser must collect all `<w:instrText>` content within a field (from `begin` to `separate`) before attempting to parse it.

### Practical DOCX parsing pitfalls (observed in real submission files)

- **XML entities and inline payloads**: `parseDocxCitations(documentXml)` receives the raw `word/document.xml` string, so inline XML in `<w:instrText>` is still entity-escaped (`&lt;EndNote&gt;`, `&lt;Refman&gt;`, `&lt;Id&gt;`). BiblioJSON's inline EndNote, Reference Manager, and Bibus extractors unescape entities before extracting tags. `fieldCitation(instrText, ...)` accepts concatenated `instrText` (typically DOM `textContent`, already unescaped once, or raw text); its inline extractors also apply one unescape pass defensively.
- **`separate` is not guaranteed**: Standard fields usually have `begin` → `instrText` → `separate` → display runs → `end`, but some fields omit `separate` and cached display (notably some RefWorks `RW.CITE` fields). `DocxCitationsParser.parse()` calls `fieldCitation` on completed field frames even when no `separate` was seen. Consumers with their own field state machine should not accidentally discard top-level citation fields just because they have no `separate`.
- **Nested fields and `.DATA` carriers**: EndNote fields often wrap an inner `ADDIN EN.CITE.DATA` field inside an outer `ADDIN EN.CITE` field (Reference Manager documents can contain analogous `.DATA` companions). The inner field is a carrier of `fldData`, not a second visible citation; BiblioJSON's instance parser skips `.DATA` frames when building `entries`. Legacy binary `ADDIN REFMAN` fields can themselves be nested inside `QUOTE` fields.
- **`w:fldData` placement and encodings**: `w:fldData` may be a child of `<w:fldChar w:fldCharType="begin">` (sometimes both an outer and nested `begin` carry identical copies) or appear in its own run. BiblioJSON's instance parser recognizes both nested and sibling-run forms and passes base64 `fldData` to `fieldCitation`. For EndNote and Reference Manager, decoded payloads can be UTF-8 XML, XML padded with trailing NUL bytes, byte-swapped/UTF-16 byte sequences, or UTF-16LE/BE XML; `decodeFieldDataXmlStatic` handles these. By contrast, Bibus `BibusRef` fields have a tiny `w:fldData` whose decoded content is just the UTF-16LE marker `"bibusMeCitation"` — the actual metadata is in `instrText`.
- **Field markers cross runs, paragraphs, and tracked-change wrappers**: `instrText` can be split across dozens of runs; `begin`, `instrText`, `separate`, and `end` can be split across `<w:ins>`/`<w:del>` wrappers and direct runs, across multiple paragraphs, or one wrapper can contain the `end` of one field and the `begin` of the next. Maintain one field stack in document order across inline wrappers (rather than resetting the stack on every `<w:ins>` or `<w:p>`), and route text/display to the field currently active at the time it is emitted. `DocxCitationsParser.parse()` tokenizes `fldChar`/`instrText`/`fldData` events in XML document order without resetting at wrapper boundaries.
- **Do not confuse bibliography or wrapper fields with citations**: `ZOTERO_BIBL`, `ADDIN EN.REFLIST`, `ADDIN REFMGR.REFLIST`, `ADDIN Mendeley Bibliography`, `ADDIN BibusBiblio`, `ADDIN RW.BIB`, Word's `BIBLIOGRAPHY` field, and Bookends' `ADDIN BB` bibliography wrappers are not in-text citation fields. Generic prefixes such as `ADDIN ` or the substring `BIBLIOGRAPHY`/`EN.REF` alone are not sufficient to classify a citation.

#### DOCX format strings returned by BiblioJSON static helpers

`DocxCitationsParser.fieldCitation()` returns these `format` values when `isCitation` is `true`:

| `format` | Field instruction prefix | Payload source | Metadata completeness |
|----------|--------------------------|----------------|-----------------------|
| `zotero` | `ADDIN ZOTERO_ITEM` (normally followed by `CSL_CITATION`) | Inline JSON in `instrText` | Full `itemData` when present; older local-URI-only fields have no `itemData` and yield no entries |
| `mendeley_legacy` | `ADDIN CSL_CITATION` or `CSL_CITATION` | Inline JSON in `instrText` | Full `itemData` when present |
| `endnote` | `ADDIN EN.CITE` (including `EN.CITE.DATA` if passed directly to the static method) | Inline XML or `fldData` (`<record>` or `<MDL>`) | Full traveling-library fields (some very old/sparse records omit fields such as author) |
| `citavi` | `ADDIN CitaviPlaceholder` | Base64 JSON in `instrText` (or `sdtCitation` for modern SDTs) | Full entries when embedded `Reference` objects exist |
| `word_native` | `CITATION ` | Key in `instrText`; metadata in `customXml/item1.xml` via `options.sourcesXml` | Full source metadata if `sourcesXml` is supplied and contains the key |
| `refmgr` | `ADDIN REFMGR.CITE` | `<Refman>` XML in `fldData` or inline | Bibliographic fields from `<MDL>`; citation-level prefix/locator/suffix not currently extracted |
| `bibus` | `ADDIN BibusRef` | Inline flat XML tags after prefix | Bibliographic fields from tags; `CitationRanges` not mapped to locator |
| `refworks` | `ADDIN RW.CITE` | `{{id Author Year; …}}` in `instrText` | **Partial**: IDs, author, and year (plus optional trailing page locator); no titles/journals in field |
| `bec` | `ADDIN BEC{` (Bookends) | Shorthand string in `instrText` | **Partial**: author/year/journal/volume/page shorthand (plus `%` / label variants and `\…\` locators); no titles |

`DocxCitationsParser.sdtCitation()` handles two SDT `w:tag` prefixes:

- `MENDELEY_CITATION_v3_` → `format: "mendeley_v3"`, base64 CSL-JSON after the prefix.
- `CitaviPlaceholder#` → `format: "citavi"`, base64 JSON taken from `ADDIN CitaviPlaceholder...` inside `w:sdtContent`. It requires embedded `Reference` objects; UUID-only Citavi payloads produce a warning and no entries.

`DocxCitationsParser.sdtBibliography()` currently recognizes only `w:tag` values starting with `MENDELEY_BIBLIOGRAPHY_v3_` (`format: "mendeley_v3"`). Other bibliography SDTs (e.g. an unversioned `MENDELEY_BIBLIOGRAPHY` tag or Citavi bibliography SDTs) return `isBibliography: false` from this helper, so consumers that want to preserve rendered bibliography text should also keep rendered SDT/field content rather than treating an unrecognized SDT as disposable metadata.

`DocxCitationsParser.fieldBibliography()` returns `isBibliography: true` for these instruction prefixes:

| Prefix | Returned `format` |
|--------|-------------------|
| `ADDIN ZOTERO_BIBL` | `zotero` |
| `ADDIN EN.REFLIST`, `ADDIN REFMGR.REFLIST` | `endnote` (shared branch) |
| `ADDIN BibusBiblio` | `bibus` |
| `ADDIN RW.BIB` | `refworks` |
| `ADDIN Mendeley Bibliography` | `mendeley_legacy` |
| `BIBLIOGRAPHY` | `word_native` |

---

### Background: ODT reference marks

ODT files are also ZIP archives. The document content is in `content.xml`. Citations are stored as named **reference marks** spanning a range:

```xml
<text:reference-mark-start text:name="..."/>
displayed citation text
<text:reference-mark-end text:name="..."/>
```

The `text:name` attribute carries the citation metadata. Both the start and end tags must use the exact same name. Note that ODT reference marks are not preserved when converting an ODT to DOCX through LibreOffice.

---

### Native bibliography support

Both DOCX and ODT have built-in bibliography features that do not require any citation manager plugin. JabRef's Word integration uses the DOCX native format. These formats may also appear in documents that were never touched by a citation manager.

**Citation item metadata**: Word's native `CITATION` field has limited support for citation-specific metadata. The field instruction may include switches:
- **`\l`**: Locale identifier (e.g., `\l 1033` for en-US)
- **`\s`**: Suppress author names (exact usage unknown)
- **`\y`**: Suppress year (exact usage unknown)
- **`\n`**: Suppress title (exact usage unknown)

Locators (page numbers), prefixes, and suffixes are **not supported** in Word's native citation system. These must be added manually to the document text outside the citation field.

Research is needed to confirm the exact behavior of the `\s`, `\y`, and `\n` switches and whether other switches exist for citation customization.

#### DOCX native bibliography

Word's built-in bibliography uses the `CITATION` field for inline citations:

```xml
<w:instrText xml:space="preserve"> CITATION Smith2020 \l 1033 </w:instrText>
```

The citation key (`Smith2020`) corresponds to the `<b:Tag>` in the source data. The `\l 1033` switch specifies the locale (1033 = en-US).

The bibliography list uses a `BIBLIOGRAPHY` field:

```xml
<w:instrText xml:space="preserve"> BIBLIOGRAPHY </w:instrText>
```

All source data is stored in `customXml/item1.xml` inside the DOCX ZIP, using the MS Office Bibliography XML schema (namespace `http://schemas.microsoft.com/office/word/2004/10/bibliography`):

```xml
<b:Sources xmlns:b="http://schemas.microsoft.com/office/word/2004/10/bibliography">
  <b:Source>
    <b:Tag>Smith2020</b:Tag>
    <b:SourceType>Book</b:SourceType>
    <b:Author>
      <b:Author>
        <b:NameList>
          <b:Person><b:Last>Smith</b:Last><b:First>John</b:First></b:Person>
        </b:NameList>
      </b:Author>
    </b:Author>
    <b:Title>Introduction to Testing</b:Title>
    <b:Year>2020</b:Year>
    <b:City>New York</b:City>
    <b:Publisher>Test Press</b:Publisher>
  </b:Source>
</b:Sources>
```

#### ODT native bibliography

LibreOffice Writer's built-in bibliography uses `<text:bibliography-mark>` for inline citations. Unlike citation manager reference marks, all bibliographic data is stored directly as attributes on the element — the ODT is fully self-contained with no external data file.

**Citation item metadata**: LibreOffice's native bibliography system does **not support** locators (page numbers), prefixes, suffixes, or author suppression at the citation level. The `<text:bibliography-mark>` element only stores bibliographic metadata. Any page numbers or other citation-specific text must be added manually to the surrounding document text.

```xml
<text:bibliography-mark
    text:bibliography-type="article"
    text:identifier="Jones2019"
    text:author="Jones, Alice"
    text:title="Research Methods"
    text:journal="Science Journal"
    text:year="2019"
    text:volume="12"
    text:number="3"
    text:pages="45-67">Jones2019</text:bibliography-mark>
```

The element's text content is the displayed citation label. The `text:bibliography-type` attribute is required; all others are optional. Supported types (from the ODF 1.2 spec): `article`, `book`, `booklet`, `conference`, `inbook`, `incollection`, `inproceedings`, `journal`, `manual`, `mastersthesis`, `misc`, `phdthesis`, `proceedings`, `techreport`, `unpublished`, `www`, `email`, `custom1`–`custom5`.

The bibliography section uses a `<text:bibliography>` element containing a `<text:bibliography-source>` (formatting templates) and a `<text:index-body>` (rendered output):

```xml
<text:bibliography text:name="Bibliography1">
  <text:bibliography-source>
    <text:bibliography-entry-template
        text:bibliography-type="article"
        text:style-name="Bibliography 1">
      <text:index-entry-bibliography text:bibliography-data-field="author"/>
      <text:index-entry-span>: </text:index-entry-span>
      <text:index-entry-bibliography text:bibliography-data-field="title"/>
      <text:index-entry-span>. </text:index-entry-span>
      <text:index-entry-bibliography text:bibliography-data-field="journal"/>
      <text:index-entry-span>, </text:index-entry-span>
      <text:index-entry-bibliography text:bibliography-data-field="year"/>
    </text:bibliography-entry-template>
  </text:bibliography-source>
  <text:index-body>
    <text:index-title>
      <text:p text:style-name="Bibliography Heading">Bibliography</text:p>
    </text:index-title>
    <text:p text:style-name="Bibliography 1">Jones, Alice: Research Methods. Science Journal, 2019</text:p>
  </text:index-body>
</text:bibliography>
```

The `text:index-body` is regenerated by LibreOffice when the bibliography is updated; the source of truth is the attributes on each `text:bibliography-mark` element in the document body.

---

### Zotero

Zotero uses CSL-JSON format for storing citation data. Each citation contains a `citationItems` array where each item can include the following **citation-specific metadata** in addition to the bibliographic `itemData`:

- **`locator`**: Page number or other pinpoint location (e.g., `"123"`, `"45-67"`)
- **`label`**: Type of locator (e.g., `"page"`, `"chapter"`, `"section"`, `"figure"`). Valid labels are defined in the CSL specification (see Appendix II - Locators).
- **`prefix`**: Text to appear before the citation (e.g., `"see "`, `"cf. "`)
- **`suffix`**: Text to appear after the citation (e.g., `" (arguing that X is Y)"`)
- **`suppress-author`**: Boolean; if `true`, author names are omitted from the citation output
- **`author-only`**: Boolean; if `true`, only the author name is rendered (used in some demanding styles)

These fields are part of the CSL cite-item specification and appear alongside `id` and `itemData` in each object within the `citationItems` array.

**Example with citation metadata:**

```json
{
  "citationID": "abc123",
  "properties": {"noteIndex": 0},
  "citationItems": [{
    "id": "ITEM-1",
    "locator": "123",
    "label": "page",
    "prefix": "See ",
    "suffix": " for more details",
    "suppress-author": false,
    "itemData": {
      "id": "ITEM-1",
      "type": "book",
      "title": "Example Book",
      "author": [{"family": "Smith", "given": "John"}],
      "issued": {"date-parts": [[2020]]}
    }
  }]
}
```

#### Zotero (DOCX)

Inline citations use a field instruction beginning with `ADDIN ZOTERO_ITEM CSL_CITATION` followed immediately (no space) by the CSL-JSON object. The `w:fldChar begin` and `w:instrText` share a single `<w:r>` run, as do `w:fldChar end` and any immediately following text or the next field's `w:fldChar begin`. Field boundaries therefore do **not** align with paragraph boundaries — a field can end in a different paragraph from where it began, and multiple fields can start and end within the same paragraph.

The following is the complete body of a real Zotero DOCX with three citations in one paragraph and two more in a second paragraph, followed by the bibliography:

```xml
<w:body>
<w:p>
  <w:r>
    <w:t xml:space="preserve">Hers is an example file.</w:t>
  </w:r>
  <!-- citation field 1: begin+instrText in one run -->
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
    <w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION{"citationID":"3knmy8ihjs2","schema":"https://raw.githubusercontent.com/citation-style-language/schema/master/schemas/input/csl-citation.json","properties":{"plainCitation":"[1], [2], [3]"},"citationItems":[{"id":"KKN4UIC2","itemData":{"id":"KKN4UIC2","type":"article-journal","language":"spanish","author":[{"family":"Pantoja","given":"Ary"}],"accessed":{"date-parts":[["2011",6,4]]},"issued":{"date-parts":[["2007",11,21]]},"container-title":"El Nuevo Diario","title":"CPC fuera de la ley","URL":"http://impreso.elnuevodiario.com.ni/2007/11/21/nacionales","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/KKN4UIC2"]},{"id":"42QSNSR9","itemData":{"id":"42QSNSR9","type":"webpage","language":"english","author":[{"literal":"Organisation for Economic Co-operation and Development"}],"accessed":{"date-parts":[["2008",1,15]]},"issued":{"literal":"200X"},"title":"Nicaragua","URL":"http://www.oecd.org/dataoecd/38/34/1888464.gif","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/42QSNSR9"]},{"id":"PFEHEXUN","itemData":{"id":"PFEHEXUN","type":"chapter","language":"english","author":[{"family":"Ortega Saavedra","given":"José Daniel"}],"editor":[{"family":"Marcus","given":"Bruce"}],"translator":[{"literal":"Intercontinental Press"}],"issued":{"date-parts":[["1979"]]},"container-title":"Sandinistas Speak","publisher":"Pathfinder Press","publisher-place":"New York","title":"Nothing Will Hold Back Our Struggle for Liberation","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/PFEHEXUN"]}]} </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r>
    <w:t xml:space="preserve">[1], [2], [3]</w:t>
  </w:r>
  <w:r/>
  <w:r/>
</w:p>
<w:p>
  <!-- field 1 end + surrounding text + field 2 begin+instrText, all in the same paragraph -->
  <w:r>
    <w:fldChar w:fldCharType="end"/>
    <w:t xml:space="preserve">But let me try what happens if things are on the same line</w:t>
  </w:r>
  <!-- citation field 2 -->
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
    <w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION{"citationID":"ovaj28idbqm","schema":"https://raw.githubusercontent.com/citation-style-language/schema/master/schemas/input/csl-citation.json","properties":{"plainCitation":"[1], [2]"},"citationItems":[{"id":"MF8IX2G2","itemData":{"id":"MF8IX2G2","type":"article-journal","language":"spanish","author":[{"family":"Rodríguez","given":"Heberto"}],"accessed":{"date-parts":[["2011",6,4]]},"issued":{"date-parts":[["2007",1,11]]},"container-title":"El Nuevo Diario","title":"Ya somos ALBA","URL":"http://archivo.elnuevodiario.com.ni/2007/01/11/nacionales/38486","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/MF8IX2G2"]},{"id":"JDBRBTK4","itemData":{"id":"JDBRBTK4","type":"post-weblog","author":[{"family":"Hirst","given":"Joel D."}],"issued":{"date-parts":[["2010"]]},"title":"A Guide to ALBA","URL":"http://www.americasquarterly.org/hirst/article","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/JDBRBTK4"]}]} </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r/>
  <w:r>
    <w:t xml:space="preserve">[4], [5]</w:t>
  </w:r>
  <!-- field 2 end + surrounding text + field 3 begin+instrText in the same run / paragraph -->
  <w:r>
    <w:fldChar w:fldCharType="end"/>
    <w:t xml:space="preserve">. Can I not cite here also</w:t>
  </w:r>
  <!-- citation field 3 -->
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
    <w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM CSL_CITATION{"citationID":"nyuey7a8rq","schema":"https://raw.githubusercontent.com/citation-style-language/schema/master/schemas/input/csl-citation.json","properties":{"plainCitation":"[3]"},"citationItems":[{"id":"DIK88XBT","itemData":{"id":"DIK88XBT","type":"post-weblog","author":[{"family":"Capelán","given":"Jorge"}],"issued":{"date-parts":[["2010",5,30]]},"container-title":"Tortilla con Sal","title":"Nicaragua y el ALBA","URL":"http://tortillaconsal.com/tortilla/es/node/6078","custom":{"userID":0}},"uris":["http://zotero.org/users/8727/items/DIK88XBT"]}]} </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r/>
  <w:r>
    <w:t xml:space="preserve">[6]</w:t>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="end"/>
  </w:r>
  <w:r>
    <w:t xml:space="preserve">? </w:t>
  </w:r>
</w:p>
<!-- bibliography in multiple paragraphs (Word + Zotero 5.0.96.3) -->
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
    <w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL CSL_BIBLIOGRAPHY </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r>
    <w:t xml:space="preserve"> [1]A. Pantoja, "CPC fuera de la ley," El Nuevo Diario, Nov. 2007, ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:t xml:space="preserve"> [2]Organisation for Economic Co-operation and Development, "Nicaragua." ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:t xml:space="preserve"> [3]J. D. Ortega Saavedra, "Nothing Will Hold Back Our Struggle for Liberation," ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:t xml:space="preserve"> [4]H. Rodríguez, "Ya somos ALBA," El Nuevo Diario, Jan. 2007, ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:t xml:space="preserve"> [5]J. D. Hirst, "A Guide to ALBA." ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr>
    <w:pStyle w:val="Bibliography"/>
  </w:pPr>
  <w:r>
    <w:t xml:space="preserve"> [6]J. Capelán, "Nicaragua y el ALBA," Tortilla con Sal. ...</w:t>
  </w:r>
</w:p>
<w:p>
  <w:pPr/>
  <w:r>
    <w:fldChar w:fldCharType="end"/>
  </w:r>
</w:p>
</w:body>
```

In ONLYOFFICE 9.3.0.140, the bibliography appears in a single paragraph instead, like this:

```xml
<!-- bibliography in single paragraph (ONLYOFFICE 9.3.0.140) -->
<w:p>
  <w:r/>
  <w:r>
    <w:fldChar w:fldCharType="begin"/>
    <w:instrText xml:space="preserve"> ADDIN ZOTERO_BIBL CSL_BIBLIOGRAPHY </w:instrText>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="separate"/>
  </w:r>
  <w:r/>
  <w:r>
    <w:t xml:space="preserve"> [1]A. Pantoja, "CPC fuera de la ley," El Nuevo Diario, Nov. 2007, ...</w:t>
    <w:br/>
    <w:t xml:space="preserve"> [2]Organisation for Economic Co-operation and Development, "Nicaragua." ...</w:t>
    <w:br/>
    <w:t xml:space="preserve"> [3]J. D. Ortega Saavedra, "Nothing Will Hold Back Our Struggle for Liberation," ...</w:t>
    <w:br/>
    <w:t xml:space="preserve"> [4]H. Rodríguez, "Ya somos ALBA," El Nuevo Diario, Jan. 2007, ...</w:t>
    <w:br/>
    <w:t xml:space="preserve"> [5]J. D. Hirst, "A Guide to ALBA." ...</w:t>
    <w:br/>
    <w:t xml:space="preserve"> [6]J. Capelán, "Nicaragua y el ALBA," Tortilla con Sal. ...</w:t>
    <w:br/>
  </w:r>
  <w:r>
    <w:fldChar w:fldCharType="end"/>
  </w:r>
</w:p>
```

Indentation at the beginning of the line is handled throuhg the bibliography paragraph style in Word, whereas in ONLYOFFICE, it is handled by adding spaces.

Key observations from the real-world DOCX:

- The JSON object follows `CSL_CITATION` **directly** with no separating space.
- `w:fldChar begin` and `w:instrText` share a single `<w:r>`. Similarly, `w:fldChar end` may share a `<w:r>` with the text that immediately follows the citation, or with nothing.
- Field boundaries do **not** align with paragraph boundaries. The `w:fldChar end` for a field that began in one paragraph can appear at the start of the next paragraph. Multiple fields can start and end within the same paragraph.
- `citationItems[].id` is a **string**, not an integer.
- `citationItems[].uris` is present alongside `itemData`.
- `properties` contains only `plainCitation` (no `formattedCitation`, no `noteIndex`) in this example; other fields may or may not appear depending on Zotero version and citation style.
- `itemData` may include a `language` field (plain language name such as `"spanish"` or `"english"`, not a BCP-47 tag) and a `custom` object — both should be treated gracefully and are not required for import.
- Author entries may use `literal` instead of `family`/`given` for institutional authors.
- **No trailing random ID in DOCX**: Zotero does not append a trailing random ID in DOCX field instructions. The JSON object ends immediately after the closing `}`.
- The bibliography field (`ADDIN ZOTERO_BIBL CSL_BIBLIOGRAPHY`) is in its own separate paragraph. Its `begin` and `instrText` share a single `<w:r>`. The rendered entries appear as multiple `<w:t>` + `<w:br/>` nodes inside a single `<w:r>` between `separate` and `end`.

> **RTF escape sequences in `formattedCitation`**: When `properties.formattedCitation`
> is present it may contain RTF Unicode escapes such as `\\uc0\\u8211{}` (RTF for the
> en-dash U+2013, where `8211` is a **decimal** code point). These appear only in the
> display string inside `properties` and do not affect the importable
> `citationItems[].itemData` records, so they do not need to be decoded during import.

> **Note on the bibliography instruction**: In this real-world file the instruction is
> simply `ADDIN ZOTERO_BIBL CSL_BIBLIOGRAPHY` with no JSON between the two tokens.
> Earlier Zotero versions or different export options may include a JSON object between
> them (e.g. `ADDIN ZOTERO_BIBL {"uncited":[],"custom":[]} CSL_BIBLIOGRAPHY`). Parsers
> should handle both forms.

> **Zotero metadata in `docProps/custom.xml`**: In addition to the field codes in the
> document body, Zotero DOCX files contain a metadata entry in `docProps/custom.xml`.
> This file stores custom document properties that Zotero uses to persist session and
> style information across document editing sessions. A typical entry looks like:
>
> ```xml
> <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ZOTERO_PREF_1"><vt:lpwstr>&lt;data data-version="3" zotero-version="5.0.96.3"&gt;&lt;session id="RYC4roRa"/&gt;&lt;style id="http://www.zotero.org/styles/apa" locale="en-US" hasBibliography="1" bibliographyStyleHasBeenSet="1"/&gt;&lt;prefs&gt;&lt;pref name="fieldType" value="Field"/&gt;&lt;/prefs&gt;&lt;/data&gt;</vt:lpwstr></property>
> ```
>
> Note that the inner `<data>` element is **serialized XML** stored as text inside the
> `<vt:lpwstr>` element. The angle brackets are escaped as `&lt;` and `&gt;`. To parse
> the metadata, you must first extract the text content of `<vt:lpwstr>`, then decode
> the XML entities, and finally parse the resulting XML string.
>
> The `<data>` element (after unescaping from `<vt:lpwstr>`) contains:
>
> - `data-version` — the internal Zotero data format version (currently `3`).
> - `zotero-version` — the Zotero version that created the document (e.g. `5.0.96.3`).
> - `<session id="..."/>` — a unique session identifier generated when the document was
>   first linked to a Zotero library.
> - `<style id="..."/>` — the CSL style URI used for formatting citations and the
>   bibliography. The `locale` attribute specifies the citation locale (e.g. `en-US`).
>   The `hasBibliography` attribute indicates whether the style includes a bibliography,
>   and `bibliographyStyleHasBeenSet` tracks whether the user has confirmed the style
>   choice.
> - `<prefs>` — a list of preference key-value pairs. The `fieldType` preference
>   indicates whether Zotero uses Word field codes (`Field`) or bookmarks (`Bookmark`)
>   to store citations in this document.
>
> Multiple `ZOTERO_PREF_N` properties may exist (numbered `ZOTERO_PREF_1`,
> `ZOTERO_PREF_2`, etc.) when the serialized XML exceeds the character limit (255) for a
> single property value. In this case, the XML string is split across multiple
> properties that must be concatenated in order before parsing. The `fmtid` attribute
> is the standard Windows FMTID for custom properties
> (`{D5CDD505-2E9C-101B-9397-08002B2CF9AE}`), and `pid` is the property index within
> that format.
>
> **Note**: ONLYOFFICE 9.3.0.140 omits the `docProps/custom.xml` file entirely when
> saving Zotero DOCX files. Parsers should not rely on the presence of this metadata.

#### Legacy Zotero local-library-only fields (DOCX)

Older Zotero fields exist that do not contain CSL-JSON `itemData` records at all:

```xml
<w:instrText xml:space="preserve"> ADDIN ZOTERO_ITEM {"citationID":"1dd8vjrdhf","citationItems":[{"uri":["http://zotero.org/users/local/qVEtgPhH/items/NE4P96MM"]}]} </w:instrText>
```

Characteristics observed in real files:
- Prefix is `ADDIN ZOTERO_ITEM`, sometimes **without** the `CSL_CITATION` token and space before the JSON object.
- `citationItems[]` contains only `uri` (a machine-specific `users/local/...` Zotero URI) or `id` plus `uris`, with **no `itemData`**.
- `BiblioJSON` recognizes the field (`isCitation: true`, `format: "zotero"`), but `extractCslJsonData` skips items without `itemData`, so `entries` is empty (and `metadata` has no entries for them). BiblioJSON performs no Zotero API or local-library lookup and cannot resolve `users/local/...` URIs on another machine.
- Consumers must fall back to the rendered field display text for these citations. The companion `ADDIN ZOTERO_BIBL` field's rendered bibliography text likewise has to be kept from the document if full reference text is needed.

#### Zotero (ODT)

In ODT, Zotero uses the same CSL-JSON structure as in DOCX, with the same **citation item metadata** support (`locator`, `label`, `prefix`, `suffix`, `suppress-author`, `author-only`). The JSON is embedded in reference mark names instead of field instructions.

In ODT files, Zotero stores session and style metadata in `meta.xml` using
`<meta:user-defined>` elements. Like the DOCX format, the inner XML is serialized
(escaped) and may be split across multiple properties due to character limits:

```xml
<meta:user-defined meta:name="ZOTERO_PREF_1">&lt;data data-version=&quot;3&quot; zotero-version=&quot;8.0.2&quot;&gt;&lt;session id=&quot;sqSj43VZ&quot;/&gt;&lt;style id=&quot;http://www.zotero.org/styles/chicago-author-date&quot; locale=&quot;en-US&quot; hasBibliography=&quot;1&quot; bibliographyStyleHasBeenSet=&quot;1&quot;/&gt;&lt;prefs&gt;&lt;pref name=&quot;fieldType&quot; value=&quot;ReferenceMark&quot;/&gt;&lt;pr</meta:user-defined><meta:user-defined meta:name="ZOTERO_PREF_2">ef name=&quot;automaticJournalAbbreviations&quot; value=&quot;true&quot;/&gt;&lt;/prefs&gt;&lt;/data&gt;</meta:user-defined>
```

> **Split across properties**: The `<data>` element may be split across multiple
> `ZOTERO_PREF_N` properties when the serialized XML exceeds the character limit (378?) for
> a single property value. In the example above, `ZOTERO_PREF_1` ends mid-tag
> (`...&lt;pr`) and `ZOTERO_PREF_2` continues (`ef name=...`). Parsers must concatenate
> all `ZOTERO_PREF_N` values in order before decoding entities and parsing the XML.
>
> The structure of the `<data>` element (after unescaping) is identical to the DOCX
> format: `data-version`, `zotero-version`, `<session>`, `<style>`, and `<prefs>`.

The reference mark name contains the full CSL-JSON payload (with `"` encoded as `&quot;`), prefixed with `ZOTERO_ITEM CSL_CITATION`:

```xml
<text:reference-mark-start text:name="ZOTERO_ITEM CSL_CITATION {&quot;citationID&quot;:&quot;AQwSemPs&quot;,...} RNDjURflxg9F1"/>
(Hawking, 2010)
<text:reference-mark-end text:name="ZOTERO_ITEM CSL_CITATION {&quot;citationID&quot;:&quot;AQwSemPs&quot;,...} RNDjURflxg9F1"/>
```

> **Trailing random ID**: Zotero appends a random alphanumeric token after the closing
> `}` of the JSON object in the mark name. The token consists of:
> - A single space
> - The literal string `"RND"`
> - Exactly 10 alphanumeric characters (uppercase and lowercase letters plus digits)
>
> For example:
>
> ```
> ZOTERO_ITEM CSL_CITATION {"citationID":"IQc5TguB",...,"schema":"..."} RND6KERMIacgp
> ```
>
> After XML entity-unescaping the `&quot;` sequences, the full attribute value therefore
> ends with `} RND6KERMIacgp` (or a similar random string). A bare
> `name.slice(name.indexOf("{"))` produces text that is not valid JSON and causes
> `JSON.parse` to throw. The JSON object must be extracted by walking the string and
> tracking brace depth (and JSON string boundaries) to find the matching closing `}`,
> then taking only that substring. The same brace-balancing extraction is applied
> defensively to DOCX field instructions, where the trailing token has not been
> confirmed but cannot be ruled out.
>
> The random ID differs across citation and
> bibliography marks in the same document.

> **RTF escape sequences in `formattedCitation`**: The `properties.formattedCitation`
> value inside the JSON may contain RTF Unicode escapes such as `\\uc0\\u8211{}` (RTF
> for the en-dash U+2013, where `8211` is a **decimal** code point, not hex). In JSON
> source, `\\u` is a literal backslash followed by `u` and is therefore not a JSON
> Unicode escape — `JSON.parse` handles it correctly once the trailing random ID is
> removed. These RTF sequences appear only in the display string inside `properties`
> and do not affect the importable `citationItems[].itemData` records.

The bibliography section uses a section whose name starts with `ZOTERO_BIBL` and ends with `CSL_BIBLIOGRAPHY` + a random ID:

```xml
<text:section text:style-name="Sect1" text:name="ZOTERO_BIBL {\"uncited\":[],\"omitted\":[],\"custom\":[]} CSL_BIBLIOGRAPHY RNDjURflxg9F1">
... rendered bibliography text ...
</text:section>
```

---

### Mendeley

#### Mendeley Cite (DOCX, current)

Mendeley Cite uses a CSL-JSON-based structure similar to Zotero. The `citationItems` array supports the following **citation-specific metadata**:

- **`suppress-author`**: Boolean; suppresses author names in citation output
- **`author-only`**: Boolean; renders only author names
- **`composite`**: Boolean; Mendeley-specific field (purpose unknown)

The same CSL standard fields (`locator`, `label`, `prefix`, `suffix`) are expected to be supported since Mendeley follows the CSL cite-item specification, though examples in the wild may not always include them.

**Example from Mendeley Cite v3:**

The current Mendeley Cite add-in (post-2022) uses a `<w:sdt>` (Structured Document Tag) with no ADDIN field code inside. The citation data is stored entirely in the `w:tag` attribute as `MENDELEY_CITATION_v3_` followed by a base64-encoded JSON string. The `w:sdtContent` contains only the rendered citation text:

```xml
<w:sdt>
  <w:sdtPr>
    <w:tag w:val="MENDELEY_CITATION_v3_eyJjaXRhdGlvbklEIjoiTUVOREVMRVlfQ0lUQVRJT05fMWRlMThjMTMtMGM4ZC00YTNiLTllNzAtOTY0MDdhZmRjNzFlIiwi..."/>
    <w:id w:val="-1410928299"/>
    <w:placeholder>
      <w:docPart w:val="DefaultPlaceholder_-1854013440"/>
    </w:placeholder>
  </w:sdtPr>
  <w:sdtContent>
    <w:p>
      <w:r><w:t>(Ezquerro et al., 2024)</w:t></w:r>
    </w:p>
  </w:sdtContent>
</w:sdt>
```

The base64-decoded payload is a CSL-JSON-based structure with Mendeley-specific additions:

```json
{
  "citationID": "MENDELEY_CITATION_1de18c13-0c8d-4a3b-9e70-96407afdc71e",
  "properties": {"noteIndex": 0},
  "isEdited": false,
  "manualOverride": {
    "isManuallyOverridden": false,
    "citeprocText": "(Ezquerro et al., 2024)",
    "manualOverrideText": ""
  },
  "citationItems": [{
    "id": "e219b34e-d397-37b4-818e-80ca578eae74",
    "locator": "45",           // page number or other locator (when present)
    "label": "page",           // locator type (when present)
    "prefix": "see ",          // prefix text (when present)
    "suffix": "",              // suffix text (when present)
    "itemData": {
      "type": "article-journal",
      "id": "e219b34e-d397-37b4-818e-80ca578eae74",
      "title": "Large dinosaur egg accumulations...",
      "author": [{"family": "Ezquerro", "given": "L.", "parse-names": false, "dropping-particle": "", "non-dropping-particle": ""}],
      "container-title": "Geoscience Frontiers",
      "DOI": "10.1016/j.gsf.2024.101872",
      "issued": {"date-parts": [[2024, 9, 1]]}
    },
    "isTemporary": false,
    "suppress-author": false,
    "composite": false,
    "author-only": false
  }]
}
```

Key differences from the legacy format: the `citationID` starts with `MENDELEY_CITATION_` (followed by a UUID), there is no `mendeley` sub-object, and the per-item `itemData` may include a full `abstract` field.

The bibliography is a `<w:sdt>` with a `MENDELEY_BIBLIOGRAPHY` tag — no encoded reference data, only rendered bibliography text in `w:sdtContent`. Observed tags include the unversioned `w:tag w:val="MENDELEY_BIBLIOGRAPHY"` shown below as well as versioned `MENDELEY_BIBLIOGRAPHY_v3_...` tags. Note that `sdtBibliography()` currently matches only the `MENDELEY_BIBLIOGRAPHY_v3_` prefix; an unversioned tag returns `isBibliography: false` from that helper, so consumers should still retain its rendered content.

```xml
<w:sdt>
  <w:sdtPr>
    <w:tag w:val="MENDELEY_BIBLIOGRAPHY"/>
    <w:id w:val="-770855039"/>
    <w:placeholder>
      <w:docPart w:val="DefaultPlaceholder_-1854013440"/>
    </w:placeholder>
  </w:sdtPr>
  <w:sdtContent>
    ... rendered bibliography text ...
  </w:sdtContent>
</w:sdt>
```

Mendeley Cite (current) is Word-only and does not support ODT.

#### Mendeley Desktop (DOCX, legacy)

The legacy Mendeley Desktop plugin (retired September 2022) used an ADDIN field with the prefix `ADDIN CSL_CITATION` (even older versions used `ADDIN Mendeley Citation{UUID} CSL_CITATION`). The JSON includes a `mendeley` object and follows the CSL-JSON specification, supporting the same **citation item metadata** as Zotero (`locator`, `label`, `prefix`, `suffix`, `suppress-author`, `author-only`):

```xml
<w:instrText xml:space="preserve"> ADDIN CSL_CITATION {
  "citationID": "12rsus7rlj",
  "citationItems": [{
    "id": "ITEM-1",
    "itemData": {
      "type": "article-journal",
      "title": "My paper",
      "author": [{"family": "Smith", "given": "John"}],
      "issued": {"date-parts": [["2007"]]}
    },
    "uris": ["https://www.mendeley.com/documents/?uuid=..."]
  }],
  "mendeley": {
    "formattedCitation": "(Smith, 2007)",
    "plainTextFormattedCitation": "(Smith, 2007)",
    "previouslyFormattedCitation": "(Smith, 2007)"
  },
  "properties": {"noteIndex": 0},
  "schema": "https://github.com/citation-style-language/schema/raw/master/csl-citation.json"
} </w:instrText>
```

The bibliography field uses: `ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY`

#### Mendeley Desktop (ODT, legacy)

The legacy Mendeley OpenOffice plugin stores citations as reference marks with the name pattern `CSL_CITATION {JSON}`, using the same CSL-JSON payload (with the `mendeley` object) as in DOCX, with the same **citation item metadata** support:

```xml
<text:reference-mark-start text:name="CSL_CITATION {&quot;citationID&quot;:...}"/>
(Smith, 2007)
<text:reference-mark-end text:name="CSL_CITATION {&quot;citationID&quot;:...}"/>
```

The bibliography reference mark name contains `CSL_BIBLIOGRAPHY`.

---

### EndNote

EndNote stores citation-specific metadata within the `<Cite>` element of its XML payload. The following **citation metadata fields** are available:

- **`<Prefix>`**: Text to appear before the citation (e.g., `"e.g. "`, `"see "`)
- **`<Suffix>`**: Text to appear after the citation (e.g., `" for more details"` or: `": 11"` for page numbers)

If a citation is to be shown with the author outside of the parenthesis, an attribute `AuthorYear="1"` is added to the `<Cite>` element.

Note: EndNote does not appear to have explicit fields for locator type (label) or author suppression in the citation markup. The `<DisplayText>` element contains the rendered citation, while `<Author>`, `<Year>`, and `<RecNum>` provide key identification data.

**Example with citation metadata:**

```xml
<EndNote>
  <Cite>
    <Author>Smith</Author>
    <Year>2020</Year>
    <RecNum>42</RecNum>
    <Prefix>see </Prefix>
    <Suffix> for details</Suffix>
    <Pages>123-125</Pages>
    <DisplayText>(Smith 2020, 123-125)</DisplayText>
    <record>...</record>
  </Cite>
</EndNote>
```

#### EndNote (DOCX)

EndNote uses `ADDIN EN.CITE` with a nested `<EndNote><Cite>...</Cite></EndNote>` XML payload. Several payload encodings exist and can be mixed within one document:

**Inline form** — the XML is entity-escaped directly in `w:instrText`:

```xml
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r>
  <w:instrText xml:space="preserve"> ADDIN EN.CITE &lt;EndNote&gt;&lt;Cite&gt;&lt;Author&gt;Bronk Ramsey&lt;/Author&gt;&lt;Year&gt;2009&lt;/Year&gt;&lt;RecNum&gt;19&lt;/RecNum&gt;&lt;DisplayText&gt;(Bronk Ramsey 2009a)&lt;/DisplayText&gt;&lt;record&gt;&lt;rec-number&gt;19&lt;/rec-number&gt;&lt;ref-type name="Journal Article"&gt;17&lt;/ref-type&gt;&lt;contributors&gt;&lt;authors&gt;&lt;author&gt;Bronk Ramsey, Christopher&lt;/author&gt;&lt;/authors&gt;&lt;/contributors&gt;&lt;titles&gt;&lt;title&gt;Bayesian Analysis of Radiocarbon Dates&lt;/title&gt;&lt;secondary-title&gt;Radiocarbon&lt;/secondary-title&gt;&lt;/titles&gt;&lt;pages&gt;337-360&lt;/pages&gt;&lt;volume&gt;51&lt;/volume&gt;&lt;number&gt;1&lt;/number&gt;&lt;dates&gt;&lt;year&gt;2009&lt;/year&gt;&lt;/dates&gt;&lt;/record&gt;&lt;/Cite&gt;&lt;/EndNote&gt;</w:instrText>
</w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>(Bronk Ramsey 2009a)</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

**fldData form** — the XML payload is base64-encoded in `<w:fldData>` on the `begin` marker, and the field is actually a nested pair: an outer `ADDIN EN.CITE` field containing an inner `ADDIN EN.CITE.DATA` field. Both `begin` markers carry identical `w:fldData`. The `end` after `EN.CITE.DATA` closes the inner field; the outer `EN.CITE` field continues with a `separate` marker, rendered text, and a second `end`:

```xml
<w:r>
  <w:fldChar w:fldCharType="begin">
    <w:fldData xml:space="preserve">PEVuZE5vdGU+PENpdGU+...</w:fldData>
  </w:fldChar>
</w:r>
<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r>
<w:r>
  <w:fldChar w:fldCharType="begin">
    <w:fldData xml:space="preserve">PEVuZE5vdGU+PENpdGU+...</w:fldData>
  </w:fldChar>
</w:r>
<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
... (separator, rendered text, and outer end follow) ...
```

In modern files the base64 decodes to the same `<EndNote><Cite>...</Cite></EndNote>` structure. In real corpus files, `w:fldData` payloads were also observed with trailing NUL padding, UTF-16 encodings, and byte-swapped 16-bit units (e.g. the decoded byte pairs begin `E<dnoNet` instead of `<EndNote`); BiblioJSON's field-data decoder normalizes these. All forms can appear in the same document. For the outer `ADDIN EN.CITE` frame, read `w:fldData` from that outer `begin` marker (or the sibling `w:fldData` run handled by `DocxCitationsParser.parse()`). The nested `ADDIN EN.CITE.DATA` frame is a data carrier for that outer field: BiblioJSON's instance parser skips `.DATA` frames rather than emitting a second citation.

The decoded XML structure (shown unescaped for readability):

```xml
<EndNote>
  <Cite>
    <Author>Bronk Ramsey</Author>
    <Year>2009</Year>
    <RecNum>19</RecNum>
    <Prefix>e.g. in the case of human remains: </Prefix>
    <DisplayText>(Bronk Ramsey 2009a)</DisplayText>
    <record>
      <rec-number>19</rec-number>
      <foreign-keys>
        <key app="EN" db-id="z2asfrdsndpezaeta27x5ff5d022r5x9x9x0" timestamp="1483621777" guid="2c101334-654a-4888-9294-c124110af7c0">19</key>
      </foreign-keys>
      <ref-type name="Journal Article">17</ref-type>
      <contributors>
        <authors><author>Bronk Ramsey, Christopher</author></authors>
      </contributors>
      <titles>
        <title>Bayesian Analysis of Radiocarbon Dates</title>
        <secondary-title>Radiocarbon</secondary-title>
      </titles>
      <periodical><full-title>Radiocarbon</full-title></periodical>
      <pages>337-360</pages>
      <volume>51</volume>
      <number>1</number>
      <dates>
        <year>2009</year>
        <pub-dates><date>2009/001/001</date></pub-dates>
      </dates>
      <publisher>Cambridge University Press</publisher>
      <urls>
        <related-urls><url>https://...</url></related-urls>
      </urls>
      <electronic-resource-num>10.1017/S0033822200033865</electronic-resource-num>
    </record>
  </Cite>
</EndNote>
```

Key fields: `<RecNum>` is the record number in the local EndNote library; `<foreign-keys>` carries the library database ID and a GUID; `<Prefix>` is optional citation prefix text. Multiple simultaneous citations use multiple `<Cite>` elements inside the single `<EndNote>` root.

**Older `<MDL>` inline record form (supported):** Some older EndNote Word documents use `<Cite>` with uppercase summary elements (`<Author>`, `<Year>`, `<RecNum>`) and an embedded `<MDL>` element with uppercase flat tags instead of a lowercase `<record>` block:

```xml
<EndNote>
  <Cite>
    <Author>Kaleta</Author>
    <Year>2003</Year>
    <RecNum>55</RecNum>
    <MDL>
      <REFERENCE_TYPE>0</REFERENCE_TYPE>
      <ACCESSION_NUMBER>14522700</ACCESSION_NUMBER>
      <VOLUME>32</VOLUME><NUMBER>5</NUMBER><YEAR>2003</YEAR>
      <DATE>Oct</DATE><PAGES>435-61</PAGES>
      <AUTHOR_ADDRESS>Klinik für Vögel ...</AUTHOR_ADDRESS>
      <AUTHORS><AUTHOR>Kaleta, E. F.</AUTHOR><AUTHOR>Taday, E. M.</AUTHOR></AUTHORS>
      <TITLE>Avian host range of Chlamydophila spp. ...</TITLE>
      <SECONDARY_TITLE>Avian Pathol</SECONDARY_TITLE>
      <KEYWORDS><KEYWORD>Animals</KEYWORD><KEYWORD>Bird Diseases</KEYWORD></KEYWORDS>
      <URL>http://www.ncbi.nlm.nih.gov/...</URL>
    </MDL>
  </Cite>
</EndNote>
```

BiblioJSON maps `<MDL>` into an `EndNoteRecord` before running `EndNoteParser`:
- `<RecNum>` is read from the `<Cite>` header (`<RecNum>`/`RecNum` fallback); `<ACCESSION_NUMBER>` is only used as an accession field, not as the citation record key.
- `<AUTHORS><AUTHOR>` → `contributors.authors.author`; `<EDITORS>`/`<SECONDARY_AUTHORS><EDITOR>` → editors.
- `<TITLE>`/`<SECONDARY_TITLE>`/`<TERTIARY_TITLE>`/`<SHORT_TITLE>` → title/journal fields (`<SECONDARY_TITLE>` supplies the journal title when `<TITLE>` is the article title and `<booktitle>` is not set).
- `<YEAR>` (or a 4-digit year inside `<DATE>`) → `<dates><year>`.
- `<VOLUME>`, `<NUMBER>`, `<ISSUE>`, `<PAGES>`, `<EDITION>`, `<PUBLISHER>`, `<PLACE>`/`<PUB_LOCATION>`, `<ISBN>`, `<ISSN>`, `<ABSTRACT>`, `<LANGUAGE>`, `<AUTHOR_ADDRESS>`, `<KEYWORDS><KEYWORD>`, `<URL>` and `<DOI>` (as electronic resource number) are mapped to their corresponding `EndNoteRecord` fields.
- `REFERENCE_TYPE` numeric codes map to EndNote reference type names (`0`/`17` → Journal Article, `1` → Book, `2` → Book Section, `3` → Thesis, etc.; unknown codes fall back to `Generic` if present). If an older record omits author/title/date fields, `EndNoteParser` still emits an entry where possible and records `missing_required_field` warnings; BiblioJSON never drops a file because of such warnings.



**Important: `<pages>` is a reference field, not a citation locator.** The `<pages>` element inside `<record>` stores the page range of the published article (e.g. `<pages>337-360</pages>`). It must **not** be confused with the `<Pages>` element that can appear as a direct child of `<Cite>` (outside `<record>` or `<MDL>`), which *is* a per-citation locator. A parser must restrict its locator search to the portion of the `<Cite>` element that precedes the `<record>` or `<MDL>` block.

**`<pub-dates>` is unreliable free-text.** EndNote allows users to type arbitrary text in the publication-date field, so the content of `<pub-dates><date>` cannot be relied upon to conform to any fixed format. Real-world examples include:

| `<date>` content | Normalised to | Notes |
|---|---|---|
| `2009` | `2009` | Bare four-digit year |
| `4` | `YYYY-04` | Bare integer 1–12 — Mendeley-style month number, combined with `<year>` |
| `April 2005` | `2005-04` | Month name + year (any order) |
| `Apr 2005` | `2005-04` | Abbreviated month name |
| `2005 April` | `2005-04` | Year-first variant |
| `Apr. 2005` | `2005-04` | Abbreviated month name with period |
| `01 Jan. 2020` | `2020-01-01` | DD Mon. YYYY |
| `August 02` | `YYYY-08-02` | Month + day, no year — day combined with `<year>` |
| `2012/07/01/` | `2012-07-01` | YYYY/MM/DD/ with trailing slash |
| `2021/10/01/` | `2021-10-01` | same |
| `2012/06/01` | `2012-06-01` | YYYY/MM/DD without trailing slash |
| `2009/001/001` | *(discarded)* | EndNote pseudo-date — month token `001` is out of range; fall back to `<year>` |
| `10/31/print` | *(discarded)* | Non-numeric third token — no usable year; fall back to `<year>` |
| `Mar` | `Mar` (verbatim) | Bare month name with no `<year>` available — kept as-is |
| `15-17 June 2021` | `15-17 June 2021` (verbatim) | Complex range that cannot be normalised — kept as-is |

A robust parser should:
1. Try to normalise the `<pub-dates><date>` text to an ISO 8601 / EDTF string using best-effort heuristics (see table above).
2. Silently discard the `<pub-dates>` value and fall back to the plain `<year>` element only when the text contains no recoverable date information at all — specifically the `YYYY/NNN/NNN` pseudo-date format (invalid month/day ranges) and similar non-date constructs.
3. For anything else that cannot be fully normalised, keep the value verbatim so that human-readable date information is not silently lost.

The authoritative year is always in `<dates><year>` and should be used as the fallback source of truth.

The bibliography uses `ADDIN EN.REFLIST`. It is a multi-paragraph field: the `begin`, `instrText`, and `separate` markers are all in the **first** bibliography paragraph, each entry then occupies its own `<w:p>` with `<w:pStyle w:val="EndNoteBibliography"/>`, and the `end` marker appears in the last bibliography paragraph:

```xml
<w:p>
  <w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>Aerts-Bijma AT, Paul D, ... (2020) ...</w:t></w:r>
</w:p>
<w:p>
  <w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>
  <w:r><w:t>Augstein M (2015) ...</w:t></w:r>
</w:p>
... one <w:p> per bibliography entry ...
<w:p>
  <w:pPr><w:pStyle w:val="EndNoteBibliography"/></w:pPr>
  <w:r><w:t>Last entry ...</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
```

#### EndNote (ODT)

EndNote does not integrate with ODT using live field codes. Instead, it uses a "Format Paper" workflow with temporary plain-text citation placeholders:

```
{Smith, 2023 #291}
```

The format is `{Author, Year #RecordNumber}`. The document is processed by EndNote's "Format Paper" function, which replaces these text strings with formatted citations and appends a static bibliography. No live reference marks are created. 

**Citation item metadata**: The plain-text placeholder format does not support locators, prefixes, suffixes, or other citation-specific metadata. These must be added manually to the document text after formatting is complete. See [https://endnotee.w.uib.no/endnote-og-andre-tekstbehandlere/](https://endnotee.w.uib.no/endnote-og-andre-tekstbehandlere/)

---

### Reference Manager (ResearchSoft / Thomson Reuters / Clarivate)

Reference Manager (RefMan) predates and overlaps EndNote's ecosystem. Its Word fields come in two very different generations that must not be confused:

- **`ADDIN REFMGR.CITE`** with `<Refman><Cite>…<MDL>…` XML (supported by BiblioJSON, `format: "refmgr"`).
- **Legacy binary `ADDIN REFMAN`** escape-packed field strings (currently **not** supported by BiblioJSON).

#### Reference Manager DOCX `REFMGR.CITE` (supported)

`REFMGR.CITE` embeds structured `<Refman><Cite>` XML. As with EndNote, the XML may be inline in `w:instrText` or base64-encoded in `w:fldData`:

```xml
<!-- fldData form: base64 payload on the begin marker, instruction is just ADDIN REFMGR.CITE -->
<w:r>
  <w:fldChar w:fldCharType="begin">
    <w:fldData xml:space="preserve">PFJlZm1hbj48Q2l0ZT48QXV0aG9yPk1hbG1iZXJnPC9BdXRob3I+...</w:fldData>
  </w:fldChar>
</w:r>
<w:r><w:instrText xml:space="preserve"> ADDIN REFMGR.CITE </w:instrText></w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>(Malmberg et al., 1995)</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

The other form puts `<Refman>…` directly after `ADDIN REFMGR.CITE` inside `w:instrText` (XML-escaped in `document.xml`, like any `<` character inside field instruction text):

```xml
<w:instrText xml:space="preserve"> ADDIN REFMGR.CITE &lt;Refman&gt;&lt;Cite&gt;&lt;Author&gt;Krinsley&lt;/Author&gt;…&lt;/Cite&gt;&lt;/Refman&gt;</w:instrText>
```

Decoded `<Refman>` XML has this structure:

```xml
<Refman>
  <Cite>
    <Author>Malmberg</Author>
    <Year>1995</Year>
    <RecNum>11388</RecNum>
    <IDText>Randomized trial of insulin-glucose infusion ...</IDText>
    <MDL Ref_Type="Journal">
      <Ref_Type>Journal</Ref_Type>
      <Ref_ID>11388</Ref_ID>
      <Title_Primary>Randomized trial of insulin-glucose infusion ...</Title_Primary>
      <Authors_Primary>Malmberg,K.</Authors_Primary>
      <Authors_Primary>Ryden,L.</Authors_Primary>
      <Date_Primary>1995/7</Date_Primary>
      <Periodical>J Am.Coll.Cardiol.</Periodical>
      <Volume>26</Volume>
      <Issue>1</Issue>
      <Start_Page>57</Start_Page>
      <End_Page>65</End_Page>
      <Keywords>administration &amp; dosage</Keywords>
      <Keywords>Aged</Keywords>
      <Web_URL>PM:7797776</Web_URL>
      <Misc_3>10.1016/...</Misc_3>
      <ZZ_JournalFull><f name="System">J Am.Coll.Cardiol.</f></ZZ_JournalFull>
      <ZZ_WorkformID>1</ZZ_WorkformID>
    </MDL>
  </Cite>
</Refman>
```

Practical extraction notes:
- `w:fldData` base64 often includes a trailing NUL byte (`\0`) or other control bytes after `</Refman>`; BiblioJSON strips trailing NULs/control characters before parsing.
- Fields use regex/tag-level extraction rather than a strict DOM parse, so repeated `<Authors_Primary>` and `<Keywords>` tags and nested `<f>` elements inside `<ZZ_JournalFull>` are handled.
- Record key/dedup id is the `<RecNum>` from the `<Cite>` header, falling back to `<Ref_ID>` inside `<MDL>` (internal raw CSL id `refmgr_<RecNum>`). CSL `entry_key` is then obtained through `CSLParser`, so `metadata[].entry_key` matches the returned `BibDB` entries.
- **Metadata mapping into BiblioJSON** (via CSL):
  - `Title_Primary` (fallback: `<Title>` or header `<IDText>`) → `title`.
  - Every `<Authors_Primary>` → one author (`Family,Given` or `{literal}` when there is no comma). Editor lists such as `Authors_Secondary` are not currently mapped.
  - `ZZ_JournalFull` (stripping nested tags like `<f>`), then `Periodical` or `Journal` → journal `container-title`/`journaltitle`.
  - `Date_Primary` (formats such as `1995/7`, `2001/11/8`) or header `Year` → `date` with year (and month/day when numeric and in range).
  - `Volume` → `volume`; `Issue` (fallback `Number`) → `issue`; `Pages` or `Start_Page`/`End_Page` → `pages`.
  - `Publisher` → `publisher`; `Address` → publisher location only for book/chapter types (for journals, `Address` is usually an author affiliation and is not written to `publisher-place`).
  - `Misc_3` or `DOI` → DOI when a `10.xxxx/...` pattern is present (`[doi]` suffix text after it is ignored). `Web_URL` → URL only when it starts with `http://` or `https://`; identifiers such as `PM:7797776` are currently skipped. `ISBN`/`ISSN` are mapped when present.
  - `MDL` `Ref_Type` attribute or `<Ref_Type>` child maps `Journal` → `article-journal`, `Book` → `book`, `Book Chapter`/`Book Section`/`Chapter` → `chapter`, `Online Source`/`Webpage`/`Web` → `webpage`, `Thesis` → `thesis`, `Report` → `report`, `Magazine` → `article-magazine`, `Newspaper` → `article-newspaper`; other values fall back to a generic `article` entry type.
- **Citation item metadata:** BiblioJSON currently populates `metadata` with `entry_key` only for `refmgr` (no per-citation locator, prefix, or suffix extraction). Bibliographic fields that cannot map to the chosen BibLaTeX entry type are skipped by `CSLParser` and reported as `unknown_field` warnings.

**Bibliography field:** `ADDIN REFMGR.REFLIST`. Like EndNote's `EN.REFLIST`, the field can span multiple paragraphs containing rendered reference entries. `fieldBibliography()` recognizes `ADDIN REFMGR.REFLIST` as a bibliography marker (it currently returns `format: "endnote"` from the shared branch), but does **not** convert the rendered entries into BibDB entries.

**ODT:** BiblioJSON's `OdtCitationsParser` does not currently support Reference Manager `REFMGR` reference marks/fields. Note also that `REFMGR.CITE.DATA` companion markers, if present, are `.DATA` carriers rather than separate citations and are excluded by BiblioJSON's full-document parser.

#### Legacy binary `ADDIN REFMAN` fields (currently unsupported)

Older Reference Manager Word output embeds an escape-packed binary record inside `w:instrText`, often nested inside an outer `QUOTE` field:

```text
Outer field:  QUOTE "(1)" (or QUOTE "")
Nested field: ADDIN REFMAN ÿ\11\05‘\19\01\00\00\00\03(1)\01\01\00\03\00\00\01\00\00\00\03Tí\12\00A\00‘|…
              …\5Ch:\5Creferences\5C…\03\00\044499\1ANHS Diabetes 2011 4499 /id\00\1A\00
Outer separate → visible "(1)" → outer end
```

What is inside:
- An embedded file path to the author's local Reference Manager database (for example `h:\references\…`).
- Numeric local record ids (such as `4499`) and short reference labels (`NHS Diabetes 2011 4499 /id`).
- Other non-text binary bytes and delimiters. Full author/title/journal XML is **not** embedded in these fields.

BiblioJSON's `fieldCitation()` returns `isCitation: false` for `ADDIN REFMAN` and does not synthesize `BibDB` records from it. `DocxCitationsParser.parse()` ignores those nested frames (because `fieldCitation` returns `isCitation: false`); its surrounding `QUOTE` field is also not a supported citation field, so structured extraction yields no citation node for them. The rendered `(1)` text inside the outer field and any rendered reference list paragraphs at the end of the document are ordinary Word text and should be retained by document converters.

---

### Bibus

Bibus is an open-source reference manager whose Word integration writes `ADDIN BibusRef` fields.

**Citation item metadata:** Bibus XML contains full bibliographic fields, plus a `CitationRanges` element (observed value `"for ranges"`) that is metadata/configuration rather than a concrete page locator. BiblioJSON's Bibus parser does not map `CitationRanges` to `locator`, nor extract per-citation prefixes/suffixes; `metadata` contains only `entry_key` per extracted record.

#### Bibus (DOCX, supported)

Field instruction format (`format: "bibus"`):

```xml
<w:r><w:fldChar w:fldCharType="begin"/></w:r>
<w:r>
  <w:instrText xml:space="preserve">ADDIN BibusRef&lt;Id&gt;81&lt;/Id&gt;&lt;Identifier&gt;Oubre1997&lt;/Identifier&gt;&lt;BibliographicType&gt;ARTICLE&lt;/BibliographicType&gt;&lt;Address&gt;…&lt;/Address&gt;&lt;Author&gt;Oubre, A Y;Carlson, T J;King, S R;Reaven, G M&lt;/Author&gt;&lt;Journal&gt;Diabetologia&lt;/Journal&gt;&lt;Month&gt;May&lt;/Month&gt;&lt;Number&gt;5&lt;/Number&gt;&lt;Pages&gt;614-7&lt;/Pages&gt;&lt;Title&gt;From plant to patient …&lt;/Title&gt;&lt;Volume&gt;40&lt;/Volume&gt;&lt;Year&gt;1997&lt;/Year&gt;&lt;URL&gt;https://…&lt;/URL&gt;&lt;CitationRanges&gt;for ranges&lt;/CitationRanges&gt;&lt;DuplicateInfo&gt;&lt;/DuplicateInfo&gt;</w:instrText>
</w:r>
<w:r><w:fldChar w:fldCharType="separate"/></w:r>
<w:r><w:t>[1]</w:t></w:r>
<w:r><w:fldChar w:fldCharType="end"/></w:r>
```

Unusual properties of this format (important for external parsers):
- **No single root element:** after `ADDIN BibusRef` comes a *sequence* of sibling tags (`<Id>…</Id><Identifier>…</Identifier>…`), not a wrapped `<BibusRef>` document. Wrapping in `<root>…</root>` or extracting tags directly is required.
- **Occasionally unescaped ampersands in field data:** real Bibus fields contain values like `<Identifier>Goodman&Gilman</Identifier>` with a bare `&`, and strings inside titles that contain special characters. A strict XML parser on the payload can fail. BiblioJSON therefore extracts known tags by name and decodes standard XML entities (`&amp;`, `&lt;`, etc.) per value.
- **Multiple `<Author>` tags or semicolon lists:** authors are typically separated by semicolons (`Oubre, A Y;Carlson, T J;…`); BiblioJSON collects all `<Author>` tag contents, joins them with `;`, and splits on `;` (parsing `Family, Given` or literal names). Institutional authors with no comma are treated as literal names.
- **`w:fldData` is not the payload:** observed `BibusRef` fields carry base64 data that decodes to UTF-16LE `"bibusMeCitation"` (30 bytes). Ignore this marker and parse `instrText`.

Field-to-BiblioJSON mapping:
- `Id` (fallback `Identifier` or `Title`) → stable raw id `bibus_<id>` and `entry_key` via `CSLParser`.
- `BibliographicType`: `ARTICLE` → `article-journal`; `BOOK` → `book`; `BOOKSECTION`/`CHAPTER`/`INBOOK` → `chapter`; `THESIS` → `thesis`; `REPORT` → `report`; `WWW`/`WEB`/`ELECTRONIC`/`CUSTOM1`–`CUSTOM4` → `webpage`; anything else falls back to generic `article`.
- `Title` → title; `Journal` → journal title; `Year` + English `Month` names (when year is present) → date; `Volume` → volume; `Number` → issue (`number` in BiblioJSON, mapped from CSL issue for journals); `Pages` → pages.
- `Publisher` → publisher; `Address` → publisher place for non-article-journal types; `URL` and `DOI` when present. Tags `Custom1`/`Custom2` (seen with dates) and `CitationRanges`/`DuplicateInfo` are not currently mapped into BiblioJSON fields.

**Bibliography field:** `ADDIN BibusBiblio…` — a field containing `<newEntry>` / `<Identifier>` metadata and/or rendered bibliography entries. `fieldBibliography()` recognizes `ADDIN BibusBiblio` (`format: "bibus"`) but does not parse its contents into entries; `fieldCitation()` does **not** classify it as a citation.

**ODT:** `OdtCitationsParser` does not currently implement Bibus citation support.

---

### RefWorks Write-N-Cite

RefWorks's legacy Word plugin (Write-N-Cite) uses `ADDIN RW.CITE` fields and an `ADDIN RW.BIB` bibliography field.

**Citation item metadata in the field:** The `RW.CITE` instruction string contains only local record keys and formatted author/year snippets — no titles, journals, DOIs, or full author lists. Some entries also carry trailing locator text (`/f, p.277`). BiblioJSON extracts what is in the field (`author`, `issued` year, and a page `locator` when explicitly present after `p.`/`pp.`); everything else is only available from the rendered document text.

#### RefWorks (DOCX, partial-metadata support)

Inline field format (`format: "refworks"`):

```xml
<w:p>
  <w:r><w:fldChar w:fldCharType="begin"/></w:r>
  <w:r><w:instrText>ADDIN RW.CITE{{142 Ayonrinde,O.T. 2000}}</w:instrText></w:r>
  <w:r><w:fldChar w:fldCharType="separate"/></w:r>
  <w:r><w:t>3</w:t></w:r>
  <w:r><w:fldChar w:fldCharType="end"/></w:r>
</w:p>
```

Multi-reference fields separate items with semicolons:

```text
ADDIN RW.CITE{{837 Alexander,Eric N. 2004; 838 Blume,Arthur W. 2003; 839 Park,Crystal L. 2004}}
```

Observed structural details:
- Fields may omit `separate` and cached display completely (`begin` → `instrText` → `end`), or have a single citation number (`3`, `19`) in the display region. In one real file, the numbers were ordinary text outside the field and the `RW.CITE` field itself had no display.
- BiblioJSON's instance parser processes instruction-only field frames on `end`, so it emits entries even when there is no `separate`. Document converters that only render fields with `separate` should handle these fields explicitly or they will drop them.

What `extractRefworksData` parses:
- Leading item id followed by whitespace and text: both numeric ids (`837`) and `doc:<hex>` keys (`doc:6240fddd8f08eceebc6f55a6`) are accepted.
- Author snippet and trailing 4-digit year (`(18|19|20)xx`); optional `/…` suffix after the year and optional `, p.123` / `, pp.123-4` page qualifier after it. Page qualifiers become `metadata[].locator`.
- `[No Information]` placeholders: a trailing `[No Information]` is removed (e.g. `Keith,B. [No Information]` yields author `Keith, B.` with no year; a bare `[No Information]` yields no author).
- Each item produces a minimal BiblioJSON entry via CSL (`bib_type` `article`, with `author` and/or `date` only — **no title, journal, volume, or DOI**) and a `metadata` entry with `entry_key` (and `locator` if extracted). Internal raw id is `refworks_<sanitized-id>` so the same RefWorks id maps to the same entry key across citations. Items that match neither the id shape nor content are skipped; a warning `refworks_no_cites` is emitted only if no items in the field could be parsed.

**Bibliography field (`ADDIN RW.BIB`):** The field's display content holds the full numbered reference list (`References`, then `1. …`, `2. …`, etc.) across multiple paragraphs, potentially including nested `HYPERLINK` fields. `fieldBibliography()` recognizes `ADDIN RW.BIB` (`format: "refworks"`), but BiblioJSON itself **does not parse `RW.BIB` into full entries**. Because the structured entries from `RW.CITE` lack titles and full author lists, document converters should preserve the rendered `RW.BIB` text in the body (or otherwise retain the full reference text) rather than assuming `BibDB` contains complete bibliography records.

**ODT:** `OdtCitationsParser` does not currently implement RefWorks support.

---

### Bookends (BEC)

Bookends by Sonny Software writes `ADDIN BEC{…}` Word field codes (confirmed in Bookends forum examples and real submissions).

**Citation item metadata:** `BEC{…}` strings vary by Bookends version and citation style. Formats observed or documented in Bookends outputs include:
- Formatted shorthand: `ADDIN BEC{Lear, 2007, Health Aff (Millwood), 26, 409-19}` or `Author, Year, Journal, Volume, Pages` with multiple references separated by `;`.
- Locator suffix in backslashes: `ADDIN BEC{Author, 2002, Book Title \ 30-31\}` (Bookends uses `\ … \` around the cited page/locator).
- Record-id-bearing forms: `ADDIN BEC{Preston, 1993, #18625}` or `ADDIN BEC{Preston, 1993, #18625}` with record ids (`#…`) alongside author/year.
- Label/bracket forms: `ADDIN BEC{Author, [28], Journal, Volume, Pages}` where a numeric bracket label replaces the year position in some citation styles.
- Temporary/unformatted citations: `ADDIN BEC{%Smith 2004}` (also seen with escaped braces in RTF: `ADDIN BEC\{%Smith 2004\}`).

The format does **not** consistently embed full bibliographic metadata. Authors/titles/journals/publishers beyond the shorthand may only exist in the rendered bibliography.

#### Bookends (DOCX, partial-metadata support)

BiblioJSON's `extractBecData` handles (`format: "bec"`):
- Multiple references separated by `;` (commas inside parentheses are not split).
- Leading `%` temporary-citation prefix (`%Smith 2004`).
- `Author, Year, Journal, Volume, Pages` or `Author, Year, #RecordId` and `Author, [n], Journal, Volume, Pages` orderings; `#…` and `[…]` tokens are skipped rather than misclassified as journal titles.
- Trailing author/year without commas (`Smith 2004`, `World Health Organization 2010`), and segments where a year appears first when author is omitted.
- Authors with `et al.` (stripped), ` and ` (split into separate authors), commas (`Family, Given`), or parenthesized organization names (treated as literal names).
- Backslash-delimited locators `\ 30-31\` → `metadata[].locator` (with leading `p.`/`pp.` stripped). Note: backslash handling splits each item at its first backslash, so complex multi-backslash Bookends field syntax beyond a single locator pair is not fully decoded.
- Each parsed segment produces a minimal entry (`article-journal` with journal title/volume/pages when a journal is present, otherwise generic `article`; `author` and `date` when available — **no title**). Entries are keyed from a normalized form of the shorthand (`bec_<slug>`) so repeated identical shorthands resolve to the same `entry_key`.

`metadata` contains one item per parsed segment with `entry_key` and optional `locator`.

**Bibliography in observed files:** Rendered reference paragraphs are numbered plain text and may be wrapped by `ADDIN BB` field markers (e.g. `ADDIN BB` followed by `1<tab>Full reference text`). `fieldBibliography()` does **not** classify `ADDIN BB` as a bibliography field; it is neither a citation nor a marker that `DocxCitationsParser` uses. Document converters that drop unknown field results would lose text here, so consumers should preserve rendered display text of unrecognized fields. As with RefWorks, BiblioJSON does not convert the rendered bibliography into full `BibDB` entries — the partial `BEC` entries complement, rather than replace, that rendered text.

**ODT:** `OdtCitationsParser` does not currently implement Bookends `BEC` support. Bookends unformatted temporary citations `{Author, Year #…}` or `BEC` text left in an ODT after unformatted export are plain text, not live BiblioJSON marks.

---

### Citavi

Citavi is DOCX-only. Saving a Citavi-annotated DOCX as ODT converts all fields to static text.

**Citation item metadata**: Citavi's proprietary JSON format includes **page range information and prefix text** within each entry in the `Entries` array. Based on analysis of the [thomjur/docx-citavi-parser](https://github.com/thomjur/docx-citavi-parser) project and real-world examples (including confirmed output from Citavi 6.14.0.0), the structure is:

**Prefix (`Entries[].Prefix`)**:
- String containing text to appear before the citation (e.g., `"Vgl. "` for German "cf.", `"See "`)
- **Only present when a prefix is set**; omitted entirely when no prefix is used
- Appears at the entry level, same level as `PageRange` and `Reference`
- Citavi formats the prefix according to citation style rules (e.g. auto-capitalising the first word in a footnote)

**Suffix (`Entries[].Suffix`)**:
- String containing text to appear after the citation (e.g., `"etc."`)
- **Only present when a suffix is set**; omitted entirely when no suffix is used
- Appears at the entry level alongside `Prefix`, `PageRange`, and `Reference`
- Not observed in any real-world examples yet; existence confirmed by the Citavi manual

**PageRange at Entry Level (`Entries[].PageRange`)**:
- Object containing citation-specific page range data, stored at the same level as `Reference` and `Prefix` within each entry
- `OriginalString`: The formatted page range as a string (e.g., `"100-105"`, `"69"`) — **at the PageRange level**; absent when no pages are set
- `StartPage` and `EndPage` objects, each containing:
  - `OriginalString`: The page number as a string (e.g., `"100"`, `"105"`) — **only present when pages are set**
  - `PrettyString`: Formatted/display version of the page number (e.g., `"100"`, `"xvii"`)
  - `Number`: Numeric value of the page (e.g., `100`) — **only present when page is fully numeric**
  - `IsFullyNumeric`: Boolean indicating if the page number is purely numeric
  - `NumberingType`: Integer enum controlling what the locator numbers represent and thus what prefix the citation style uses (e.g. `p.`, `Col.`, `Nr.`, `§`). The Citavi manual names five types — pages (default), columns, section numbers, margin numbers, and other — but **does not state which integer corresponds to which type**. Based on the assumption that they are listed in order starting from 0, the likely mapping is:
    - `0` = Pages (default) — confirmed observed value
    - `1` = Columns (`Col.`) — integer value inferred, not confirmed
    - `2` = Section numbers (`Nr.` or `§`) — integer value inferred, not confirmed
    - `3` = Margin numbers — integer value inferred, not confirmed
    - `4` = Other — allows manually entered complex ranges with multiple prefixes (e.g. `§14 Col. 12`); integer value inferred, not confirmed; `OriginalString` likely carries the full custom locator text
  - `NumeralSystem`: Integer enum for the numeral system. The Citavi manual mentions Arabic and Roman numerals but **does not state which integer corresponds to which**. Based on the assumption that Arabic (the default) is `0`:
    - `0` = Arabic numerals (default, e.g. `14`) — confirmed observed value
    - `1` = Roman numerals (e.g. `xiv`) — integer value inferred, not confirmed
- `NumberingType` and `NumeralSystem` at the PageRange level mirror the page-level values and apply to the range as a whole
- **When pages are empty**: PageRange object exists but StartPage/EndPage lack `OriginalString`, `Number`, and `PrettyString`
- **When only a single page is cited**: `StartPage` is fully populated; `EndPage` exists but is empty (no `OriginalString`, `PrettyString`, or `Number`, and `IsFullyNumeric` is `false`) — the same empty-sub-object pattern as when no pages are set at all. The `PageRange.OriginalString` contains just the single page number (e.g. `"306"`).

**PageRange at Reference Level (`Reference.PageRange`)**:
- In the bibliographic `Reference` object, `PageRange` may be stored as a **serialized XML string** instead of a JSON object
- **XML format for page range**: `"<sp>\r\n  <n>593</n>\r\n  <in>true</in>\r\n  <os>593</os>\r\n  <ps>593</ps>\r\n</sp>\r\n<ep>\r\n  <n>596</n>\r\n  <in>true</in>\r\n  <os>596</os>\r\n  <ps>596</ps>\r\n</ep>\r\n<os>593-596</os>"`
- **XML format for single page**: `"<sp>\r\n  <n>69</n>\r\n  <in>true</in>\r\n  <os>69</os>\r\n  <ps>69</ps>\r\n</sp>\r\n<os>69</os>"` (no `<ep>` element)
- XML elements: `<sp>` (start page), `<ep>` (end page, omitted for single pages), `<n>` (number), `<in>` (is numeric?), `<os>` (original string), `<ps>` (parsed string?)
- The top-level `<os>` contains the formatted range string (e.g., `"593-596"` or `"69"`)
- This represents the page range for the reference itself, not citation-specific locators
- **This format is confirmed to still be used in Citavi 6.14.0.0** — the open question about whether it was legacy-only is resolved; parsers must handle it in all versions

**FormattedText**:
- Object containing pre-rendered citation text with formatting metadata
- `Count`: Number of text units in the citation
- `TextUnits`: Array of formatted text segments, each with:
  - `Text`: The actual text content (e.g., `"[1]"`, `"Vgl. "`, `"Bitzios"`)
  - `FontStyle`: Object with formatting properties:
    - `{"Neutral": true}`: Normal/roman text
    - `{"Italic": true}`: Italicized text (e.g., for author names in some styles)
    - Other properties like `Bold`, `Underline`, etc. may exist
  - `ReadingOrder`: Integer (1 = left-to-right; purpose unclear)
- **Multi-unit structure**: Citations with prefixes or complex formatting are split into multiple TextUnits. For example, a citation with prefix `"Vgl. "` and italicized author name has three units: the prefix (Neutral), the author name (Italic), and the rest of the citation (Neutral).
- The FormattedText preserves rich formatting that may be lost in the plain `Text` field

**`Reference` object additional fields** (beyond those shared with the standalone Citavi JSON import):
- **`Reference.SourceOfBibliographicInformation`**: String recording where the bibliographic metadata was originally imported from (e.g. `"CrossRef"`, `"PubMed"`). Absent when not known or not imported from an external source.
- **`Reference.Periodical.Issn`**: Print ISSN of the journal (e.g. `"1865-7362"`). Complement to `Eissn` (electronic ISSN). Either or both may be present.
- **`Reference.BibTeXKey`** and **`Reference.CitationKey`**: Both optional — absent in some real-world examples even in 6.14.0.0.

Additional top-level and entry-level fields:
- **`Tag`**: Duplicates the `w:tag` attribute value (e.g., `"CitaviPlaceholder#3162ebc6-3d3c-4cee-8909-ce083d4b7d58"`)
- **`Text`**: Plain-text rendered citation (e.g., `"[1]"` or `"Vgl. Bitzios u. a.: Dissonance..., hier S. 100-105."`)
- **`Entries[].Id`**: UUID identifying the placeholder entry instance
- **`Entries[].ReferenceId`**: UUID linking to the Reference object
- **`Entries[].RangeLength`**: Integer (purpose unknown; possibly character count or citation span)
- **`Entries[].UseNumberingTypeOfParentDocument`**: Boolean — when `true`, the `NumberingType` for the locator is inherited from the document's default rather than set per-citation
- **`Entries[].UseStandardPrefix`**: Boolean — when `true`, the citation style's own default prefix is used rather than any custom `Prefix` string set on this entry; when `false` (and `Prefix` is absent), no prefix is added. **Can be absent entirely** (observed in real files); absence appears equivalent to `false`.
- **`Entries[].AssociateWithKnowledgeItemId`**: UUID string linking this citation entry to a Citavi knowledge item (quotation, thought, or summary). Present when the citation was inserted from the Citavi knowledge panel rather than directly from the reference list. Absent when the citation has no associated knowledge item.
- **`Entries[].QuotationType`**: Integer indicating what type of knowledge item the citation is associated with (e.g. direct quotation, paraphrase, summary). Observed value: `1`. Full enum mapping not yet known. Absent when `AssociateWithKnowledgeItemId` is absent.
- **`Entries[].BibliographyEntry`**: String controlling whether and where this reference appears in the bibliography. Known values:
  - absent / default: reference appears in both in-text citation and bibliography (normal behaviour)
  - `"/bibonly"`: reference appears only in the bibliography, not as an in-text citation
  - `"/nobib"`: reference appears only as an in-text citation, not in the bibliography
  - Not yet observed in real-world examples; confirmed by Citavi manual
- **`Entries[].RuleSet`**: String or enum controlling which rule set (formatting variant) the citation style uses for this entry. The citation style determines whether a reference goes in-text or in a footnote; this field lets the author override that for a single citation (e.g. to use the "bibliography" rule set for one in-text citation). Not yet observed in real-world examples; confirmed by Citavi manual.
- **`Entries[].FormatOption`**: Integer (1, 2, or 3) selecting among the citation style's optional formatting variants for this entry. Commonly used to suppress or force "ibid."-style short forms when the same source is cited consecutively. Not yet observed in real-world examples; confirmed by Citavi manual.
- **`Entries[].InsertAs`**: String or enum overriding where the citation is physically inserted (in-text vs. footnote), independently of what the citation style normally dictates. Not yet observed in real-world examples; confirmed by Citavi manual.

**Confirmed support**:
- ✅ **Prefix text**: Stored in `Entries[].Prefix` field
- ✅ **Suffix text**: Stored in `Entries[].Suffix` field (confirmed by manual; not yet seen in real examples)
- ✅ **Page ranges**: Stored in `Entries[].PageRange` with full metadata (start, end, numbering type, numeral system)
- ✅ **Locator types beyond pages**: `NumberingType` covers columns, section/margin numbers, and free-form locators (exact integer values beyond `0` inferred from manual, not confirmed)
- ✅ **Roman numerals**: `NumeralSystem` can switch the numeral display from Arabic to Roman (exact integer value inferred from manual, not confirmed)
- ✅ **Bibliography-only / no-bibliography**: `BibliographyEntry` field with `/bibonly` or `/nobib` values
- ✅ **Rule set override**: `RuleSet` field per entry
- ✅ **Format options**: `FormatOption` field (values 1, 2, 3) per entry
- ✅ **Insert-as override**: `InsertAs` field per entry

**Unknown/undocumented**:
- Whether **author suppression** or other CSL-style cite modifiers (e.g. `suppress-author`) are available
- The meaning and purpose of `RangeLength` (observed values: 8, 15, 18, 27, 42 in real files; no clear pattern)
- The exact integer values for `NumberingType` (beyond `0`) and `NumeralSystem` (beyond `0`) — the mappings in this document are inferred from the order the manual lists the options, not from observed data
- The exact serialised form for `RuleSet`, `FormatOption`, and `InsertAs` (confirmed to exist by manual but not yet observed in real files)
- The full `QuotationType` enum mapping (only value `1` observed so far)
- How `FormattedText.TextUnits` FontStyle properties beyond `Neutral` and `Italic` work (e.g. `Bold`, `Underline`)

#### Citavi (DOCX)

Citavi wraps its citations in a `<w:sdt>` (Structured Document Tag / content control) around a standard ADDIN field. The content control's `w:tag` attribute always starts with `CitaviPlaceholder#` followed by a UUID. The `w:instrText` contains `ADDIN CitaviPlaceholder` followed by a base64-encoded proprietary JSON payload:

```xml
<w:sdt>
  <w:sdtPr>
    <w:alias w:val="To edit, see citavi.com/edit"/>
    <w:tag w:val="CitaviPlaceholder#550e8400-e29b-41d4-a716-446655440000"/>
  </w:sdtPr>
  <w:sdtContent>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText>ADDIN CitaviPlaceholder{BASE64_ENCODED_JSON_HERE}</w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>(Burton 2013; Manning 2016)</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:sdtContent>
</w:sdt>
```

The base64-decoded payload is proprietary Citavi JSON (using Newtonsoft-style `$type`/`$id` metadata, not CSL-JSON). The payload embeds complete bibliographic data for each cited reference within the `Reference` field of each entry:

```json
{
  "$type": "SwissAcademic.Citavi.Citations.WordPlaceholder",
  "WAIVersion": "6.11.0.0",
  "Entries": [{
    "$type": "SwissAcademic.Citavi.Citations.WordPlaceholderEntry",
    "Id": "0f5b7961-055d-429a-a819-ed58891d9627",
    "ReferenceId": "b213355e-df97-4b43-9e69-8a185817ce57",
    "RangeLength": 255,
    "UseNumberingTypeOfParentDocument": false,
    "UseStandardPrefix": false,
    "Prefix": "Vgl. ",
    "PageRange": {
      "$type": "SwissAcademic.PageRange",
      "OriginalString": "100-105",
      "NumberingType": 0,
      "NumeralSystem": 0,
      "StartPage": {
        "$type": "SwissAcademic.PageNumber",
        "OriginalString": "100",
        "PrettyString": "100",
        "Number": 100,
        "IsFullyNumeric": true,
        "NumberingType": 0,
        "NumeralSystem": 0
      },
      "EndPage": {
        "$type": "SwissAcademic.PageNumber",
        "OriginalString": "105",
        "PrettyString": "105",
        "Number": 105,
        "IsFullyNumeric": true,
        "NumberingType": 0,
        "NumeralSystem": 0
      }
    },
    "Reference": {
      "$type": "SwissAcademic.Citavi.Reference",
      "Authors": [{"FirstName": "Michail", "LastName": "Bitzios", ...}],
      "Title": "Dissonance in the food traceability regulatory environment and food fraud",
      "Year": "[In press]",
      "ReferenceType": "Contribution",
      ...
    }
  }],
  "FormattedText": {
    "$id": "23",
    "Count": 3,
    "TextUnits": [
      {
        "FontStyle": {"Neutral": true},
        "ReadingOrder": 1,
        "Text": "Vgl. "
      },
      {
        "FontStyle": {"Italic": true},
        "ReadingOrder": 1,
        "Text": "Bitzios"
      },
      {
        "FontStyle": {"Neutral": true},
        "ReadingOrder": 1,
        "Text": " u. a.: Dissonance..., hier S. 100-105."
      }
    ]
  },
  "Tag": "CitaviPlaceholder#8db84158-666e-4120-9634-26973d6d5ad3",
  "Text": "Vgl. Bitzios u. a.: Dissonance..., hier S. 100-105.",
  "WAIVersion": "6.3.0.0"
}
```

Note that both JSON object and XML-serialized PageRange formats may be encountered depending on Citavi version. The `Reference.PageRange` (XML serialization in the reference metadata) represents the pages for the full reference item, while `Entries[].PageRange` (JSON object at entry level) represents citation-specific page locators.

**Important**: The `Prefix` field demonstrates that Citavi **does support citation prefixes**. The prefix text appears both in the structured `Prefix` field and as the first TextUnit in `FormattedText`. The `FormattedText.TextUnits` array shows how the citation is rendered with formatting (e.g., author names in italic), with the prefix as a separate text unit at the beginning.

All bibliographic information needed to generate citations is embedded directly in each citation field, so no external Citavi project file is required for extraction.

An older citation format uses `ADDIN CITAVI.PLACEHOLDER` with a UUID and data payload directly in `w:instrText` (without base64 encoding in `w:tag`):

```xml
<w:instrText>ADDIN CITAVI.PLACEHOLDER {UUID} {data}</w:instrText>
```

The bibliography uses `ADDIN CITAVI BIBLIOGRAPHY` or `ADDIN CITAVI.BIBLIOGRAPHY` (both spellings occur) in a `w:sdt`, with any bibliography data following the field instruction:

```xml
<w:sdt>
  <w:sdtContent>
    <w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText>ADDIN CITAVI BIBLIOGRAPHY ...</w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
    <w:r><w:t>... rendered bibliography ...</w:t></w:r>
    <w:r><w:fldChar w:fldCharType="end"/></w:r>
  </w:sdtContent>
</w:sdt>
```

---

### JabRef

JabRef has a LibreOffice/OpenOffice plugin for ODT integration. For Word/DOCX it has no plugin — it can only export source data into Word's own bibliography system.

**Citation item metadata**: JabRef's ODT integration does not store structured citation metadata. The reference mark name contains only the citation key, sequence number, and random ID. All citation formatting (including any page numbers, prefixes, or suffixes) is pre-rendered into the text content wrapped by the reference marks. Once inserted, locators and other metadata cannot be extracted or modified programmatically.

#### JabRef (ODT)

JabRef inserts citations as named reference marks wrapping the fully rendered citation text. The reference mark name has the format `JABREF_{citationKey} CID_{sequenceNumber} {randomId}`:

```xml
<text:reference-mark-start text:name="JABREF_Hooper_2012 CID_1 du6kcoxv"/>
L. Hooper et al., "Effects of chocolate, cocoa, and flavan-3-ols...", The American Journal of Clinical Nutrition 95.3 (2012), 740–51.
<text:reference-mark-end text:name="JABREF_Hooper_2012 CID_1 du6kcoxv"/>
```

The content inside the marks is the formatted citation text (rendered by JabRef using configurable `.jstyle` layout files), not raw bibliographic data. The citation key portion of the name uses underscores in place of spaces.

The bibliography is placed in a named `<text:section>` with `text:name="JR_bib"`, containing plain text paragraphs — no reference marks or structured data:

```xml
<text:section text:style-name="Sect1" text:name="JR_bib">
  <text:h text:style-name="Heading_20_2" text:outline-level="2">References</text:h>
  <text:p text:style-name="P2">1. Hooper L, Kay C, ... The American Journal of Clinical Nutrition 2012;95(3):740–751.</text:p>
  <text:p text:style-name="P2">2. Di Renzo GC, ... The Journal of Maternal-Fetal &amp; Neonatal Medicine 2012;25(10):1860–1867.</text:p>
</text:section>
```

#### JabRef (DOCX)

JabRef has no Word plugin and does not insert citations into DOCX files directly. It can export a standalone MS Office Bibliography XML file (namespace `http://schemas.microsoft.com/office/word/2004/10/bibliography`) which the user imports into Word's built-in source manager via "Manage Sources > Browse". Once imported, Word manages the citations itself using its native `CITATION` field — JabRef is no longer involved.

**Citation item metadata**: Since JabRef uses Word's native bibliography system, see the "DOCX native bibliography" section above for citation metadata capabilities.

```xml
<w:instrText xml:space="preserve"> CITATION Mor01 \l 1033 </w:instrText>
```

Where `Mor01` is the citation key (stored as `<b:Tag>` in the XML). Word stores the source data in `customXml/item1.xml` within the DOCX ZIP. The resulting DOCX contains no JabRef-specific markers.

---

### Summary

Two different things are summarized below:
- **Citation metadata support** describes what citation-level modifiers exist in the manager's storage format itself (not necessarily whether BiblioJSON extracts them today).
- **ODT inline/bibliography columns** describe ODT integration; "not supported by BiblioJSON" means `OdtCitationsParser` does not parse that manager, even if an external tool or other plugin could read it.

| Manager | DOCX inline | DOCX bibliography | ODT inline | ODT bibliography | Citation metadata support |
|---------|-------------|-------------------|------------|------------------|---------------------------|
| Zotero (standard) | `ADDIN ZOTERO_ITEM CSL_CITATION {json}` (inline JSON `itemData`) | `ADDIN ZOTERO_BIBL {json} CSL_BIBLIOGRAPHY` | reference mark: `ZOTERO_ITEM CSL_CITATION {json} RND<id>` | `<text:section text:name="ZOTERO_BIBL … CSL_BIBLIOGRAPHY …">` | **Full CSL support**: `locator`, `label`, `prefix`, `suffix`, `suppress-author`, `author-only` — extracted by BiblioJSON |
| Zotero (legacy local-only) | `ADDIN ZOTERO_ITEM {"citationItems":[{"uri":["http://zotero.org/users/local/…/items/…"]}]}` (no `itemData`) | `ADDIN ZOTERO_BIBL` rendered text | same CSL marks (ODT) | section as above | Local-library pointer only; BiblioJSON recognizes the DOCX field but emits **no entries**; consumer must keep rendered text |
| Mendeley Cite (current) | `w:sdt` with `w:tag="MENDELEY_CITATION_v3_{base64json}"` | `w:sdt` with `MENDELEY_BIBLIOGRAPHY` tag (versioned `_v3_` or unversioned) | not supported | not supported | **CSL-based**: `suppress-author`, `author-only`, `composite`; `locator`, `label`, `prefix`, `suffix` extracted when present. `sdtBibliography` currently matches only `_v3_` tags |
| Mendeley Desktop (legacy) | `ADDIN CSL_CITATION {json}` (or `CSL_CITATION`) | `ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY` | reference mark: `CSL_CITATION {json}` | reference mark: `CSL_BIBLIOGRAPHY` | **Full CSL support**: same as Zotero; `fieldBibliography` matches Mendeley bibliography field |
| EndNote | `ADDIN EN.CITE`: inline XML (`<record>` or older `<MDL>`), or `w:fldData` with nested `EN.CITE.DATA` | `ADDIN EN.REFLIST` (multi-paragraph rendered text) | `{Author, Year #RecordNum}` plain text only | static text | **Format supports** `<Prefix>`, `<Suffix>`, `<Pages>`, `AuthorYear="1"`; BiblioJSON extracts these. ODT placeholders create stub entries (no full record data) |
| Citavi | `w:sdt` with `w:tag="CitaviPlaceholder#…"` wrapping `ADDIN CitaviPlaceholder{base64}` (older inline `ADDIN CitaviPlaceholder` also detected) | `w:sdt` wrapping `ADDIN CITAVI BIBLIOGRAPHY` / `ADDIN CITAVI.BIBLIOGRAPHY` | not supported | not supported | **Format supports** `Prefix`, `PageRange` (incl. `NumberingType`/`NumeralSystem`); BiblioJSON extracts `prefix` and `locator` (label mapping inferred for non-zero `NumberingType` values) when embedded `Reference` objects exist |
| Reference Manager (`REFMGR.CITE`) | `ADDIN REFMGR.CITE` with `<Refman><Cite><MDL>…` XML in `w:fldData` or inline | `ADDIN REFMGR.REFLIST` (rendered field; classified with `format: "endnote"`) | not supported by BiblioJSON | not supported by BiblioJSON | Bibliographic `<MDL>` fields mapped to entries; **BiblioJSON currently returns only `entry_key` in citation metadata** (no prefix/locator/suffix extraction) |
| Legacy Reference Manager (`REFMAN`) | Nested binary `ADDIN REFMAN` inside `QUOTE` fields: local DB path, record ids and short labels | Rendered reference list text (no parsed XML records) | not supported by BiblioJSON | not supported by BiblioJSON | Binary pointer format; **not currently supported by BiblioJSON** (`isCitation: false`); consumer must preserve rendered text |
| Bibus | `ADDIN BibusRef<Id>…</Id><Identifier>…` sibling XML tags in `instrText` | `ADDIN BibusBiblio…` (detected by `fieldBibliography` as `bibus`; rendered text) | not supported by BiblioJSON | not supported by BiblioJSON | Full bibliographic tags; **no per-citation locator/prefix extraction** in BiblioJSON (`CitationRanges` not mapped) |
| RefWorks Write-N-Cite | `ADDIN RW.CITE{{id Author Year; …}}` (numeric or `doc:` ids; may omit `separate`) | `ADDIN RW.BIB` rendered reference list | not supported by BiblioJSON | not supported by BiblioJSON | **Field carries only id/author/year** (+ optional `, p.…` locator): BiblioJSON creates partial entries (`author`/`date`/`locator` only); full metadata is only in rendered `RW.BIB` text |
| Bookends (`BEC`) | `ADDIN BEC{Author, Year, Journal, Vol, Pages; …}` and shorthand variants | `ADDIN BB` wrappers / rendered reference text (not classified by `fieldBibliography`) | not supported by BiblioJSON | not supported by BiblioJSON | **Field carries shorthand only**: BiblioJSON creates partial entries (author/year/journal/pages) and extracts `\…\` backslash locators; no titles, no `ADDIN BB` full-entry parsing |
| JabRef | no Word plugin of its own; exports to Word native `CITATION key` + MS Office Bibliography XML | `customXml/item1.xml` sources + `BIBLIOGRAPHY` field (Word native) | reference mark: `JABREF_{key} CID_{n} {id}` (wraps rendered text) | `<text:section text:name="JR_bib">` plain text | **ODT format**: pre-rendered text only in marks; BiblioJSON emits a stub `misc` entry by citation key. **DOCX**: uses Word native parser |
| Word native | `CITATION key \l locale` | `BIBLIOGRAPHY` field; sources in `customXml/item1.xml` | not applicable | not applicable | **Very limited**: locale switch `\l`; `\s`, `\y`, `\n` switches not fully characterized; BiblioJSON resolves sources from `sourcesXml` |
| LibreOffice native | not applicable | not applicable | `<text:bibliography-mark>` with data as attributes | `<text:bibliography>` element | **Format**: no citation-level modifier support (all metadata in element attributes) |

Additional helper-coverage caveats for consumers:
- `fieldBibliography()` recognizes a specific list of prefixes (see table above), not every bibliography marker an add-in can emit (for example Bookends `ADDIN BB`, Citavi's `ADDIN CITAVI BIBLIOGRAPHY` fields, or unversioned `MENDELEY_BIBLIOGRAPHY` SDT tags). A `false` result from `fieldBibliography`/`sdtBibliography` means only "not one of the markers this helper recognizes", **not** "no content to preserve".
- BiblioJSON `parse()` returns only entries created from structured citation payloads plus (for Word native) `sourcesXml` and (for ODT) native attributes or stub entries. It never copies rendered reference-list paragraphs into `BibDB`. When document fidelity matters, keep rendered field display and bibliography text alongside the structured citations.

---

## References and Further Reading

### CSL Specification

For detailed information about CSL cite-item properties and their usage:

- **CSL 1.0.2 Specification - Cite-Items**: [https://docs.citationstyles.org/en/stable/specification.html#cite-items](https://docs.citationstyles.org/en/stable/specification.html#cite-items)
  - Defines `locator`, `label`, `prefix`, `suffix`, `suppress-author`, `author-only`, and other cite-item fields
  - Lists valid locator types in Appendix II - Locators
  
- **citeproc-js Documentation - CSL-JSON**: [https://citeproc-js.readthedocs.io/en/latest/csl-json/markup.html](https://citeproc-js.readthedocs.io/en/latest/csl-json/markup.html)
  - Practical guide to CSL-JSON citation and cite-item structure
  - Explains the distinction between items, citations, and cite-items

### Citation Manager Documentation

- **Zotero Word Processor Integration**: [https://www.zotero.org/support/word_processor_integration](https://www.zotero.org/support/word_processor_integration)
- **Mendeley Support**: [https://www.mendeley.com/guides](https://www.mendeley.com/guides)
- **EndNote Support**: [https://endnote.com/support/](https://endnote.com/support/)
- **Citavi Support**: [https://www.citavi.com/en/support](https://www.citavi.com/en/support)
- **JabRef OpenOffice/LibreOffice Integration**: [https://docs.jabref.org/cite/openofficeintegration](https://docs.jabref.org/cite/openofficeintegration)
- **Bookends (Sonny Software)**: [https://www.sonnysoftware.com/](https://www.sonnysoftware.com/)
  - Bookends users' forum examples document `ADDIN BEC` Word field code variants
- **EndNote / Reference Manager Community**: [https://community.endnote.com/](https://community.endnote.com/)
  - Historical Clarivate support discussions distinguish `ADDIN EN.CITE` from `ADDIN REFMGR.CITE` and document travelling-library behavior

### Related Projects and Tools

- **thomjur/docx-citavi-parser**: [https://github.com/thomjur/docx-citavi-parser](https://github.com/thomjur/docx-citavi-parser)
  - Go-based parser for extracting Citavi citations from DOCX files
  - Source of information about Citavi's `PageRange` metadata structure
  - Demonstrates practical extraction of citation keys and page numbers from Citavi's proprietary format

### Contributing

If you discover additional information about citation metadata storage in any of these formats, particularly:
- Word native citation field switches (`\s`, `\y`, `\n` and others)
- Citavi citation item metadata structure
- Other undocumented features

Please submit an issue or pull request to help improve this documentation.
