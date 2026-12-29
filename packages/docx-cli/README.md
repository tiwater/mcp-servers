# tiwater-docx

`tiwater-docx` provides technical DOCX observation, native Open XML mutation,
normalization, comparison, and package validation. It does not own business
mappings, template migration, workflow decisions, or delivery status.

The Agent-facing surface is the published Office MCP. The CLI exposes the same
provider behavior for diagnostics and package integration; it is not a second
workflow protocol.

## Observation

```bash
tiwater-docx inspect input.docx --json
tiwater-docx docx_list_objects request.json
tiwater-docx docx_read_object request.json
tiwater-docx export-json input.docx output.json
tiwater-docx compare old.docx new.docx --json
```

`docx_find_literal` remains a CLI diagnostic for a human who already knows the
exact document and scope. It is not published to Agents because text occurrence
does not establish document identity or source selection.

Inspection reports current package, story, paragraph, run, table, row, cell,
field, drawing, font, flow, and formatting facts. Complete JSON can be written
to an artifact path by the Office MCP.

Table reads expose the direct run properties `color` and `underline` on each
paragraph text node. Missing properties are null. Theme colors carry a
`theme:` prefix. An underline element without a value reports `unspecified`.
These observations do not resolve inherited document styles.

Reading a technically recognized image-based checkbox drawing reports its
current `checked` state. Unsupported drawings omit that property.

## Native object mutation

`docx_set_text` accepts an optional `outlineLevel` on paragraph targets: 0–8 are
heading levels and 9 is body text. Omitting it preserves the existing setting.
The receipt and fresh inspection expose the direct outline level. Other target
kinds reject this option before writing.

```bash
tiwater-docx docx_replace_content_from_source request.json
tiwater-docx docx_set_text request.json
tiwater-docx docx_delete_comments request.json
tiwater-docx docx_set_paragraph_pagination request.json
tiwater-docx docx_set_layout request.json
tiwater-docx docx_set_drawing_checkbox_state request.json
tiwater-docx docx_copy_section_header_footer_references request.json
tiwater-docx docx_set_table request.json
tiwater-docx docx_insert_objects request.json
tiwater-docx docx_delete_object request.json
tiwater-docx docx_insert_table_columns request.json
tiwater-docx docx_delete_table_columns request.json
tiwater-docx docx_merge_cells request.json
tiwater-docx docx_split_cells request.json
tiwater-docx docx_apply_font_policy request.json
tiwater-docx docx_apply_toc_style_policy request.json
tiwater-docx normalize-openxml input.docx output.docx
tiwater-docx strip-direct-formatting input.docx output.docx
tiwater-docx replace-style-ids input.docx output.docx style-map.json
```

Each `docx_*` mutation command consumes the matching provider-owned request
contract from `contracts/mcp-input/`. The provider resolves the supplied OpenXML
part and native path and enforces only executable OpenXML constraints; callers
own the selected objects and values. After structural mutation, re-list the
changed parent when its child paths are needed again.

### `docx_copy_section_header_footer_references`

Purpose: Copy selected native header and footer references from one current DOCX
section to another section in the same document.

Consumes: One current DOCX and one or more explicit source/target section-index
pairs with selected `header` or `footer` stories and `default`, `even`, or
`first` types.

Produces: One atomically updated DOCX and a typed receipt containing before and
after references for every selected target section.

Use when: Current section evidence establishes that a target section must use
the same selected header/footer content as another current section.

Do not use for: Selecting sections, editing header/footer content, changing
margins or first-page/odd-even options, deciding layout requirements, or
applying scenario-specific policy.

Usage: `tiwater-docx docx_copy_section_header_footer_references <request.json>`

## Validation

```bash
tiwater-docx validate-openxml input.docx
tiwater-docx validate-font-policy input.docx policy.json
tiwater-docx validate-toc-style-policy input.docx false 2
tiwater-docx validate-toc-style-policy input.docx false 2 toc-style-levels.json
```

The optional TOC style-level map uses current TOC entry paragraph style IDs as
keys and displayed one-based levels as values. When supplied, it must cover
every current TOC entry style and may not contain unused styles.

These commands prove technical package or requested property conditions only.
They do not determine whether document content is correct for a business task.

## Discovery

```bash
tiwater-docx --list-tools
tiwater-docx --describe-tool
tiwater-docx <command> --help
```

The provider tool list contains technical commands only. The Office MCP adapter
must expose the same provider-owned operations without adding business fields.

### Native story paragraph layout (CLI)

`tiwater-docx docx_read_story_layout <input.docx>` returns section widths and
current header/footer paragraph addresses, display text, field instructions and
direct layout properties. `docx_set_story_layout <request.json>` applies explicit
caller-selected paragraph changes: `paragraph`, `expectedText`,
`rightInsetFraction` (0–0.2) and `trimLeadingWhitespace`. The request also names
`input`, `output` and a fresh `receiptOutput`. It sets right alignment and derives
the right inset from the consuming sections’ usable page width. Body content,
field instructions and run formatting are preserved; table paragraphs are
rejected. This capability does not select business targets or change margins.

### Native layout

`docx_set_layout` accepts current native addresses from the document reader.
Each change has one unique `target`. A paragraph supports `alignment`
(left, center or right), six-digit RGB `color` for existing runs and
`horizontalInsetChars` in hundredths of a character on both sides.
A table row supports `autoHeight` to remove explicit height and
`repeatHeader` to repeat a header. A cell supports `bottomBorder`
for a black half-point rule. These switches accept true only.
The tool verifies the saved layout before committing. It does not select
targets, edit text or infer how many lines will fit in a rendered cell.
