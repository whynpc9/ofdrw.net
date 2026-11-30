# Plan 037: agents can read the machine data an OFD (OFD-H) carries, through the CLI and a shipped skill

> **Executor instructions**: Follow this plan step by step. Run every
> verification command and confirm the expected result before moving to the
> next step. If anything in the "STOP conditions" section occurs, stop and
> report — do not improvise. When done, update the status row for this plan
> in `plans/plan-index.md`.
>
> **Drift check (run first)**: `git diff --stat 7ee0ecc..HEAD -- src/Ofdrw.Net.Cli src/Ofdrw.Net.Reader/Extraction src/Ofdrw.Net.Medical docs/content/reference/cli.md`
> Locate code by the quoted text, not by line number.

## Status

- **Priority**: P3 (feature)
- **Effort**: M–L
- **Risk**: LOW (new read-only commands and one additive flag; no existing output changes)
- **Depends on**: plans/030 (`TerminalText.Escape`), plans/036 (same CLI files)
- **Category**: direction
- **Planned at**: commit `7ee0ecc`, 2026-11-30

## Why this matters

GB/T 48666 OFD-H is meant to carry a record for people *and* its data for
machines: description metadata in `DocInfo`/`CustomDatas` (7.1(c), 7.3(a)(b)),
structured data as custom tags bound to page objects or as attachments
(7.1(d)(e), 7.3(c)), and machine-readable XML/JSON (7.5). The SDK already reads
all of it — `OfdDocumentPackage.Options.Metadata`, `Attachments`,
`PreservedEntries` (every package entry, budgeted by the reader) and page
objects with their `ObjectId` — but an agent driving the CLI only sees
attachments and flat text. There is no metadata command, no custom-tag
command, no way to tie a tag to the text it labels, no OFD-H assessment in the
CLI, and nothing that tells an agent which command to run first.

This plan adds read-only, JSON-first commands and a skill (`SKILL.md`) that is
versioned and shipped with the CLI tool.

## Current state

- `src/Ofdrw.Net.Cli/AttachmentsCommand.cs`: `attachments list --json`
  (schema `ofdrw-cli-attachments/1`) and `attachments extract --output <file>`
  (file only; atomic write).
- `src/Ofdrw.Net.Cli/Program.cs`: `extract-text` prints
  `OfdTextExtractor.Extract` (pages joined by `\f`, no object identity).
- `src/Ofdrw.Net.Cli/PreflightCommand.cs`: the precedent for a JSON report —
  `schema`, `input` with **file name only** (never the directory), bytes,
  sha256; exit codes 0 / 2 (Fail) / 3 (Unknown or incomplete).
- `src/Ofdrw.Net.Reader/Extraction/OfdTextExtractor.cs`: uses the internal
  `OfdPageDrawOrder.Placed` and `OfdTextRenderProjection.LogicalText`; the CLI
  cannot reach either.
- The reader models custom tags only for the two flat channels
  (`EMR`, `ofdrw-kv`, `OfdCustomTagChannels`); other schemas stay opaque but
  their bytes are in `PreservedEntries`.
- `Ofdrw.Net.Medical` (`MedicalAssessmentService.AssessAsync(stream, options)`)
  is not referenced by the CLI.

## Design

All new output is UTF-8 JSON with a `schema` string, written only to stdout
(or `--output`), with the input identified by file name, byte length and
sha256 — as `preflight` does. Nothing in this plan writes to an OFD.

1. **`ofdrw inspect <input.ofd> [--document N] [--json]`** — one-call map:
   `docType`, `isOfdH` (`DocType == "OFD-H"` exactly), `docBodies`,
   `selectedDocument`, `metadata` (DocInfo fields + all `CustomDatas` name/value
   pairs), `pages` (count + per-page id and size), `attachments` (as
   `attachments list` plus `sha256` and `machineReadable`: `xml`/`json`/null,
   detected by media type, format or name extension, then confirmed by a
   strict UTF-8 decode and a first non-whitespace `<`, `{` or `[`),
   `customTags` (index summary), `annotationsCount`, `signaturesCount`
   (count of entries named in the `Signatures.xml` list, unverified), and
   `next` — suggested follow-up command lines. Schema `ofdrw-cli-inspect/1`.
2. **`ofdrw tags <input.ofd> [--document N] [--json]`** — for each
   `Document/CustomTags` index and each `CustomTag` record: `typeId`,
   `nameSpace`, `fileLoc`, `schemaLoc`, resolved `payloadPath`, `present`,
   `bytes`, `payloadXml` (the raw text, capped at 1 MiB with
   `truncated: true`), the flat `values` for the two known channels, and
   `objectRefs`: every element whose local name is `ObjectRef`, with its
   `pageRef` attribute, the referenced object id, the resolved 1-based `page`
   and the referenced object's `text` (null when not a text object or not
   found, with `resolved: false`). Tags are never interpreted beyond that.
   Schema `ofdrw-cli-tags/1`. XML is parsed with DTDs prohibited.
3. **`ofdrw extract-text <input.ofd> --json [--include-templates] [--document N]`**
   — per page: `page`, `pageId`, `text` (same as today's page text) and
   `objects` (`id`, `text`, `x`, `y`, `layer`) in reading order. Backed by a
   new public `OfdTextExtractor.ExtractObjects(package, includeTemplates)`
   returning `OfdTextObjectText` records, built from the same placed elements
   as `ExtractPages`. Without `--json`, output is unchanged. Schema
   `ofdrw-cli-text/1`.
4. **`ofdrw attachments extract … --output -`** — write the payload to
   standard output as raw bytes (no success notification on stdout).
5. **`ofdrw medical assess <input.ofd> [--json] [--output report.json]
   [--patient-field NAME --file-type-field NAME --secret-level-field NAME |
   --no-metadata-mapping]`** — runs `MedicalAssessmentService`; JSON envelope
   as `preflight` with `report` serialized from `MedicalAssessmentReport`.
   Exit codes as `preflight`: 2 when `StandardOutcome` is Fail, 3 otherwise
   (the standard outcome is never Pass), 3 when execution is not Complete.
   The CLI gains a reference to `Ofdrw.Net.Medical`.
6. **Skill** — `src/Ofdrw.Net.Cli/Skills/ofd-data/SKILL.md`, embedded in the
   CLI assembly. `ofdrw agent-skill` prints it; `ofdrw agent-skill --install
   <skills-dir>` writes `<skills-dir>/ofd-data/SKILL.md` atomically (refuses to
   overwrite a different file unless `--force`). The skill covers: when to use
   it; the workflow (`inspect` → tags/attachments as the preferred source →
   `extract-text --json` → cross-check tag values against the referenced page
   text); JSON fields; exit codes; how to read `medical assess` (never Pass,
   partially decidable clauses); and a **patient-data rule** — OFD-H content
   is medical record data; do not send it to external services or quote more
   than the task needs without the user's explicit consent.

## Steps

1. Reader: add `OfdTextObjectText` and `OfdTextExtractor.ExtractObjects`.
   Test in `tests/Ofdrw.Net.Packaging.Tests` or the existing reader tests:
   concatenating object text per page equals `ExtractPages` output modulo
   line breaks, and ids match the source `TextObject/@ID`.
2. CLI: `inspect`, `tags`, `extract-text --json`, `attachments extract
   --output -`, `medical assess`, `agent-skill`. Register in `RunAsync`'s
   command list and `PrintHelp`. Escape any file-derived text printed in human
   mode with `TerminalText.Escape`; JSON output carries raw values.
3. Tests in `tests/Ofdrw.Net.Cli.Tests/AgentDataCliTests.cs`: one OFD-H fixture
   built in-test (Layout + `MedicalDocumentProfile.Apply`, a JSON attachment,
   and a third-party custom tag whose payload has `ObjectRef` to a real text
   object plus one dangling ref). Assert: inspect fields and `isOfdH`; tag
   ref resolution (resolved and unresolved); text JSON ids; attachment bytes
   to stdout; medical exit code and schema; ordinary OFD reports
   `isOfdH: false`; skill install refuses overwrite. One test per behaviour.
4. Docs: `docs/content/guides/agent-data-access.md` (title frontmatter), a
   section in `docs/content/reference/cli.md`, link from
   `docs/content/guides/medical-ofd-h.md`. Mark new commands as "main / not
   yet released".
5. Verification: build and run `Ofdrw.Net.Cli.Tests`,
   `Ofdrw.Net.Medical.Tests`, and the reader test project; run the new
   commands on a generated OFD-H file by hand and read the JSON; run
   `python3 scripts/check-repository-storage.py` after staging. If the docs
   site toolchain is available, run `npm ci && npm run build && npm run
   typecheck && npm run check` in `docs/site/`.

No rendering, layout or conversion code changes, so the visual-acceptance
gate does not apply; say so in the report.

## STOP conditions

- `ExtractObjects` cannot reproduce `ExtractPages` text without changing it.
- Serializing `MedicalAssessmentReport` with `System.Text.Json` fails or leaks
  absolute paths.
- Any existing CLI test changes outcome.

## Out of scope

- Interpreting institution-specific tag schemas; MCP server (can wrap these
  commands later); writing or editing tags/metadata; signature verification
  in `inspect` (use `verify-signatures`).
