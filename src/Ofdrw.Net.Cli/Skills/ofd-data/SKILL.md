---
name: ofd-data
description: Read the machine data inside OFD files, including GB/T 48666 OFD-H electronic medical records, with the `ofdrw` CLI. Covers document metadata (DocInfo/CustomDatas), custom tags bound to page text, XML/JSON attachments, page text with object IDs, and the OFD-H clause assessment. Use it whenever a task asks what an .ofd file says or contains, asks for fields such as a patient ID, diagnosis or document ID, asks to check an OFD-H record, or asks whether the structured data matches the visible pages.
---

# Reading OFD / OFD-H data with `ofdrw`

An OFD file carries a document for people (the pages) and, especially in
GB/T 48666 OFD-H, data for machines:

| Where | What it holds |
| --- | --- |
| `DocInfo` and `CustomDatas` | Document ID, title, author, creation time, keywords; OFD-H patient, file type and secrecy level |
| Custom tags (`Tags/`) | Structured fields. An `ObjectRef` points at the page object that shows the value |
| Attachments (`Attachs/`) | Structured XML/JSON, DICOM, audio, video, source documents |
| Page text | What a person sees |

All commands below are read-only. They need the `ofdrw` tool
(`dotnet tool install -g Ofdrw.Net.Cli`).

## Patient data

OFD-H files are medical records. Treat everything you read from them as
confidential patient data:

- Do not send file contents, extracted text, tag values or attachments to
  external services (web search, pastebins, other APIs) unless the user
  explicitly asks you to.
- Quote only the fields the task needs. Do not copy whole records into chat,
  commit messages, issues or logs.
- The JSON reports name the input by file name only. Keep it that way when
  you pass them on.

## Workflow

1. **Map the file first.**

   ```sh
   ofdrw inspect record.ofd --json
   ```

   Read `docType` and `isOfdH`, the `metadata` block (including
   `customData` name/value pairs), `pageCount`, `attachments` (look at
   `machineReadable`: `"xml"`, `"json"` or `null`), `customTags`,
   `signatureCount`, and `next`, which lists the commands worth running for
   this file (`<input>` stands for the path).

   A file with several documents reports `docBodies` > 1. Add
   `--document N` (1-based) to every command to pick one.

2. **Prefer structured sources over page text.** Look for the answer in this
   order: metadata, then custom tags, then XML/JSON attachments. Use page text
   last. Page text is laid out for reading, so its line order can split or
   merge fields.

   ```sh
   ofdrw tags record.ofd --json
   ofdrw attachments extract record.ofd --id 3 --output - | jq .
   ```

   `tags` returns every custom tag index record, in any schema:
   - `payloadXml`: the tag file as XML text, capped at 1 MiB, with
     `truncated` set when it was cut.
   - `objectRefs`: each `ObjectRef`, with the element path in the payload
     (`tag`), the `page`, the `objectId` and the `text` the page shows for
     that object. `resolved` is `false` when the object is missing or is not
     text.
   - `keyValues`: the flat key/value tags this SDK writes.

   Tag schemas are institution-specific, so read `payloadXml` and its element
   names rather than expecting fixed field names.

3. **Read page text with object identity when you need it.**

   ```sh
   ofdrw extract-text record.ofd --json
   ```

   Each page has `text` (the same text as plain `extract-text`) and `objects`
   (`id`, `text`, `x`, `y` in millimetres, `layer`). The object `id` values
   are the ones `ObjectRef` uses.

4. **Cross-check when it matters.** GB/T 48666 7.3(c) expects structured
   data to agree with the pages. For each `objectRefs` entry, compare the
   tag's value in `payloadXml` with the `text`. Report mismatches and
   unresolved references; do not silently prefer one source.

5. **OFD-H conformance, when asked.**

   ```sh
   ofdrw medical assess record.ofd --json
   ```

   Read `summary` first: `declaration`, `standardOutcome`, `failedClauses`,
   `failedInheritedArchivalClauses` (GB/T 42133 archival clauses that OFD-H
   inherits; one of these failing alone makes the outcome Fail),
   `passedClauses`, `uncheckedClauses`. The full per-clause detail is in
   `report.clauses[].observations[]` (`ruleId`, `reasonCode`, `evidence`).

   - `standardOutcome` is only ever `Fail` or `Unknown`, never `Pass`. Many
     clauses need evidence from outside the file (process, reader software,
     rendering fidelity). Never tell the user a file "is compliant". Say which
     clauses failed, which passed the checks that exist, and that the rest
     are unchecked.
   - A Pass on a `PartiallyDecidable` clause covers only what the rule checks.
   - Patient, file type and secrecy level have no standard field names. The
     default names are `EMR.PatientID`, `EMR.FileType` and `EMR.SecretLevel`.
     If the institution uses other names (see `inspect` → `customData`), pass
     `--patient-field`, `--file-type-field` and `--secret-level-field`. Pass
     `--no-metadata-mapping` to leave those items Unknown.

   Signatures: `inspect` only counts them. Run `ofdrw verify-signatures
   --input record.ofd` to check digests. Even then, certificate trust is
   not established.

## Exit codes

| Command | 0 | 1 | 2 | 3 |
| --- | --- | --- | --- | --- |
| `inspect`, `tags`, `extract-text`, `attachments` | success | error (message on stderr) | — | — |
| `medical assess` | — | error | some clause Fail | no Fail, but Unknown (normal for a good file) or assessment incomplete |

For `medical assess`, exit code 3 is the normal result for a well-formed
OFD-H file. It is not an error: read the JSON.

## Limits

- `tags` does not interpret tag schemas. It only follows `ObjectRef`.
- `machineReadable` means the bytes are strict UTF-8 and start like XML or
  JSON. It is not a schema validation.
- Text from scanned pages exists only if the producer added an OCR text
  layer.
- External attachments have no embedded bytes. `externalPath` names the
  location, and `extract` refuses them.
