# Fidelity corpus

About 580 real `.docx`, `.xlsx` and `.pptx` files from [Apache POI](https://github.com/apache/poi)'s
test data (Apache-2.0), pinned to one commit in `scripts/fetch-corpus.mjs`. They are downloaded to
`.cache/` (not committed).

`npm run corpus` opens every file with the same code the apps use, saves it without edits, reopens
it and compares the content. Each file ends up as:

| Outcome    | Meaning                                                                  |
| ---------- | ------------------------------------------------------------------------ |
| `ok`       | Opened, saved and reopened with the same content                         |
| `rejected` | Refused with a clear error (encrypted, legacy, malformed or a fuzz case) |
| `changed`  | Opened and saved, but some content differs after reopening               |
| `crash`    | An unexpected exception (a bug)                                          |

`baseline.json` records each file's outcome. CI fails when any file does worse than its
baseline; after a fix, `npm run corpus:update` records the improvement.
