# word-mcp-live-fixes

Two small fixes for [word-mcp-live](https://github.com/ykarapazar/word-mcp-live) 1.6.22, the MCP server that lets an AI assistant edit a Word document that is open on Windows:

1. `word_live_insert_paragraphs` with `target_text` no longer reads every paragraph of the document to find its target. It uses Word's own Find, which is about 40 times faster on the 80-page test document described below.
2. `word_live_find_text` no longer returns the same hit over and over when the search term occurs in a table or in the table of contents.

Everything else in word-mcp-live is untouched.

## Credits

This is a patch on someone else's work and would not exist without it.

- **[word-mcp-live](https://github.com/ykarapazar/word-mcp-live)** by Yüce Karapazar (MIT), the project this patch applies to.
- **[Office-Word-MCP-Server](https://github.com/GongRzhe/Office-Word-MCP-Server)** by GongRzhe (MIT), the project word-mcp-live is based on.

This repository is not affiliated with either author. The original copyright notices are kept in [LICENSE](LICENSE); the patch itself is released under the same MIT license. The intention is to offer these two fixes upstream as a pull request.

## What changed

| File | Change |
| --- | --- |
| `tools/live_tools.py` | New helper `_find_paragraph_with_text`. `word_live_insert_paragraphs` calls it instead of looping over all paragraphs. |
| `tools/live_read_tools.py` | New helpers `_iter_hits`, `_table_hits`, `_find_in`, `_field_spans`. `word_live_find_text` uses them instead of a single `Find` loop. The result may contain a `notes` field. |

The full diff is in [patches/word-mcp-live-1.6.22-fixes.patch](patches/word-mcp-live-1.6.22-fixes.patch) (about 200 lines).

### Behaviour

- **Insert by `target_text`**: still the first paragraph that contains the text, still case-sensitive. Word's Find cannot take text longer than 255 characters or text with `^` codes, so those cases fall back to the previous scan. Output of the call is identical to 1.6.22 (checked in `benchmarks/verify.py`).
- **Find**: when Word's Find, started inside a table, keeps returning the first hit of that table, the table is searched cell by cell. Hits inside a field such as the table of contents are reported as one hit, and the response says so in `notes`.

## Measured difference

Measured on one machine, with a synthetic test document: 1,554 paragraphs, 80 pages, 496 tracked changes, one table and a table of contents. Windows 11 (build 10.0.26200), Word 16.0, Python 3.14, median of 2 runs. The document was created in a separate invisible Word instance, so no existing document was touched. Numbers will differ on your machine and document; the shape of the result is what matters.

**Stock 1.6.22 compared to 1.6.22 with these fixes**

| Tool call | Stock 1.6.22 | With fixes |
| --- | --- | --- |
| `insert_paragraphs` by `target_text` (target near the end) | 5.45 s | 0.13 s (about 42x faster) |
| `find_text` for a word in a table and the TOC, `max_results=60` | 60 hits returned, only 1 distinct, 1.64 s | 46 distinct hits, 2.80 s |
| `get_paragraph_format`, 50 paragraphs near the end | 3.10 s | 3.15 s (no change) |
| `get_page_text`, last page | 0.19 s | 0.20 s (no change) |
| `take_snapshot`, whole document | 0.045 s | 0.047 s (no change) |

`find_text` takes longer with the fix because it now does the work: stock 1.6.22 stops quickly but returns one hit repeated 60 times.

Raw output: [benchmarks/results/](benchmarks/results/).

### History: 1.6.21

These fixes started as a larger patch on 1.6.21. Most of that patch (reading paragraphs in linear instead of quadratic time, running Word calls on a dedicated thread) was shipped by upstream in 1.6.22, so it is not part of this repository. For the record, the same test document on 1.6.21:

| Tool call | Stock 1.6.21 | 1.6.21 with the old patch |
| --- | --- | --- |
| `get_page_text`, last page | 38.4 s | 0.21 s |
| `insert_paragraphs` by `target_text` | 38.0 s | 0.13 s |
| `take_snapshot`, whole document | 41.5 s | 7.2 s |

If you are on 1.6.21, upgrade to 1.6.22 first. Note that on `take_snapshot` 1.6.22 is faster than that old patch.

## Install

Requires word-mcp-live **1.6.22** on Windows with Microsoft Word.

```bash
pip install word-mcp-live==1.6.22
python apply_patch.py
```

Run `apply_patch.py` with the same Python environment that runs the MCP server (for example the virtual environment of your MCP client), then restart the client. Useful options:

```bash
python apply_patch.py --check          # report only, change nothing
python apply_patch.py --revert         # restore the original files
python apply_patch.py --target DIR     # a specific word_document_server directory
```

The script replaces two files, checks each against the SHA-256 of the file shipped in 1.6.22 and refuses any other version. Originals are kept in `.word-mcp-live-fixes-backup/` inside the package, so `--revert` always works. A new release of word-mcp-live replaces the patched files; after upgrading, check whether the fixes are still needed.

If you prefer a plain patch: from inside the installed `word_document_server` directory run `patch -p1 < patches/word-mcp-live-1.6.22-fixes.patch`.

## Reproduce the measurements

[benchmarks/bench.py](benchmarks/bench.py) builds the test document in its own Word process and times the tool functions directly. Run it with the Windows Python that has `pywin32`, once per version you want to compare, with `PYTHONPATH` pointing at a directory that contains the `word_document_server` package:

```bat
set BENCH_REPS=2
set PYTHONPATH=C:\path\to\version-under-test
python benchmarks\bench.py my-label 1500
```

[benchmarks/verify.py](benchmarks/verify.py) checks the behaviour of both fixes (fallback for long text, case sensitivity, hits in tables and the TOC, `max_results`).

## Limits

- Windows and Microsoft Word only, like the tools it patches.
- Only word-mcp-live 1.6.22 is supported. The patch is hash-checked and will not apply to other versions.
- The benchmark is a synthetic document on a single machine, not a statistical study.
