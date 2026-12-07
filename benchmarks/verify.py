"""Behaviour check for insert_paragraphs(target_text) and find_text on a private Word instance."""
import asyncio, json, os, re, sys

label = sys.argv[1]
import word_document_server.core.word_com as wc
import word_document_server.tools.live_read_tools as lr
import word_document_server.tools.live_tools as lt

state = {}

def private_app():
    if "app" not in state:
        import win32com.client
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        state["app"] = app
    return state["app"]

wc.get_word_app = private_app
N = 400
LONG = "Lange alinea " + "x" * 300 + " einde"

def build():
    app = private_app()
    doc = app.Documents.Add()
    parts = []
    for i in range(1, N + 1):
        parts.append(f"Hoofdstuk {i // 100 + 1} titel" if i % 100 == 1 else f"Gewone alinea {i} met tekst.")
    parts[N - 6] = "ZEBRA marker paragraaf"
    parts[N - 20] = LONG
    doc.Content.Text = "\r".join(parts)
    for i in range(1, N + 1, 100):
        doc.Paragraphs(i).Style = doc.Styles(-2)
    table = doc.Tables.Add(doc.Paragraphs(N // 2).Range, 4, 2)
    for r in range(1, 5):
        for c in range(1, 3):
            table.Cell(r, c).Range.Text = f"Hoofdstuk cel {r}.{c}"
    doc.TablesOfContents.Add(doc.Range(0, 0), UseHeadingStyles=True, UpperHeadingLevel=1, LowerHeadingLevel=1)
    return doc

def para_texts(doc):
    return [p.Range.Text.rstrip("\r\x07") for p in doc.Paragraphs]

def call(fn, **kw):
    return json.loads(asyncio.run(fn(filename=state["name"], **kw)))

out = {"label": label}
try:
    doc = build()
    state["name"] = doc.Name

    before = para_texts(doc)
    z = next(i for i, t in enumerate(before) if t.startswith("ZEBRA"))
    r = call(lt.word_live_insert_paragraphs, paragraphs=["bench-short"], target_text="ZEBRA marker", position="after")
    after = para_texts(doc)
    out["insert_short_ok"] = after[z] == before[z] and any("bench-short" in t for t in after[z + 1:z + 3]) and len(after) == len(before) + 1
    out["insert_short_around"] = after[z:z + 3]

    lg = next(i for i, t in enumerate(after) if t.startswith("Lange alinea"))
    r = call(lt.word_live_insert_paragraphs, paragraphs=["bench-long"], target_text=LONG[:290], position="before")
    after2 = para_texts(doc)
    out["insert_long_fallback_ok"] = after2[lg] == "bench-long" and after2[lg + 1].startswith("Lange alinea")

    r = call(lt.word_live_insert_paragraphs, paragraphs=["x"], target_text="BESTAAT NIET")
    out["insert_missing_error"] = "No paragraph found" in r.get("error", "")

    r = call(lt.word_live_insert_paragraphs, paragraphs=["bench-case"], target_text="zebra marker", position="after")
    out["insert_is_case_sensitive"] = "No paragraph found" in r.get("error", "")

    r = call(lr.word_live_find_text, search_text="Hoofdstuk", max_results=500)
    starts = [m["start"] for m in r["matches"]]
    toc_text = doc.TablesOfContents(1).Range.Text
    body_text = doc.Content.Text
    expected_outside_toc = len(re.findall("hoofdstuk", body_text, flags=re.I)) - len(re.findall("hoofdstuk", toc_text, flags=re.I))
    out["find_hits"] = len(starts)
    out["find_distinct"] = len(set(starts))
    out["find_increasing"] = starts == sorted(starts)
    out["find_all_texts_ok"] = all(m["text"].lower() == "hoofdstuk" for m in r["matches"])
    out["find_expected_outside_toc"] = expected_outside_toc
    out["find_toc_hits_in_text"] = len(re.findall("hoofdstuk", toc_text, flags=re.I))
    out["find_notes"] = r.get("notes")

    r = call(lr.word_live_find_text, search_text="ZEBRA marker", max_results=5)
    out["find_plain_ok"] = r["match_count"] == 1
    r = call(lr.word_live_find_text, search_text="bestaat-niet-xyz", max_results=5)
    out["find_none_ok"] = r["match_count"] == 0
    r = call(lr.word_live_find_text, search_text="Hoofdstuk", max_results=3)
    out["find_max_results_ok"] = r["match_count"] == 3
finally:
    app = state.get("app")
    if app is not None:
        app.Quit(SaveChanges=0)
print(json.dumps(out), flush=True)
