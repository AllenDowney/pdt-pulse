"""Build the Household Pulse Survey records: one release per cycle (week01-week63, cycle01-cycle09).

Usage:
    python build/build_records.py        (make build; needs the PublicDataToolkit library)

Reads build/slice.yaml, dataset.yaml (the releases, in order) and each cycle's data dictionary,
which is inside its CSV zip in data/raw/. Writes metadata/releases/<release>/{puf,repwgt}/
variables.jsonl, metadata/groups.jsonl (empty), metadata/links.jsonl and build/report.md.

Where each field comes from (STANDARD.md §3):
- label, description, question text, universe, notes, values: the cycle's data dictionary
  (Description, Question Wording, Values, Universe, Internal Notes). Text is copied with Excel's
  escaped carriage returns and line breaks removed (rule hps_strip_x000d).
- which codes are valid: the dictionary's Range ("1:4"). Codes the Values list outside the
  Range (-99, -88) are missing; their types are by rule hps_missing_types, from the label.
  A Range that spans values rather than codes (a birth year, "1:40" people) is a valid_range.
- measure, variable_type, role: build/slice.yaml (hand), by kind; a dictionary entry whose question
  number says "Recode of" is a recode.
- the replicate weights PWEIGHT1-80 have no records: dataset.yaml's design.replicates names
  them, and the data files carry them as plain columns (PublicDataToolkit Task 55 follow-up).
  The repwgt table's records are its key, SCRAM, and WEEK or CYCLE where the cycle has them.
- imputed: rule hps_allocation_flag, where the cycle's dictionary has an allocation flag for the variable
  (AEDUC, "Educational attainment allocation flag", values "1) Imputed 2) Not imputed", for EEDUC). The flags
  themselves aren't in the slice.
- links between consecutive cycles: rule hps_same_name_same_dictionary (0.2: `range_changed` when
  only the valid range moves), or Census's user notes where they state a change (slice.yaml
  `documented_changes`), with the quote as `evidence`.
"""

import json
import re
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(Path(__file__).resolve().parent))
try:
    from pdt.compare import compare_text, is_change
    from pdt.release import data_source
except ImportError:
    sys.exit("Needs the PublicDataToolkit library on PYTHONPATH (make build sets it).")
import hps  # noqa: E402

META = ROOT / "metadata"
DATASET = "pulse"
RULES = {"strip": ("hps_strip_x000d", "0.1"), "missing": ("hps_missing_types", "0.1"),
         "links": ("hps_same_name", "0.3"), "universe": ("hps_universe_plain", "0.1"),
         "imputed": ("hps_allocation_flag", "0.1")}
KIND_WORDS = {"id": "the respondent's identifier", "wave": "the week or cycle number",
              "geo": "a geographic code Census assigned", "weight": "a survey weight",
              "demographic": "an answer to a demographic question", "item": "an answer to a question"}


def mark_imputed(records, book, source):
    """Rule hps_allocation_flag: `imputed: true` on a variable the cycle's dictionary gives an allocation flag.
    A flag is named A plus the variable's name without its first letter (AEDUC for EEDUC, ARACE for RRACE)."""
    rule, version = RULES["imputed"]
    flags = {n[1:]: (n, e) for n, e in book.items()
             if n.startswith("A") and (e.get("description") or "").lower().endswith("allocation flag")}
    for rec in records:
        hit = flags.get(rec["name"][1:])
        if not hit:
            continue
        flag, e = hit
        rec["imputed"] = True
        rec["provenance"]["fields"]["imputed"] = {
            "origin": "rule", "rule": rule, "rule_version": version, "source": source,
            "location": f"{e['file']}, row {e['row']}",
            "note": f"The dictionary's {flag}, \"{e['description']}\", has the values Imputed and Not imputed"
                    + (f"; its note: \"{e['notes'].rstrip('. ')}\"" if e.get("notes") else "") + "."}


def plain_universe(text):
    """Rule hps_universe_plain: Census's universe text in plain words ("All persons born before 2003",
    "TBIRTH_YEAR<=2006")."""
    t = " ".join((text or "").split())
    if t.lower() == "all persons":
        return "Every respondent"
    m = re.fullmatch(r"All person'?s born before (\d{4})", t, re.I)
    if m:
        return f"Respondents born before {m.group(1)}"
    m = re.fullmatch(r"TBIRTH_YEAR\s*<=\s*(\d{4})", t)
    if m:
        return f"Respondents born in {m.group(1)} or earlier"
    return None
# Missing types by the dictionary's label (rule hps_missing_types).
TYPES = {"question seen but category not selected": ["skipped"], "missing / did not report": ["no_answer"]}


def jsonl(path, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        for r in rows:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")


def types_of(label):
    return TYPES.get(" ".join(label.lower().split()), ["unspecified"])


def strip_note():
    rule, version = RULES["strip"]
    return {"origin": "rule", "rule": rule, "rule_version": version,
            "note": "The dictionary's text with Excel's escaped carriage returns (_x000D_) and line breaks removed."}


# The roles were chosen by kind in Task 82 (slice.yaml's kinds), later than the rest of the slice.
ROLE_HAND = {"origin": "hand", "author": "Claude (PublicDataToolkit Task 82)", "date": "2026-12-02"}


def build_puf(release, wave, source, book, cfg, report, columns):
    hand = {"origin": "hand", "author": cfg["author"], "date": cfg["date"]}
    records = []
    for name, facts in cfg["puf"].items():
        e = book.get(name)
        if not e and name in columns:
            # In the data but not in the dictionary (CYCLE in 2024's cycles 1-4).
            kind = cfg["kinds"][facts["kind"]]
            records.append({"dataset": DATASET, "release": release, "table": "puf", "name": name,
                            "storage_type": "integer", "variable_type": kind["variable_type"],
                            **({"measure": kind["measure"]} if kind.get("measure") else {}),
                            "role": kind["role"],
                            "availability": [{"wave": wave}],
                            "provenance": {"record": {"origin": "data_file", "source": source,
                                                      "note": "A column of the PUF that the cycle's data dictionary "
                                                              "doesn't list."},
                                           "fields": {"variable_type": {**hand, "note": f"By kind ({facts['kind']})."},
                                                      "role": {**ROLE_HAND, "note": f"By kind ({facts['kind']})."}}}})
            report.append(f"- {release}: `{name}` is in the data but not in the dictionary")
            continue
        if not e:
            continue
        loc = f"{e['file']}, row {e['row']}"
        pub = {"origin": "publisher", "source": source, "location": loc}
        rec = {"dataset": DATASET, "release": release, "table": "puf", "name": name}
        fields = {}
        if e["description"]:
            rec["label"] = e["description"]
        if e["question"] and e["question"] != "-":
            rec["questions"] = [{"text": e["question"], **({"number": e["qnum"]} if e["qnum"] not in ("-", None) else {})}]
            fields["questions"] = {**pub, "note": strip_note()["note"]}
        if e["universe"]:
            rec["universe"] = e["universe"]
            plain = plain_universe(e["universe"])
            if plain:
                rule, version = RULES["universe"]
                rec["universe_plain"] = plain
                fields["universe_plain"] = {"origin": "rule", "rule": rule, "rule_version": version, "source": source,
                                            "note": "Census's universe in plain words: \"All persons\" is every "
                                                    "respondent; \"born before\" and \"TBIRTH_YEAR<=\" give the "
                                                    "birth years asked."}
        if e["notes"]:
            rec["notes"] = e["notes"]
        valid = hps.valid_codes(e["range"])
        values, ranges = [], []
        for code, label in e["values"]:
            if isinstance(code, str):                       # "1-10) number of people": a range, not a code
                ranges.append((code, label))
            elif valid is not None and code not in valid:
                rule, version = RULES["missing"]
                values.append({"code": code, "label": label, "kind": "missing", "missing_types": types_of(label),
                               "origin": {**pub, "note": f"Outside the dictionary's Range ({e['range']}). Types by "
                                                         f"rule {rule} {version}, from the label."}})
            else:
                values.append({"code": code, "label": label, "kind": "valid"})
        if columns.get(name) == "double" and facts["kind"] not in ("weight", "wave", "id"):
            # A SAS file (week 55): SAS's own missing value, ".", where the CSV files have -88
            # "Missing / Did not report"; the SAS dictionary lists no -88.
            values.append({"code": ".", "kind": "missing", "missing_types": ["unspecified"],
                           "origin": {"origin": "data_file", "source": source,
                                      "note": "SAS's missing value in the SAS file. The SAS dictionary doesn't list "
                                              "it, and gives no reason; the CSV files of other cycles have -88 "
                                              "'Missing / Did not report' instead."}})
        if values:
            rec["values"] = values
            fields["values"] = {**pub, "note": strip_note()["note"]}
        m = re.fullmatch(r"(-?\d+):(-?\d+)", e["range"] or "")
        if valid is None and m:
            rec["valid_range"] = {"min": int(m.group(1)), "max": int(m.group(2)),
                                  **({"note": e["notes"]} if e["notes"] and "code" in e["notes"].lower() else {})}
            fields["valid_range"] = {**pub, "note": f"The dictionary's Range, {e['range']}."}
            # TBIRTH_YEAR: Census's note says "Topcoded"; count_answers checks the data for the bottom code.
        elif ranges and valid:
            rec["valid_range"] = {"min": min(valid), "max": max(valid)}
            fields["valid_range"] = {**pub, "note": f"The dictionary's Range, {e['range']} ({ranges[0][1]})."}
        rec["storage_type"] = ("string" if facts["kind"] == "id" or columns.get(name) == "string"
                               else "float" if facts["kind"] == "weight" else "integer")
        kind = cfg["kinds"][facts["kind"]]
        rec["variable_type"] = kind["variable_type"]
        fields["variable_type"] = {**hand, "note": f"Chosen when the variables were selected: "
                                                  f"{KIND_WORDS[facts['kind']]}."}
        rec["role"] = kind["role"]
        fields["role"] = {**ROLE_HAND, "note": f"By kind: {KIND_WORDS[facts['kind']]}."}
        if (e["qnum"] or "").lower().startswith("recode of"):
            rec["variable_type"] = "recode"
            rec["role"] = "recode"
            fields["variable_type"] = {**pub, "note": f"The dictionary's question number: \"{e['qnum']}\"."}
            fields["role"] = dict(fields["variable_type"])
        if kind.get("measure"):
            rec["measure"] = kind["measure"]
            fields["measure"] = dict(fields["variable_type"])
        rec["availability"] = [{"wave": wave}]
        fields["availability"] = {"origin": "data_file", "source": source,
                                  "note": "n counts the respondents whose value isn't a missing-value code."}
        rec["source_location"] = {"source": source, "upstream_id": name}
        rec["provenance"] = {"record": pub, "fields": fields}
        records.append(rec)
    return records


def count_answers(release, records):
    """availability n: the respondents whose value isn't blank or a missing-value code, from Census's file."""
    sys.path.insert(0, str(ROOT / "scripts"))
    from build_data import read
    names = [r["name"] for r in records]
    got = read(release, "puf", names)
    if got is None:
        return
    frame = got[0]
    import pandas as pd
    for r in records:
        if r["name"] not in frame:
            continue
        missing = {v["code"] for v in r.get("values", []) if v["kind"] == "missing"}
        col = frame[r["name"]]
        num = pd.to_numeric(col, errors="coerce")
        text = col.astype(str).str.strip()
        blank = col.isna() | text.isin(["", ".", "nan", "None"])
        bad = blank | num.isin([c for c in missing if not isinstance(c, str)])
        r["availability"][0]["n"] = int((~bad).sum())
        if not blank.any() and any(v["code"] == "." for v in r.get("values", [])):
            # SAS's missing value is listed only where it occurs (week 55).
            r["values"] = [v for v in r["values"] if v["code"] != "."]
            if not r["values"]:
                del r["values"]
        vr = r.get("valid_range")
        if r["name"] == "TBIRTH_YEAR" and vr and "topcoded" in (vr.get("note") or "").lower():
            counts = num.value_counts()
            lo = int(num.min())
            first, second = int(counts.get(lo, 0)), int(counts.get(lo + 1, 0))
            if second and first >= 2 * second:
                vr["bottom_coded"] = True
                r["provenance"]["fields"]["valid_range"]["note"] += (
                    f" Census's note says \"topcoded\"; for a birth year the code is the earliest year, which stands "
                    f"for that year or earlier. In this release's data, {first:,} respondents have {lo} and "
                    f"{second:,} have {lo + 1}.")
    del frame


def build_repwgt(release, wave, source, book, cfg, puf_names):
    """The replicate-weight file's records: its key only. The replicate weights themselves are
    named by dataset.yaml's design.replicates and have no records."""
    hand = {"origin": "hand", "author": cfg["author"], "date": cfg["date"]}
    out = []
    for name in ["SCRAM"] + [n for n in ("WEEK", "CYCLE") if n in puf_names]:
        e = book.get(name, {})
        out.append({"dataset": DATASET, "release": release, "table": "repwgt", "name": name,
                    **({"label": e["description"]} if e.get("description") else {}),
                    "storage_type": "string" if name == "SCRAM" else "integer",
                    "variable_type": "administrative", "measure": "identifier",
                    "role": cfg["kinds"]["id" if name == "SCRAM" else "wave"]["role"],
                    "availability": [{"wave": wave}],
                    "provenance": {"record": {"origin": "publisher", "source": source},
                                   "fields": {"variable_type": hand, "measure": hand,
                                              "role": {**ROLE_HAND, "note": "By kind: "
                                                       + KIND_WORDS["id" if name == "SCRAM" else "wave"] + "."}}}})
    return out


def corrected_copies(release, records):
    """The records with metadata/corrections.jsonl applied (for comparing releases): a release is compared as
    corrected, so a publisher's error isn't reported as a change between releases."""
    import copy
    path = META / "corrections.jsonl"
    fixes = [json.loads(l) for l in path.read_text().splitlines() if l.strip()] if path.exists() else []
    out = []
    for r in records:
        r = copy.deepcopy(r)
        for c in fixes:
            t = c["target"]
            if t.get("name") == r["name"] and release in t.get("releases", [release]) and t.get("table", "puf") == r["table"]:
                *parents, last = t["field"].strip("/").split("/")
                node = r
                for k in parents:
                    node = node[int(k)] if isinstance(node, list) else node[k]
                node[last] = c["corrected"]
        out.append(r)
    return out


def links_between(old, new, recs_old, recs_new, cfg, sources):
    rule, version = RULES["links"]
    by_new = {r["name"]: r for r in recs_new}
    out, report = [], []
    documented = {(d["first"], v): d for d in cfg["documented_changes"] for v in d["variables"]}
    for r in recs_old:
        s = by_new.get(r["name"])
        if s is None:
            continue
        relations, notes = ["same_item"], []
        qa = (r.get("questions") or [{}])[0].get("text")
        qb = (s.get("questions") or [{}])[0].get("text")
        if is_change(compare_text(qa, qb)):
            relations.append("wording_changed")
            notes.append("question wording changed")
        va = {str(v["code"]): v.get("label") for v in r.get("values", [])}
        vb = {str(v["code"]): v.get("label") for v in s.get("values", [])}
        if set(va) != set(vb):
            relations.append("codes_changed")
            notes.append(f"codes in one cycle only: {sorted(set(va) ^ set(vb))}")
        ra = {k: v for k, v in (r.get("valid_range") or {}).items() if k != "note"}
        rb = {k: v for k, v in (s.get("valid_range") or {}).items() if k != "note"}
        if ra != rb:
            # The range or top code moved; every listed code keeps its meaning (STANDARD §5.2).
            relations.append("range_changed")
            notes.append(f"valid range {ra or None} -> {rb or None}")
        changed = [c for c in va if c in vb and is_change(compare_text(va[c], vb[c]))]
        if changed or is_change(compare_text(r.get("label"), s.get("label"))):
            relations.append("labels_changed")
            notes += [f"code {c} {va[c]!r} -> {vb[c]!r}" for c in changed]
            if is_change(compare_text(r.get("label"), s.get("label"))):
                notes.append(f"label {r.get('label')!r} -> {s.get('label')!r}")
        doc = documented.get((new, r["name"]))
        link = {"from": {"release": old, "table": "puf", "name": r["name"]},
                "to": {"release": new, "table": "puf", "name": r["name"]}}
        if doc:
            if doc["relation"] not in relations:
                report.append(f"- `{r['name']}` {old}->{new}: Census documents {doc['relation']}, "
                              "but the dictionaries don't show it")
                relations.append(doc["relation"])
            origin = {"origin": "publisher", "source": doc["source"], "location": doc["location"]}
            link["evidence"] = [{"citation": f"U.S. Census Bureau, {sources[doc['source']]['title']}, {doc['location']}",
                                 "url": sources[doc["source"]]["url"], "quote": doc["quote"]}]
        else:
            origin = {"origin": "rule", "rule": rule, "rule_version": version, "source": s["provenance"]["record"]["source"],
                      "note": "Census keeps a variable's name from one week or cycle to the next but publishes no "
                              "crosswalk, so the rule links the variables with the same name in consecutive files and "
                              "compares their dictionary entries (question, codes and their labels, range, label); "
                              "every difference found is listed as a change."}
        notes = []
        if r["name"] == "TBIRTH_YEAR" and ra.get("min") != rb.get("min") and rb.get("bottom_coded"):
            notes.append(f"The earliest birth year, which stands for that year or earlier, moved from {ra.get('min')} to "
                         f"{rb.get('min')}: releases pooled together mix different bottom codes.")
        if doc and doc.get("note"):
            notes.append(doc["note"])
        out.append({**link, "relations": relations, "origin": origin, **({"note": " ".join(notes)} if notes else {})})
    return out, report


def main():
    cfg = yaml.safe_load((ROOT / "build" / "slice.yaml").read_text())
    ds = yaml.safe_load((ROOT / "dataset.yaml").read_text())
    sources = {x["id"]: x for x in yaml.safe_load((ROOT / "sources.yaml").read_text())["sources"]}
    report, groups, links, built, repwgt_names = [], [], [], [], {}
    for r in ds["releases"]:
        release = r["id"]
        src = data_source(ROOT, release, "puf")
        path = ROOT / src["path"]
        if not path.exists():
            report.append(f"- {release}: {path.name} is missing")
            continue
        book = hps.dictionary(path)
        columns = hps.column_types(path, hps.zip_members(path)["puf"])
        wave = release
        puf = build_puf(release, wave, src["id"], book, cfg, report, columns)
        mark_imputed(puf, book, src["id"])
        if absent := [x["name"] for x in puf if x["name"] not in columns]:
            report.append(f"- {release}: in the dictionary but not in the data: {', '.join(absent)}")
        count_answers(release, [x for x in puf if x["name"] in columns])
        rep = build_repwgt(release, wave, src["id"], book, cfg, {x["name"] for x in puf})
        repwgt_names[release] = {x["name"] for x in rep}
        jsonl(META / "releases" / release / "puf" / "variables.jsonl", puf)
        jsonl(META / "releases" / release / "repwgt" / "variables.jsonl", rep)
        missing = [n for n in cfg["puf"] if n not in book]
        report.append(f"- {release}: {len(puf)} puf records; not in this cycle: {', '.join(missing) or 'none'}")
        built.append((release, puf))
    corrected = {release: corrected_copies(release, puf) for release, puf in built}
    for (old, a), (new, b) in zip(built, built[1:]):
        more, lines = links_between(old, new, corrected[old], corrected[new], cfg, sources)
        links += more
        report += lines
        rule, version = RULES["links"]
        for name in sorted({"SCRAM", "WEEK", "CYCLE"} & repwgt_names[old] & repwgt_names[new]):
            links.append({"from": {"release": old, "table": "repwgt", "name": name},
                          "to": {"release": new, "table": "repwgt", "name": name}, "relations": ["same_item"],
                          "origin": {"origin": "rule", "rule": rule, "rule_version": version,
                                     "source": data_source(ROOT, new, "puf")["id"],
                                     "note": "The replicate-weight file's key, linked by the same name in consecutive "
                                             "files; its documentation is the respondents file's dictionary entry."}})
    jsonl(META / "groups.jsonl", groups)
    jsonl(META / "links.jsonl", links)
    from collections import Counter
    rels = Counter(tuple(l["relations"]) for l in links)
    head = ["# Build report: pulse", "", "Generated by `build/build_records.py`. Do not edit.", "",
            f"- {len(built)} releases; {sum(len(p) for _, p in built)} puf records; {len(groups)} groups; "
            f"{len(links)} links", "- Link relations: " + "; ".join(f"{', '.join(k)}: {v}" for k, v in rels.most_common()),
            ""]
    (ROOT / "build" / "report.md").write_text("\n".join(head + report) + "\n")
    print("\n".join(head + report[-12:]))


if __name__ == "__main__":
    main()
