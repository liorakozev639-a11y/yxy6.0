#!/usr/bin/env python3
"""Local PPTX extraction and review state for the ppt-exam-prep skill."""

import argparse
import hashlib
import json
import os
import posixpath
import re
import tempfile
import zipfile
from datetime import date, timedelta
from pathlib import Path
from xml.etree import ElementTree as ET


DRAWING = "http://schemas.openxmlformats.org/drawingml/2006/main"
PRESENTATION = "http://schemas.openxmlformats.org/presentationml/2006/main"
CHART = "http://schemas.openxmlformats.org/drawingml/2006/chart"
DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
MATH = "http://schemas.openxmlformats.org/officeDocument/2006/math"
OFFICE_RELS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_RE = re.compile(r"^ppt/slides/slide([0-9]+)\.xml$")


def _read_json(path):
    return json.loads(Path(path).read_text(encoding="utf-8"))


def _write_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    descriptor, temporary = tempfile.mkstemp(prefix=".prep-", suffix=".json", dir=path.parent)
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as stream:
            json.dump(value, stream, ensure_ascii=False, separators=(",", ":"))
        os.replace(temporary, path)
    finally:
        if os.path.exists(temporary):
            os.unlink(temporary)


def _sha256(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def _ordered_slide_parts(archive):
    try:
        presentation = ET.fromstring(archive.read("ppt/presentation.xml"))
        relationships = ET.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
    except KeyError as error:
        raise ValueError("PPTX slide order metadata missing") from error
    targets = {}
    for relationship in relationships.findall(f"{{{PACKAGE_RELS}}}Relationship"):
        if not relationship.get("Type", "").endswith("/slide") or relationship.get("TargetMode") == "External":
            continue
        target = relationship.get("Target", "")
        part = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join("ppt", target))
        if not SLIDE_RE.fullmatch(part):
            raise ValueError("Invalid slide relationship target")
        targets[relationship.get("Id")] = part
    slide_ids = presentation.find(f"{{{PRESENTATION}}}sldIdLst")
    if slide_ids is None:
        raise ValueError("PPTX slide list missing")
    parts = []
    for slide_id in slide_ids.findall(f"{{{PRESENTATION}}}sldId"):
        relationship_id = slide_id.get(f"{{{OFFICE_RELS}}}id")
        if relationship_id not in targets:
            raise ValueError("PPTX slide relationship missing")
        parts.append(targets[relationship_id])
    if not parts or len(set(parts)) != len(parts):
        raise ValueError("PPTX slide order is empty or duplicated")
    return parts


def assert_source_current(source):
    path_text = source.get("source_path")
    expected_hash = source.get("sha256")
    if not path_text or not expected_hash:
        raise ValueError("Source index lacks verification data; re-extract PPTX")
    path = Path(path_text)
    if not path.is_file():
        raise ValueError("Original PPTX missing; restore it or re-extract")
    if _sha256(path) != expected_hash:
        raise ValueError("Original PPTX changed; re-extract and rebuild the course index")


def _read_source(path):
    source = _read_json(path)
    assert_source_current(source)
    return source


def _read_state(path):
    state = _read_json(path)
    source = _read_source(state["source"])
    if state.get("source_sha256") != source["sha256"]:
        raise ValueError("Course index changed; create a new state for the updated PPTX")
    return state


def extract_pptx(path):
    path = Path(path).resolve()
    if path.suffix.lower() != ".pptx":
        raise ValueError("Only .pptx files are supported; convert .ppt first")
    slides = []
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        entries = _ordered_slide_parts(archive)
        for number, name in enumerate(entries, start=1):
            root = ET.fromstring(archive.read(name))
            lines = []
            for paragraph in root.iter(f"{{{DRAWING}}}p"):
                value = "".join(node.text or "" for node in paragraph.iter(f"{{{DRAWING}}}t")).strip()
                if value:
                    lines.append(value)
            flags = []
            tags = {node.tag for node in root.iter()}
            if f"{{{PRESENTATION}}}pic" in tags:
                flags.append("image")
            if f"{{{CHART}}}chart" in tags:
                flags.append("chart")
            if f"{{{DIAGRAM}}}relIds" in tags:
                flags.append("smartart")
            if f"{{{MATH}}}oMath" in tags or f"{{{PRESENTATION}}}oleObj" in tags:
                flags.append("formula_or_embedded_object")
            slide_rels = f"ppt/slides/_rels/{posixpath.basename(name)}.rels"
            if slide_rels in names:
                related = ET.fromstring(archive.read(slide_rels))
                if any(rel.get("Type", "").endswith("/notesSlide") for rel in related.findall(f"{{{PACKAGE_RELS}}}Relationship")):
                    flags.append("notes_not_extracted")
            slides.append({"number": number, "part": name, "text": "\n".join(lines), "flags": flags})
    return {"version": 2, "file": path.name, "source_path": str(path), "sha256": _sha256(path), "slides": slides}


def sample_slide(source):
    slides = [slide for slide in source["slides"] if slide["text"].strip()]
    if not slides:
        raise ValueError("No readable text slides; provide a text-based PPTX or screenshots")
    substantive = [slide for slide in slides if len(slide["text"].strip()) >= 20]
    return (substantive or slides)[0]


def initialize_state(path, source_path, exam_date):
    path = Path(path)
    if path.exists():
        raise ValueError("State already exists; use the existing state or choose another path")
    source_path = Path(source_path).resolve()
    source = _read_source(source_path)
    if not source.get("slides"):
        raise ValueError("Source has no slides")
    state = {
        "version": 1,
        "source": str(source_path),
        "source_sha256": source["sha256"],
        "exam_date": exam_date.isoformat(),
        "points": [],
        "questions": [],
        "practice_dates": [],
        "usage_log": [],
    }
    _write_json(path, state)
    return state


def import_points(state_path, points):
    state = _read_state(state_path)
    source = _read_source(state["source"])
    valid_slides = {slide["number"] for slide in source["slides"]}
    existing_ids = {point["id"] for point in state["points"]}
    new_points = []
    for point in points:
        point_id = point.get("id")
        title = point.get("title")
        slides = point.get("slides")
        if not isinstance(point_id, str) or not point_id.strip() or point_id in existing_ids:
            raise ValueError(f"Invalid or duplicate point id: {point_id}")
        if not isinstance(title, str) or not title.strip():
            raise ValueError("Each point needs a title")
        if not isinstance(slides, list) or not slides or any(s not in valid_slides for s in slides):
            raise ValueError(f"Invalid slide reference for {point_id}")
        existing_ids.add(point_id)
        new_points.append({
            "id": point_id,
            "title": title.strip(),
            "slides": slides,
            "attempts": 0,
            "correct": 0,
            "interval_days": 0,
            "next_due": None,
            "last_grade": None,
        })
    state["points"].extend(new_points)
    _write_json(state_path, state)
    return len(new_points)


def save_question(state_path, question):
    state = _read_state(state_path)
    source = _read_source(state["source"])
    point_id = question.get("point_id")
    point = next((p for p in state["points"] if p["id"] == point_id), None)
    slide_number = question.get("slide")
    slide = next((s for s in source["slides"] if s["number"] == slide_number), None)
    if point is None or slide is None or slide_number not in point["slides"]:
        raise ValueError("Question must reference an indexed point and one of its source slides")
    stem, answer, evidence = (question.get(key) for key in ("stem", "answer", "evidence"))
    if any(not isinstance(value, str) or not value.strip() for value in (stem, answer, evidence)):
        raise ValueError("Question requires non-empty stem, answer, and evidence")
    if len(evidence) > 500 or evidence not in slide["text"]:
        raise ValueError("Evidence must be an exact excerpt of the cited slide, at most 500 characters")
    if answer.strip().casefold() not in evidence.casefold():
        raise ValueError("Answer must appear verbatim in the evidence")
    questions = state.setdefault("questions", [])
    duplicate = next((q for q in questions if q["point_id"] == point_id and q["stem"] == stem.strip()), None)
    if duplicate is not None:
        return {"id": duplicate["id"], "duplicate": True}
    saved = {
        "id": f"q{len(questions) + 1}",
        "point_id": point_id,
        "slide": slide_number,
        "stem": stem.strip(),
        "answer": answer.strip(),
        "evidence": evidence,
        "uses": 0,
        "flagged": False,
    }
    questions.append(saved)
    _write_json(state_path, state)
    return {"id": saved["id"], "slide": slide_number}


def issue_question(state_path, point_id):
    state = _read_state(state_path)
    candidates = [q for q in state.get("questions", []) if q["point_id"] == point_id and not q["flagged"]]
    if not candidates:
        return None
    candidates.sort(key=lambda q: q["uses"])
    question = candidates[0]
    question["uses"] += 1
    _write_json(state_path, state)
    return {key: question[key] for key in ("id", "point_id", "slide", "stem", "uses")}


def reveal_question(state_path, question_id):
    state = _read_state(state_path)
    question = next((q for q in state.get("questions", []) if q["id"] == question_id), None)
    if question is None:
        raise ValueError(f"Unknown question: {question_id}")
    return {key: question[key] for key in ("id", "slide", "answer", "evidence")}


def flag_question(state_path, question_id):
    state = _read_state(state_path)
    question = next((q for q in state.get("questions", []) if q["id"] == question_id), None)
    if question is None:
        raise ValueError(f"Unknown question: {question_id}")
    question["flagged"] = True
    _write_json(state_path, state)
    return {"id": question_id, "flagged": True}


def select_due(state_path, today, limit):
    state = _read_state(state_path)
    if today > date.fromisoformat(state["exam_date"]):
        return []
    points = [p for p in state["points"] if p["next_due"] is None or p["next_due"] <= today.isoformat()]
    points.sort(key=lambda p: (p["next_due"] is None, p["next_due"] or "", p["attempts"]))
    return [{"id": p["id"], "title": p["title"], "slides": p["slides"], "attempts": p["attempts"]} for p in points[:limit]]


def record_grade(state_path, point_id, grade, today):
    if grade not in (0, 1, 2):
        raise ValueError("Grade must be 0 (wrong), 1 (partial), or 2 (correct)")
    state = _read_state(state_path)
    point = next((p for p in state["points"] if p["id"] == point_id), None)
    if point is None:
        raise ValueError(f"Unknown point: {point_id}")
    exam_date = date.fromisoformat(state["exam_date"])
    point["attempts"] += 1
    point["correct"] += int(grade == 2)
    point["last_grade"] = grade
    if grade == 0:
        interval = 0
    elif grade == 1:
        interval = 1
    else:
        interval = max(1, round(point["interval_days"] * 1.8))
    point["interval_days"] = interval
    point["next_due"] = min(today + timedelta(days=interval), exam_date).isoformat()
    if today.isoformat() not in state.setdefault("practice_dates", []):
        state["practice_dates"].append(today.isoformat())
    _write_json(state_path, state)
    return {"id": point_id, "attempts": point["attempts"], "next_due": point["next_due"]}


def status(state_path, today):
    state = _read_state(state_path)
    points = state["points"]
    return {
        "exam_date": state["exam_date"],
        "points": len(points),
        "practiced": sum(p["attempts"] > 0 for p in points),
        "due": len(select_due(state_path, today, len(points))),
    }


def weak_points(state_path, limit):
    state = _read_state(state_path)
    points = [p for p in state["points"] if p["attempts"] and (p["last_grade"] < 2 or p["correct"] / p["attempts"] < 0.8)]
    points.sort(key=lambda p: (p["correct"] / p["attempts"], p["last_grade"], -p["attempts"]))
    return [{"id": p["id"], "title": p["title"], "slides": p["slides"], "correct": p["correct"], "attempts": p["attempts"]} for p in points[:limit]]


def set_exam_date(state_path, exam_date):
    state = _read_state(state_path)
    state["exam_date"] = exam_date.isoformat()
    changed = 0
    for point in state["points"]:
        if point["next_due"] and point["next_due"] > state["exam_date"]:
            point["next_due"] = state["exam_date"]
            changed += 1
    _write_json(state_path, state)
    return {"exam_date": state["exam_date"], "rescheduled": changed}


def record_usage(state_path, operation, input_tokens, output_tokens, elapsed_ms):
    if not isinstance(operation, str) or not operation.strip():
        raise ValueError("Operation is required")
    values = (input_tokens, output_tokens, elapsed_ms)
    if any(type(value) is not int or value < 0 for value in values):
        raise ValueError("Usage values must be non-negative integers from runtime metadata")
    state = _read_state(state_path)
    state.setdefault("usage_log", []).append({
        "operation": operation.strip(),
        "input_tokens": input_tokens,
        "output_tokens": output_tokens,
        "elapsed_ms": elapsed_ms,
    })
    _write_json(state_path, state)
    return {"usage_samples": len(state["usage_log"])}


def metrics(state_path):
    # Usage counts remain readable even when a deck has changed and practice is paused.
    state = _read_json(state_path)
    points = state["points"]
    usage = state.get("usage_log", [])
    return {
        "points": len(points),
        "points_practiced": sum(p["attempts"] > 0 for p in points),
        "attempts": sum(p["attempts"] for p in points),
        "correct": sum(p["correct"] for p in points),
        "practice_days": len(set(state.get("practice_dates", []))),
        "questions": len(state.get("questions", [])),
        "flagged_questions": sum(q["flagged"] for q in state.get("questions", [])),
        "usage_samples": len(usage),
        "input_tokens": sum(row["input_tokens"] for row in usage),
        "output_tokens": sum(row["output_tokens"] for row in usage),
        "elapsed_ms": sum(row["elapsed_ms"] for row in usage),
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    extract = commands.add_parser("extract")
    extract.add_argument("pptx")
    extract.add_argument("--out", required=True)
    slides = commands.add_parser("slides")
    slides.add_argument("source")
    slides.add_argument("--start", type=int, default=1)
    slides.add_argument("--limit", type=int, default=20)
    slide = commands.add_parser("slide")
    slide.add_argument("source")
    slide.add_argument("number", type=int)
    sample = commands.add_parser("sample")
    sample.add_argument("source")
    init = commands.add_parser("init")
    init.add_argument("state")
    init.add_argument("--source", required=True)
    init.add_argument("--exam", required=True)
    add = commands.add_parser("import-points")
    add.add_argument("state")
    add.add_argument("points_json")
    save = commands.add_parser("save-question")
    save.add_argument("state")
    save.add_argument("question_json")
    issue = commands.add_parser("issue")
    issue.add_argument("state")
    issue.add_argument("--point", required=True)
    reveal = commands.add_parser("reveal")
    reveal.add_argument("state")
    reveal.add_argument("--id", required=True)
    flag = commands.add_parser("flag-question")
    flag.add_argument("state")
    flag.add_argument("--id", required=True)
    due = commands.add_parser("due")
    due.add_argument("state")
    due.add_argument("--today", default=date.today().isoformat())
    due.add_argument("--limit", type=int, default=3)
    record = commands.add_parser("record")
    record.add_argument("state")
    record.add_argument("--id", required=True)
    record.add_argument("--grade", type=int, required=True)
    record.add_argument("--today", default=date.today().isoformat())
    report = commands.add_parser("status")
    report.add_argument("state")
    report.add_argument("--today", default=date.today().isoformat())
    weak = commands.add_parser("weak")
    weak.add_argument("state")
    weak.add_argument("--limit", type=int, default=5)
    update_exam = commands.add_parser("set-exam")
    update_exam.add_argument("state")
    update_exam.add_argument("--exam", required=True)
    usage = commands.add_parser("metrics")
    usage.add_argument("state")
    log_usage = commands.add_parser("log-usage")
    log_usage.add_argument("state")
    log_usage.add_argument("--operation", required=True)
    log_usage.add_argument("--input-tokens", type=int, required=True)
    log_usage.add_argument("--output-tokens", type=int, required=True)
    log_usage.add_argument("--elapsed-ms", type=int, required=True)
    args = parser.parse_args()

    if args.command == "extract":
        result = extract_pptx(args.pptx)
        _write_json(args.out, result)
        output = {"slides": len(result["slides"]), "with_warnings": sum(bool(s["flags"]) for s in result["slides"]), "source": str(Path(args.out).resolve())}
    elif args.command == "slides":
        source = _read_source(args.source)
        selected = [s for s in source["slides"] if s["number"] >= args.start][:max(0, args.limit)]
        output = {"total": len(source["slides"]), "slides": [{"number": s["number"], "preview": s["text"].split("\n")[0][:80] if s["text"] else "", "flags": s["flags"]} for s in selected]}
    elif args.command == "slide":
        source = _read_source(args.source)
        output = next((s for s in source["slides"] if s["number"] == args.number), None)
        if output is None:
            raise ValueError(f"Slide {args.number} not found")
    elif args.command == "sample":
        output = sample_slide(_read_source(args.source))
    elif args.command == "init":
        output = initialize_state(args.state, args.source, date.fromisoformat(args.exam))
    elif args.command == "import-points":
        output = {"added": import_points(args.state, _read_json(args.points_json))}
    elif args.command == "save-question":
        output = save_question(args.state, _read_json(args.question_json))
    elif args.command == "issue":
        output = issue_question(args.state, args.point)
    elif args.command == "reveal":
        output = reveal_question(args.state, args.id)
    elif args.command == "flag-question":
        output = flag_question(args.state, args.id)
    elif args.command == "due":
        output = select_due(args.state, date.fromisoformat(args.today), args.limit)
    elif args.command == "record":
        output = record_grade(args.state, args.id, args.grade, date.fromisoformat(args.today))
    elif args.command == "status":
        output = status(args.state, date.fromisoformat(args.today))
    elif args.command == "weak":
        output = weak_points(args.state, args.limit)
    elif args.command == "set-exam":
        output = set_exam_date(args.state, date.fromisoformat(args.exam))
    elif args.command == "log-usage":
        output = record_usage(args.state, args.operation, args.input_tokens, args.output_tokens, args.elapsed_ms)
    else:
        output = metrics(args.state)
    print(json.dumps(output, ensure_ascii=False, separators=(",", ":")))


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, zipfile.BadZipFile, ET.ParseError) as error:
        raise SystemExit(str(error))
