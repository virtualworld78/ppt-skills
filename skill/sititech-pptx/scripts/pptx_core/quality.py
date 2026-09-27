"""Executive (L1) presentation review: storyline, action titles, visual density and sourcing lints.

These are advisory findings returned next to a successful build. They do not block rendering.
"""

from __future__ import annotations

import re
from typing import Any

from .validator import PlannedSlide, ValidationResult

VISUAL_KINDS = {"chart", "table", "image", "kpis", "steps"}
STRUCTURAL_PREFIXES = ("Opening", "Section", "Final", "A single", "Agenda")
NUM_RE = re.compile(r"(?<![\w.])[-+]?\$?\d[\d,.]*\s?(%|k|m|bn|b|mn|x)?\b", re.I)
PLACEHOLDER_RE = re.compile(r"\[[^\]]{2,40}\]")


def _is_structural(p: PlannedSlide) -> bool:
    use = p.layout.use_when or ""
    lid = p.layout_id.lower()
    return use.startswith(STRUCTURAL_PREFIXES) or any(
        k in lid for k in ("title_slide", "section", "closing", "agenda", "quote", "cover", "divider", "end")
    )


def _text_of(p: PlannedSlide) -> list[str]:
    out = []
    for fv in p.fields.values():
        if fv.kind == "text":
            out.append(fv.value)
        elif fv.kind == "bullets":
            out.extend(str(v) for v in fv.value)
    return out


def review(result: ValidationResult) -> dict[str, Any]:
    """Return ``{"score": 0-100, "findings": [...], "needs_data": [...]}``."""
    findings: list[str] = []
    needs_data: list[str] = []
    slides = result.slides
    if not slides:
        return {"score": 0, "findings": ["No slides"], "needs_data": []}

    content = [p for p in slides if not _is_structural(p)]
    titles: dict[str, int] = {}
    text_only_run = 0
    prev_layout, same_layout_run = None, 0
    numeric_heavy: list[int] = []

    for p in slides:
        title_fv = p.fields.get("title")
        title = title_fv.value if title_fv is not None and title_fv.kind == "text" else ""
        structural = _is_structural(p)
        if title:
            key = title.strip().lower()
            if key in titles:
                findings.append(
                    f"Slide {p.number}: same title as slide {titles[key]}; every title should add a new message"
                )
            titles.setdefault(key, p.number)
        if not structural and title:
            words = len(title.split())
            if words < 4:
                findings.append(
                    f"Slide {p.number}: title '{title}' is a label; write an action title that states the takeaway"
                )
            elif words > 16:
                findings.append(
                    f"Slide {p.number}: title has {words} words; keep action titles to 1-2 lines (<=16 words)"
                )
        for fv in p.fields.values():
            if fv.kind == "bullets":
                n_top = sum(1 for b in fv.value if not str(b).startswith("  "))
                if n_top > 5:
                    findings.append(f"Slide {p.number}.{fv.name}: {n_top} bullets; L1 slides use at most 5")
                long = [b for b in fv.value if len(str(b).split()) > 15]
                if long:
                    findings.append(
                        f"Slide {p.number}.{fv.name}: {len(long)} bullet(s) over 15 words; tighten or move detail to notes"
                    )
            slide_source = any(f in p.fields and p.fields[f].kind == "text" for f in ("source", "footnote"))
            if fv.kind in ("chart", "table") and not getattr(fv.value, "source", None) and not slide_source:
                findings.append(f"Slide {p.number}.{fv.name}: {fv.kind} has no source; add source for business data")
        texts = _text_of(p)
        for t in [title, *texts]:
            for m in PLACEHOLDER_RE.findall(t or ""):
                needs_data.append(f"Slide {p.number}: {m}")
        has_visual = any(fv.kind in VISUAL_KINDS for fv in p.fields.values())
        if not structural:
            nums = sum(len(NUM_RE.findall(t)) for t in texts)
            if nums >= 4 and not has_visual:
                numeric_heavy.append(p.number)
            text_only_run = 0 if has_visual else text_only_run + 1
            if text_only_run == 3:
                findings.append(
                    f"Slides {p.number - 2}-{p.number}: three text-only slides in a row; add a chart, KPI cards, process steps or a table"
                )
        same_layout_run = same_layout_run + 1 if p.layout_id == prev_layout else 1
        prev_layout = p.layout_id
        if same_layout_run == 4 and not structural:
            findings.append(
                f"Slides {p.number - 3}-{p.number}: layout '{p.layout_id}' four times in a row; vary layouts"
            )

    if numeric_heavy:
        findings.append(
            "Slides " + ", ".join(map(str, numeric_heavy)) + ": many numbers in text; show them as a chart or KPI cards"
        )
    if content:
        visual_share = sum(1 for p in content if any(fv.kind in VISUAL_KINDS for fv in p.fields.values())) / len(
            content
        )
        if visual_share < 0.4 and len(content) >= 3:
            findings.append(f"Only {visual_share:.0%} of content slides have a visual; L1 decks aim for 50% or more")
        missing_notes = [p.number for p in content if not p.notes]
        if len(missing_notes) > len(content) // 2:
            findings.append("Most content slides have no speaker notes; put supporting detail in notes")
    last = slides[-1]
    if (
        len(slides) >= 5
        and not (last.layout.use_when or "").startswith("Final")
        and "closing" not in last.layout_id
        and "next" not in (str(last.fields.get("title").value).lower() if last.fields.get("title") else "")
    ):
        findings.append("Deck does not end with a closing / next-steps slide")
    if len(slides) >= 8:
        early = " ".join(
            str(p.fields["title"].value).lower()
            for p in slides[1:3]
            if "title" in p.fields and p.fields["title"].kind == "text"
        )
        if not any(
            k in early
            for k in ("summary", "executive", "key message", "at a glance", "overview", "tl;dr", "bottom line")
        ):
            findings.append("No executive summary near the start; L1 decks lead with the answer (slide 2)")
    if len(slides) > 12 and not any(
        "section" in p.layout_id or (p.layout.use_when or "").startswith("Section") for p in slides
    ):
        findings.append("Deck has more than 12 slides and no section dividers")

    score = max(0, 100 - 6 * len(findings) - 2 * len(needs_data))
    return {"score": score, "findings": findings[:25], "needs_data": needs_data[:25]}
