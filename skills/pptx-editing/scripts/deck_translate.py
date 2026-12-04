#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
deck_translate.py — 국문 덱의 «화면»을 다른 언어로 옮긴다. 서식(굵게·색 구간·글머리·줄바꿈)은 그대로, 노트는 건드리지 않는다.

    python -X utf8 deck_translate.py extract DECK.pptx SRC.tsv          # 한글이 있는 화면 문단을 key 와 함께 뽑는다
    (SRC.tsv 를 보고 같은 key 로 번역표 TR.tsv 를 쓴다: key<TAB>번역)
    python -X utf8 deck_translate.py apply   DECK.pptx TR.tsv OUT.pptx [--no-finalize]

왜 있나 (2026-10-20 학회 구연덱 영문판, 지도교수 피드백 「제목은 영어로. Ppt도 영어로 다 바꾸자」)
  손 편집이 쌓인 덱을 빌더로 다시 짓지 않고 «그 파일의 글자만» 바꿔야 했다(CORE §4: 건넨 파일은 복사해 글자만 바꾼다).
  411 문단을 이 방식으로 옮겼고 프로젝트 스크립트(teacher R/deck/06a·06b)를 여기로 일반화했다.

key
  장|도형id|문단 또는 장|도형id|행,열|문단(표 칸). 그룹 안 글상자도 본다. key 는 «그 원본 파일»에 묶인다 — 원본을 고치면
  extract 를 다시 돌려 바뀐 key 만 번역표에 더한다.

번역표 문법
  - 「¦」로 나누면 원문 문단의 서식 묶음(같은 rPr 의 런 연속)에 차례로 넣는다. 개수가 다르면 멈춘다.
  - 「¦」가 없고 첫 묶음이 글머리(•)뿐이면 글머리는 두고 둘째 묶음에 넣는다. 원문이 「•」로 시작하는 한 묶음 문단은 그 글머리를 붙인다.
  - 「\\v」는 줄바꿈(a:br).
  - 번역문에 든 한글은 «일부러 둔 병기»로 보고 남긴다(아래 병기 규칙).

멈추는 경우(조용히 반쯤 번역된 덱을 내지 않는다)
  번역표에 없는 한글 문단 · 덱에 없는 key · 적용 뒤 화면에 남은 한글(번역표가 일부러 넣은 병기 제외).

⛔ 번역하며 지킬 것 (연구자 지적)
  1. 국내 청중 앞 영문 덱이면 «한국 고유의 제도·법·사건» 이름은 첫 언급에 한글을 괄호로 병기한다 —
     「Teaching Rights Protection Committee (교권보호위원회)」「Seoi incident (서이초 사건)」「"five acts" (교권 5법)」.
     영어 이름만으로는 청중이 무엇인지 못 알아본다(2026-10-20 지도교수 피드백을 받은 연구자: 「한글 병기를 하는 것이 좋지 않나?」).
     두 번째부터는 영어만.
  2. 용어는 영문 원고의 것을 쓴다(덱 = 원고). 국문 덱의 임시 조어(「첫 도달」)는 학술 용어(incident)로.
  3. 원문의 메타 문구(「(4장)」「(백업)」「…확인, 2026.10」「그림에 넣지 않음」)는 옮기지 말고 지운다 — `agent/tools/audit_deck_meta.py`.
  4. 영어는 길다. apply 뒤 반드시 `audit.py`(text_fit · render_overflow)와 렌더로 넘침을 본다 — 한 줄이 두 줄이 되며 아래 상자를 덮는다.
     줄이는 것은 글이지 글자 크기가 아니다(CORE ①).
  5. 그림 속 글자는 이 도구가 못 바꾼다 — 그림은 생성 스크립트에서 영문판을 따로 그려 같은 자리에 넣는다.
"""
import argparse
import copy
import re
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

sys.stdout.reconfigure(encoding="utf-8")
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
HANGUL = re.compile(r"[가-힣]")
BUL = re.compile(r"^(\s*•\s*)")


def walk(shapes):
    for sh in shapes:
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(sh.shapes)
        else:
            yield sh


def paragraphs(prs):
    """(key, paragraph) — 화면 글상자·표 칸·그룹 안 글상자."""
    for i, sl in enumerate(prs.slides, 1):
        for sh in walk(sl.shapes):
            if sh.has_text_frame:
                for k, p in enumerate(sh.text_frame.paragraphs):
                    yield f"{i}|{sh.shape_id}|{k}", p
            if getattr(sh, "has_table", False) and sh.has_table:
                for r, row in enumerate(sh.table.rows):
                    for c, cell in enumerate(row.cells):
                        for k, p in enumerate(cell.text_frame.paragraphs):
                            yield f"{i}|{sh.shape_id}|{r},{c}|{k}", p


def extract(deck, out):
    rows = [(k, p.text) for k, p in paragraphs(Presentation(deck)) if HANGUL.search(p.text)]
    with open(out, "w", encoding="utf-8") as fh:
        for k, t in rows:
            fh.write(k + "\t" + t.replace("\t", " ").replace("\v", "\\v").replace("\n", "\\n") + "\n")
    print(f"{len(rows)} paragraphs with Hangul -> {out}")


def _sig(r):
    rpr = r.find(A + "rPr")
    if rpr is None:
        return ""
    x = etree.tostring(rpr).decode()
    x = re.sub(r' (lang|altLang|dirty|err|noProof|spc|kern)="[^"]*"', "", x)
    return re.sub(r"<a:latin[^>]*/>|<a:ea[^>]*/>|<a:cs[^>]*/>", "", x)


def _rewrite(p, text, key):
    pe = p._p
    groups = []
    for r in [c for c in pe if c.tag == A + "r"]:
        s = _sig(r)
        if groups and groups[-1][0] == s:
            groups[-1][1].append(r)
        else:
            groups.append([s, [r]])
    assert groups, f"{key}: 런이 없는 문단"
    tmpl = [copy.deepcopy(g[1][0]) for g in groups]
    gtext = ["".join(x.findtext(A + "t") or "" for x in g[1]) for g in groups]
    orig = "".join(gtext)
    if "¦" in text:
        parts = text.split("¦")
        assert len(parts) == len(groups), f"{key}: 「¦」 {len(parts) - 1}개 ≠ 서식 묶음 {len(groups)}개"
        pairs = list(zip(tmpl, parts))
    elif len(groups) >= 2 and gtext[0].strip() == "•":
        pairs = [(tmpl[0], gtext[0]), (tmpl[1], BUL.sub("", text))]
    else:
        m = BUL.match(orig)
        pairs = [(tmpl[0], (m.group(1) if m else "") + BUL.sub("", text))]
    for c in list(pe):
        if c.tag in (A + "r", A + "br", A + "fld"):
            pe.remove(c)
    end = pe.find(A + "endParaRPr")
    for t_el, txt in pairs:
        for j, seg in enumerate(txt.split("\\v")):
            if j:
                br = etree.SubElement(pe, A + "br")
                rpr = t_el.find(A + "rPr")
                if rpr is not None:
                    br.append(copy.deepcopy(rpr))
                if end is not None:
                    end.addprevious(br)
            r = copy.deepcopy(t_el)
            r.find(A + "t").text = seg
            if end is not None:
                end.addprevious(r)
            else:
                pe.append(r)


def apply(deck, tsv, out, finalize=True):
    tr = {}
    for line in Path(tsv).read_text(encoding="utf-8").splitlines():
        if not line.strip():
            continue
        k, t = line.split("\t", 1)
        assert k not in tr, f"번역표 key 중복: {k}"
        tr[k] = t
    prs = Presentation(deck)
    seen = set()
    for key, p in list(paragraphs(prs)):
        if not HANGUL.search(p.text):
            continue
        assert key in tr, f"번역표에 없다: {key} {p.text[:40]}"
        _rewrite(p, tr[key], key)
        seen.add(key)
    missing = set(tr) - seen
    assert not missing, f"덱에 없는 번역표 key: {sorted(missing)[:10]}"
    gloss = {BUL.sub("", t.replace("¦", "").replace("\\v", "\v")) for t in tr.values() if HANGUL.search(t)}
    left = [(k, p.text) for k, p in paragraphs(prs) if HANGUL.search(p.text) and BUL.sub("", p.text) not in gloss]
    assert not left, f"화면에 한글이 남았다: {left[:5]}"
    prs.save(out)
    if finalize:
        for t in [Path(p) for p in sys.path if p] + [Path.home() / "OneDrive" / "claude" / "agent" / "tools"]:
            if (t / "office_finalize.py").exists():
                sys.path.insert(0, str(t))
                from office_finalize import finalize as fin
                fin(out)
                break
    print(f"{len(seen)} paragraphs translated ({len(gloss)} with intended Hangul gloss) -> {out}")
    print("다음: audit.py OUT (text_fit · render_overflow · deck_meta) + 렌더로 넘침 확인 · 그림 속 글자는 따로")


def main():
    ap = argparse.ArgumentParser()
    sub = ap.add_subparsers(dest="cmd", required=True)
    e = sub.add_parser("extract")
    e.add_argument("deck")
    e.add_argument("out")
    a = sub.add_parser("apply")
    a.add_argument("deck")
    a.add_argument("tsv")
    a.add_argument("out")
    a.add_argument("--no-finalize", action="store_true", help="뒤에 다른 패치가 이어지면(중간 산출물)")
    x = ap.parse_args()
    if x.cmd == "extract":
        extract(x.deck, x.out)
    else:
        apply(x.deck, x.tsv, x.out, finalize=not x.no_finalize)


if __name__ == "__main__":
    main()
