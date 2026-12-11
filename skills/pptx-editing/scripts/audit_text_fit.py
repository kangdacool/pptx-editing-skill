# -*- coding: utf-8 -*-
"""Find text that actually breaks the layout — measured by PowerPoint, not eyeballed.

python-pptx has no reliable autofit and cannot tell you whether text outgrew its box, so
the usual advice is "render it and look", which turns every tweak into a render-inspect
cycle. PowerPoint already knows: COM exposes `TextFrame2.TextRange.BoundWidth/BoundHeight`
— the size the text ACTUALLY occupies after layout.

⚠️ The subtlety that makes a naive version useless: **a PowerPoint textbox does not clip.**
Text bigger than its box simply spills and stays fully visible. A first cut of this script
reported "clipped!" for every box whose text was taller than the box and was wrong on 3/3
cases — all three rendered perfectly (a 2-line legend under a formula, a wrapped subtitle).
So spill alone is NOT an error. What actually breaks a slide is spill that

  * runs off the slide edge  -> text genuinely disappears, or
  * lands on top of another shape -> overlapping, unreadable text

Those are what this reports. Plain spill is listed only with --all, as information.
Text placed on a picture/table ON PURPOSE (an arrow or label over an original figure): name the
shape so it starts with «overlay» (python-pptx: shape.name = "overlay arrow1"). It is counted
under [참고] instead of [자리 겹침], so the deliberate marks stop showing up as a standing FAIL.

    python audit_text_fit.py DECK.pptx           # real problems only
    python audit_text_fit.py DECK.pptx --all     # every text shape + spill amount

Exit 1 if anything runs off-slide or collides, so a build can gate on it.
Requires PowerPoint (Windows); opens the deck read-only and never saves.

Blind spot: a table shape has no shape-level TextFrame (its text lives per-cell), so this script
cannot measure it and table rows never appear in the report — not even as spill. PowerPoint expands
a table's row height to fit its content, which can push the table past the slide bottom with no
warning here. For any deck with tables, also run the lab's `agent/tools/deck_render_audit.py`, which
checks the rendered PNG's bottom edge instead of measured text bounds and catches exactly this case.
"""
import argparse
import io
import os
import sys

if hasattr(sys.stdout, "buffer"):
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")

PT = 72.0


def measure(path):
    """Per slide: slide size + [(name, l, t, w, h, text_w, text_h, text)] for every shape."""
    import shutil, tempfile
    import win32com.client as win32
    # ⛔ 원본이 아니라 «복사본»을 연다(2026-10-07): 사람이 같은 덱을 열어 두었으면 원본 Open 이 그 창을 가리키고
    #    끝의 Close 가 그 창을 닫으며 OneDrive 공동편집이 두 판을 합쳐 저장했다(글상자 두 벌).
    tmpdir = tempfile.mkdtemp(prefix="fit_copy_")
    copy = os.path.join(tmpdir, "fit_copy" + os.path.splitext(path)[1])
    shutil.copyfile(os.path.abspath(path), copy)
    app = win32.Dispatch("PowerPoint.Application")
    pres = app.Presentations.Open(copy, WithWindow=False, ReadOnly=True)
    slides = []
    try:
        sw, sh_ = float(pres.PageSetup.SlideWidth) / PT, float(pres.PageSetup.SlideHeight) / PT
        for si in range(1, pres.Slides.Count + 1):
            sl = pres.Slides(si)
            shapes = []
            for shi in range(1, sl.Shapes.Count + 1):
                sp = sl.Shapes(shi)
                try:
                    l, t = float(sp.Left) / PT, float(sp.Top) / PT
                    w, h = float(sp.Width) / PT, float(sp.Height) / PT
                    name = sp.Name
                except Exception:
                    continue
                tw = th = None
                txt = ""
                try:
                    if sp.HasTextFrame and sp.TextFrame.HasText:
                        tr = sp.TextFrame2.TextRange
                        tw, th = float(tr.BoundWidth) / PT, float(tr.BoundHeight) / PT
                        txt = tr.Text
                except Exception:
                    pass
                try:                       # msoPicture=13, msoLinkedPicture=11
                    is_pic = int(sp.Type) in (11, 13)
                except Exception:
                    is_pic = False
                try:                       # a table has no TextFrame, so it would be invisible
                    is_tbl = int(sp.HasTable) == -1      # to collision checks unless flagged
                except Exception:
                    is_tbl = False
                try:                       # msoTrue=-1. 칠이나 테두리가 보이면 «상자»로 읽힌다
                    framed = int(sp.Fill.Visible) == -1 or int(sp.Line.Visible) == -1
                except Exception:
                    framed = False
                shapes.append(dict(name=name, l=l, t=t, w=w, h=h, tw=tw, th=th,
                                   txt=txt, is_pic=is_pic, is_tbl=is_tbl, framed=framed))
            slides.append((si, shapes))
    finally:
        pres.Close()
        shutil.rmtree(tmpdir, ignore_errors=True)
    return sw, sh_, slides


def overlap(a_l, a_t, a_r, a_b, b_l, b_t, b_r, b_b, tol=0.02):
    ox = min(a_r, b_r) - max(a_l, b_l)
    oy = min(a_b, b_b) - max(a_t, b_t)
    return ox > tol and oy > tol


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--all", action="store_true", help="also list plain spill (not an error)")
    ap.add_argument("--tol", type=float, default=0.02, help="inches of slack (default .02)")
    ap.add_argument("--min", dest="minover", type=float, default=0.05,
                    help="ignore overruns smaller than this, in inches (default .05). Below "
                         "roughly this, nothing is visibly cut at normal font sizes — a real "
                         "deck reported +0.02in and rendered perfectly clean.")
    a = ap.parse_args()

    sw, sh_, slides = measure(a.deck)
    offslide, collide, spill, offcenter = [], [], [], []

    for si, shapes in slides:
        for s in shapes:
            if s["tw"] is None:
                continue
            # ── 배경 «칸» 안에서 세로로 쏠린 라벨 ──────────────────────────────
            # 2026-09-09: 단계 체인의 칸 높이를 0.86 → 0.50in 로 줄였더니 라벨이 아래로
            # 쏠렸다. 슬라이드 밖도 아니고 다른 «내용»과 겹치지도 않아 위 두 검사에 안
            # 걸렸고, 사용자가 PowerPoint 에서 손으로 올려 고쳤다(그 손편집은 다음 빌드에
            # 지워진다). 신호는 「글자가 자기 배경 칸 안에서 위아래 여백이 다르다」다.
            # ⚠ 좁게 잡는다 — 작은 «칩·배지» 모양(높이 ≤1.2in, 슬라이드의 8% 미만)에
            #   완전히 들어앉은 라벨만 본다. 큰 상자 안의 위쪽 정렬은 정상 설계다.
            for c in shapes:
                if c is s or c["tw"] is not None or c["is_pic"] or c["is_tbl"]:
                    continue                      # 글자·그림·표가 아닌 «칠해진 칸»만
                if c["h"] > 1.2 or c["w"] * c["h"] > 0.08 * sw * sh_:
                    continue
                inside = (s["l"] >= c["l"] - a.tol and s["t"] >= c["t"] - a.tol
                          and s["l"] + s["w"] <= c["l"] + c["w"] + a.tol
                          and s["t"] + s["h"] <= c["t"] + c["h"] + a.tol)
                if not inside:
                    continue
                gap_top = s["t"] - c["t"]
                gap_bot = (c["t"] + c["h"]) - (s["t"] + s["th"])
                # ⚠ 「가운데가 아니다」로 잡으면 시끄럽다 — 실측: 콘솔 블록(짧은 한 줄이
                #   높은 상자 안에 top 정렬)과 «이미 가운데 정렬한» 상자까지 10건이 떴다.
                #   판정은 «칸 밖으로 나갔는가»다. 그것만이 눈에 보이는 결함이다.
                if gap_bot < -0.01 or gap_top < -0.01:
                    offcenter.append((si, s, c, gap_top, gap_bot))
                break
            # region the text really occupies (text is left/top anchored in these decks)
            t_r, t_b = s["l"] + s["tw"], s["t"] + s["th"]
            grew = s["th"] > s["h"] + a.tol or s["tw"] > s["w"] + a.tol
            if grew:
                spill.append((si, s, max(s["th"] - s["h"], s["tw"] - s["w"])))
            off = max(t_b - sh_, t_r - sw)
            if off > a.minover:
                offslide.append((si, s, off))
                continue
            if off > a.tol:
                continue                    # past the edge but not visibly — geometry noise
            if not grew:
                continue
            # Only the strip that spilled past the declared box can hit a neighbour — and only
            # a neighbour that CARRIES CONTENT counts. Landing on a background fill or an accent
            # bar is normal layering, not a defect: a first cut flagged all 3 spills in a clean
            # deck because a full-slide "Rectangle 1" background overlaps everything.
            for o in shapes:
                if o is s or o["w"] <= 0:
                    continue
                carries_content = (o["tw"] is not None) or o["is_pic"] or o["is_tbl"]
                if not carries_content:
                    continue
                if overlap(s["l"], s["t"] + s["h"], t_r, t_b,          # spilled strip
                           o["l"], o["t"], o["l"] + o["w"], o["t"] + o["h"], a.minover):
                    collide.append((si, s, o))
                    break

    # ── 2026-09-28 에 두 번 놓친 자리 두 곳을 더 본다 ─────────────────────────────
    #  ⓐ 글자가 «자기를 담고 있던 상자»(카드)를 뚫고 나간다. 지금까지는 「평범한 넘침」으로
    #     넘어갔다 — 이웃이 글을 안 가진 도형이면 carries_content 가 False 였기 때문이다.
    #     카드는 테두리가 «보이므로» 뚫고 나간 것이 눈에 띈다. 배경과는 «담고 있는가»로 가른다.
    #  ⓑ 넘치지 않아도, 놓인 자리가 표·그림과 겹치면 겹친다(손으로 좌표를 박을 때 난다).
    burst, placed, allowed = [], [], []
    for si, shapes in slides:
        for s in shapes:
            if s["tw"] is None:
                continue
            t_r, t_b = s["l"] + max(s["tw"], s["w"]), s["t"] + max(s["th"], s["h"])
            for o in shapes:
                if o is s or o["w"] <= 0 or o["tw"] is not None:
                    continue
                if not o["framed"] or o["w"] * o["h"] > 0.75 * sw * sh_:
                    continue                      # 슬라이드 배경은 카드가 아니다
                # ⚠ «담고 있다»는 선언된 글상자가 통째로 들어간다는 뜻이다. 위 모서리만 보면
                #   표의 가로 괘선(높이 0.03in)이 글상자를 담은 것으로 읽혀 전부 오탐이 된다
                #   (2026-09-28 실측: 슬11 표에서 6건).
                holds = (o["l"] - a.tol <= s["l"] and s["l"] + s["w"] <= o["l"] + o["w"] + a.tol
                         and o["t"] - a.tol <= s["t"]
                         and s["t"] + s["h"] <= o["t"] + o["h"] + a.tol)
                over = max(t_b - (o["t"] + o["h"]), t_r - (o["l"] + o["w"]))
                if holds and over > a.minover:
                    burst.append((si, s, o, over))
                    break
            # ⓑ 넘치지 않아도, «놓인 자리»가 표·그림 위인가(손으로 좌표를 박을 때 난다).
            # ⚠ «글상자끼리»로 넓혀 봤다가 되돌렸다(2026-09-28): 고친 덱에서 오탐 31건이 나왔다.
            #   표를 글상자로 그리는 덱(kit 의 table_slide)이 많아 정상 배치가 전부 걸린다.
            #   그래서 «진짜 표·그림» 위에 놓인 경우만 본다. 글상자로 그린 표 위의 겹침은
            #   이 검사가 «못 잡는다» — 그건 렌더를 눈으로 봐야 한다(그 사고가 2026-09-28 슬11).
            # 의도한 주석(원본 그림 위 화살표·라벨)은 빌더가 도형 이름을 «overlay» 로 시작하게 붙인다.
            # 예외 목록이 없어 연구자가 요청한 표시가 매 실행 [자리 겹침] FAIL 로 남았다(2026-10-14 수업 덱 8쪽).
            # 겹침 자체는 세어서 보여 준다 — 조용히 사라지지 않게.
            if s["name"].lower().startswith("overlay"):
                if any(o is not s and (o["is_tbl"] or o["is_pic"]) for o in shapes):
                    allowed.append((si, s))
                continue
            for o in shapes:
                if o is s or not (o["is_tbl"] or o["is_pic"]):
                    continue
                # 배경으로 깐 큰 그림 위의 글상자는 «정상 레이어링»이다 — 원본 슬라이드 이미지를
                # 전폭으로 깔고 그 여백에 주석을 얹는 덱이 있다(2026-09-28 한 수업 덱 세션 보고, 5건).
                # 이 파일이 원래 갖고 있던 「배경 fill 위는 정상」 예외와 같은 부류다.
                if o["is_pic"] and o["w"] * o["h"] >= 0.5 * sw * sh_:
                    continue
                ox = min(s["l"] + s["w"], o["l"] + o["w"]) - max(s["l"], o["l"])
                oy = min(s["t"] + s["h"], o["t"] + o["h"]) - max(s["t"], o["t"])
                small = min(s["w"] * s["h"], o["w"] * o["h"])
                if ox > 0 and oy > 0 and small > 0 and (ox * oy) / small >= 0.25:
                    placed.append((si, s, o))
                    break

    if burst:
        print(chr(10) + f"[상자 밖 {len(burst)}건] 글자가 카드·상자의 테두리를 뚫고 나갑니다")
        for si, s, o, over in burst:
            print(f"  슬{si:3d} {s['name'][:22]:22s} → {o['name'][:18]:18s} 초과 {over:+.2f}in  "
                  f"{s['txt'].replace(chr(13),' / ')[:44]}")
    if placed:
        print(chr(10) + f"[자리 겹침 {len(placed)}건] 글상자가 표·그림 위에 놓였습니다")
        for si, s, o in placed:
            print(f"  슬{si:3d} {s['name'][:22]:22s} → {o['name'][:18]:18s}  "
                  f"{s['txt'].replace(chr(13),' / ')[:44]}")

    if allowed:
        print(chr(10) + f"[참고] 의도한 겹침 {len(allowed)}건(도형 이름 overlay…) — 실패로 세지 않음")

    n_text = sum(1 for _, shp in slides for s in shp if s["tw"] is not None)
    print(f"{os.path.basename(a.deck)} — 텍스트 도형 {n_text}개 (PowerPoint 실측)")

    if offslide:
        print(f"\n[슬라이드 밖 {len(offslide)}건] 글자가 화면 밖으로 나갑니다")
        for si, s, over in offslide:
            print(f"  슬{si:3d} {s['name'][:24]:24s} 초과 {over:+.2f}in  "
                  f"{s['txt'].replace(chr(13),' / ')[:52]}")
    if collide:
        print(f"\n[겹침 {len(collide)}건] 넘친 글자가 다른 도형 위에 얹힙니다")
        for si, s, o in collide:
            print(f"  슬{si:3d} {s['name'][:22]:22s} → {o['name'][:22]:22s}  "
                  f"{s['txt'].replace(chr(13),' / ')[:40]}")

    if offcenter:
        print(f"\n[의심] 라벨이 자기 배경 칸 밖으로 나갔습니다 {len(offcenter)}건")
        for si, s, c, gt, gb in offcenter[:12]:
            print(f"  슬{si:3d} {s['name'][:20]:20s} in {c['name'][:16]:16s} "
                  f"위 {gt:+.2f} / 아래 {gb:+.2f}in  "
                  f"{s['txt'].replace(chr(13),' ')[:28]}")
        print("     상자를 칸 전체로 두고 세로 가운데 정렬(MSO_ANCHOR.MIDDLE)하면 칸 높이가 "
              "바뀌어도 맞는다.")

    if a.all and spill:
        print(f"\n[참고] 박스보다 커진 텍스트 {len(spill)}건 — PowerPoint는 자르지 않으므로 "
              f"그 자체로는 문제 아님")
        for si, s, over in sorted(spill, key=lambda x: -x[2])[:15]:
            print(f"  슬{si:3d} {s['name'][:22]:22s} +{over:.2f}in  "
                  f"{s['txt'].replace(chr(13),' / ')[:44]}")

    if not offslide and not collide:
        print(f"  OK 슬라이드 밖 0건, 겹침 0건"
              f"{f'  (박스 초과 {len(spill)}건은 정상 범위)' if spill else ''}")
    return 1 if (offslide or collide or burst or placed) else 0


if __name__ == "__main__":
    sys.exit(main())
