#!/usr/bin/env python3
"""변환된 서식 pptx 후처리.
- 레이아웃에 없는 고아 플레이스홀더를 샘플 슬라이드에서 제거(항상 수행)
- --slim NAME : 해당 레이아웃에서 그림·장식성 도형·여분 플레이스홀더를 빼고 제목(idx0)·본문(idx1)·쪽번호만 남김
- --drop-layout NAME : 레이아웃과 그 레이아웃을 쓰는 샘플 슬라이드 삭제
- --rename OLD=NEW : 레이아웃 이름 변경
- --trim-agenda : '목차 N개' 레이아웃에서 줄어든 항목의 여분 플레이스홀더 제거(기본 규칙: 항목당 마지막 칸 idx 12~14)
사용: python3 cleanup_template.py in.pptx out.pptx --slim "본문" --drop-layout "본문 2" --rename "본문=본문(설명용)"
"""
import argparse
from pptx import Presentation

PAGE = 4294967295


def drop_orphans(prs):
    n = 0
    for s in prs.slides:
        idxs = {x.placeholder_format.idx for x in s.slide_layout.placeholders}
        for x in list(s.placeholders):
            if x.placeholder_format.idx not in idxs:
                x._element.getparent().remove(x._element); n += 1
    return n


def slim(layout):
    for s in list(layout.shapes):
        if s.is_placeholder:
            i = s.placeholder_format.idx
            if i in (0, 1, PAGE) or s.name.lower().startswith(('slide number', 'page')):
                continue
            s._element.getparent().remove(s._element)
        elif s.shape_type == 13 or s.name.startswith(('강조', '번호', '현재', '단계', '그림')):
            s._element.getparent().remove(s._element)
    for s in layout.placeholders:
        if s.placeholder_format.idx == 1:
            s.left, s.top, s.width, s.height = 640080, 1828800, 10911535, 4297680


def drop_layout(prs, name):
    lst = prs.slides._sldIdLst
    for sid, s in list(zip(list(lst), list(prs.slides))):
        if s.slide_layout.name == name:
            prs.part.drop_rel(sid.rId); lst.remove(sid)
    for l in list(prs.slide_layouts):
        if l.name == name:
            prs.slide_layouts.remove(l)


def trim_agenda(prs):
    rm = {'목차 3개': {14}, '목차 2개': {13, 14}, '목차 1개': {12, 13, 14}}
    for l in prs.slide_layouts:
        for s in list(l.placeholders):
            if l.name in rm and s.placeholder_format.idx in rm[l.name]:
                s._element.getparent().remove(s._element)


def main():
    a = argparse.ArgumentParser()
    a.add_argument('src'); a.add_argument('out')
    a.add_argument('--slim', action='append', default=[])
    a.add_argument('--drop-layout', action='append', default=[])
    a.add_argument('--rename', action='append', default=[])
    a.add_argument('--trim-agenda', action='store_true')
    o = a.parse_args()
    p = Presentation(o.src)
    for n in o.drop_layout: drop_layout(p, n)
    for l in p.slide_layouts:
        if l.name in o.slim: slim(l)
    if o.trim_agenda: trim_agenda(p)
    for r in o.rename:
        old, new = r.split('=', 1)
        for l in p.slide_layouts:
            if l.name == old: l.name = new
    print('고아 플레이스홀더 제거:', drop_orphans(p), '개')
    p.save(o.out)
    for i, l in enumerate(p.slide_layouts):
        print(i, l.name, len(l.placeholders))


if __name__ == '__main__':
    main()
