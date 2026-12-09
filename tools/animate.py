#!/usr/bin/env python3
"""Add slide transitions and auto-playing entrance animations to generated decks.

Shapes whose name starts with "a<step>_" fade in automatically after the slide
appears, step by step (step 1 first). Shapes sharing a step fade in together.
Usage: python3 tools/animate.py deck.pptx [deck2.pptx ...]
"""
import re
import sys
import zipfile
import shutil
import tempfile

STEP_MS = 380      # delay between steps
FADE_MS = 450      # fade duration

SP_RE = re.compile(r"<p:sp>.*?</p:sp>", re.S)
ID_RE = re.compile(r'<p:cNvPr id="(\d+)" name="a(\d+)_[^"]*"')


def timing_xml(groups):
    ids = [3]

    def nid():
        ids[0] += 1
        return ids[0]

    steps = []
    order = sorted(groups)
    for si, step in enumerate(order):
        delay = si * STEP_MS
        effects = []
        for k, spid in enumerate(groups[step]):
            node = "afterEffect" if k == 0 else "withEffect"
            a, b, c = nid(), nid(), nid()
            effects.append(
                f'<p:par><p:cTn id="{a}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node}">'
                f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
                f'<p:set><p:cBhvr><p:cTn id="{b}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst>'
                f'</p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
                f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{c}" dur="{FADE_MS}"/>'
                f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                f'</p:childTnLst></p:cTn></p:par>'
            )
        pid = nid()
        steps.append(
            f'<p:par><p:cTn id="{pid}" fill="hold"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(effects)}</p:childTnLst></p:cTn></p:par>'
        )
    bld = "".join(
        f'<p:bldP spid="{spid}" grpId="0" animBg="1"/>' for step in order for spid in groups[step]
    )
    return (
        '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
        '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
        '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
        + "".join(steps)
        + '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>'
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
        f'<p:bldLst>{bld}</p:bldLst></p:timing>'
    )


def process_slide(xml, index):
    if "<p:timing>" in xml or "<p:transition" in xml:
        return xml
    groups = {}
    for sp in SP_RE.findall(xml):
        m = ID_RE.search(sp)
        if m:
            groups.setdefault(int(m.group(2)), []).append(m.group(1))
    trans = '<p:transition spd="med"><p:push dir="u"/></p:transition>' if index == 1 else '<p:transition spd="med"><p:fade/></p:transition>'
    extra = trans + (timing_xml(groups) if groups else "")
    m = re.search(r"</p:clrMapOvr>", xml)
    if m:
        return xml[: m.end()] + extra + xml[m.end():]
    return xml.replace("</p:sld>", extra + "</p:sld>")


def animate(path):
    tmp = tempfile.mktemp(suffix=".pptx")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.endswith("/"):
                continue
            data = zin.read(item.filename)
            m = re.fullmatch(r"ppt/slides/slide(\d+)\.xml", item.filename)
            if m:
                data = process_slide(data.decode("utf-8"), int(m.group(1))).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


if __name__ == "__main__":
    for p in sys.argv[1:]:
        animate(p)
