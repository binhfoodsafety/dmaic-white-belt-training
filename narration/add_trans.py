import sys
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
import os
sys.path.insert(0, ".")
sys.path.insert(1, os.path.dirname(os.path.abspath(__file__)))
import narration
from narration import N
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
INTRO = getattr(narration, "INTRO", {1, 36}); QUESTION = getattr(narration, "QUESTION", {2, 34}); SECTION = getattr(narration, "SECTION", {8, 12, 17, 25, 29})
def xml_for(i):
    if i in INTRO: inner, fb, spd, dur = None, '<p:fade/>', "slow", None
    elif i in QUESTION: inner, fb, spd, dur = '<p14:prism/>', '<p:fade/>', "slow", "1400"
    elif i in SECTION: inner, fb, spd, dur = '<p14:gallery dir="l"/>', '<p:push dir="l"/>', "slow", "1600"
    else: inner, fb, spd, dur = None, '<p:push dir="l"/>', "med", None
    if inner is None: x = f'<p:transition xmlns:p="{P_NS}" spd="{spd}">{fb}</p:transition>'
    else:
        x = (f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:p="{P_NS}"><mc:Choice xmlns:p14="{P14}" Requires="p14">'
             f'<p:transition spd="{spd}" p14:dur="{dur}">{inner}</p:transition></mc:Choice>'
             f'<mc:Fallback><p:transition spd="{spd}">{fb}</p:transition></mc:Fallback></mc:AlternateContent>')
    return etree.fromstring(x)
prs = Presentation(sys.argv[1])
assert len(prs.slides) == len(N), (len(prs.slides), len(N))
for i, s in enumerate(prs.slides, 1):
    el = s._element
    for c in list(el):
        if c.tag == qn("p:transition") or (c.tag == f"{{{MC}}}AlternateContent" and c.find(f".//{{{P_NS}}}transition") is not None):
            el.remove(c)
    anchor = el.find(qn("p:clrMapOvr"))
    if anchor is None: anchor = el.find(qn("p:cSld"))
    anchor.addnext(xml_for(i))
    tf = s.notes_slide.notes_text_frame
    old = tf.text.strip()
    if old.startswith("Thuyết minh:"): old = old.split("\n\nGhi chú giảng viên: ", 1)[1] if "Ghi chú giảng viên: " in old else ""
    tf.text = "Thuyết minh: " + N[i] + (("\n\nGhi chú giảng viên: " + old) if old else "")
prs.save(sys.argv[2]); print("ok", len(prs.slides))
