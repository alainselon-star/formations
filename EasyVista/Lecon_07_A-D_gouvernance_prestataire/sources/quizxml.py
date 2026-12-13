# -*- coding: utf-8 -*-
import html, os, sys, random
sys.path.insert(0, os.path.dirname(__file__))
from content import MODULES
E = html.escape
def cd(t): return "<![CDATA[" + t + "]]>"
for m in MODULES:
    out = ['<?xml version="1.0" encoding="UTF-8"?>', '<quiz>',
           f'<question type="category"><category><text>$course$/top/{E(m["short"])}</text></category></question>']
    for i, (q, good, bads, slide, expl) in enumerate(m["quiz_moodle"], 1):
        out.append(f'<question type="multichoice"><name><text>{m["code"]}-Q{i:02d} {E(q[:60])}</text></name>')
        out.append(f'<questiontext format="html"><text>{cd("<p>"+E(q)+"</p>")}</text></questiontext>')
        out.append(f'<generalfeedback format="html"><text>{cd("<p>"+E(expl)+" (Diapositive "+str(slide)+")</p>")}</text></generalfeedback>')
        out.append('<defaultgrade>1</defaultgrade><penalty>0.3333333</penalty><hidden>0</hidden><single>true</single><shuffleanswers>true</shuffleanswers><answernumbering>abc</answernumbering><showstandardinstruction>0</showstandardinstruction>')
        out.append('<correctfeedback format="html"><text>Exact.</text></correctfeedback><partiallycorrectfeedback format="html"><text></text></partiallycorrectfeedback><incorrectfeedback format="html"><text>'+cd(f"Revoyez la diapositive {slide} de la leçon.")+'</text></incorrectfeedback>')
        out.append(f'<answer fraction="100" format="html"><text>{cd(E(good))}</text><feedback format="html"><text>{cd("Exact. "+E(expl))}</text></feedback></answer>')
        for b in bads:
            out.append(f'<answer fraction="0" format="html"><text>{cd(E(b))}</text><feedback format="html"><text>{cd("Non. Revoyez la diapositive "+str(slide)+".")}</text></feedback></answer>')
        out.append('</question>')
    out.append('</quiz>')
    p = os.path.join(os.path.dirname(__file__), "out", m["slug"] + "_questions.xml")
    open(p, "w", encoding="utf-8").write("\n".join(out)); print(p, len(m["quiz_moodle"]))
