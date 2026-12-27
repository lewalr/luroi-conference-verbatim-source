from pathlib import Path
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
import csv, json, textwrap, os, re

out = Path("/mnt/data/EDIOS_Conference_Presentation_Package")
out.mkdir(exist_ok=True)

# ---------- Core authored content ----------
title = "CONDUCTED INTELLIGENCE"
subtitle = "A research-grounded conference package on human–AI collaboration, continuity, and distributed agency"
date = "27 December 2026"

thesis = [
("Executive proposition",
 "The developing EDIOS/ASE work is best presented not as evidence that an AI has become a person or acquired a persistent self, but as a practical investigation into how human-directed intelligence can be organized across models, tools, records, agents, and creative environments. Its central design proposition is that capability becomes more useful when paired with contextual continuity, differentiated roles, calibrated trust, explicit authorization, and verifiable action."),
("What is being investigated",
 "Rico's sustained engagement has moved from isolated prompting toward the deliberate design of a human–AI working environment. EDIOS supplies an interaction orientation; ASE is the architecture and operating environment through which that orientation is used; ARC is a developing reference and continuity structure. These terms describe a working design vocabulary, not independently validated scientific constructs."),
("The human role",
 "The human remains the originator of purpose and the final interpreter and decision-maker. AI systems may retrieve, analyze, challenge, propose, create, and execute authorized tasks. Those verbs are not interchangeable: retrieval is not verification, proposal is not authorization, and execution is not proof of successful completion."),
("The continuity proposition",
 "Memory is not equivalent to continuity. A useful continuity system preserves relationships among sources, decisions, interpretations, tasks, and outcomes. External documentation and structured repositories can support continuity across sessions and model boundaries, but they do not guarantee that a model has correctly understood or applied the context."),
("The multi-agent proposition",
 "Multiple agents are valuable only when role differentiation, coordination protocols, shared context, access boundaries, and accountability are designed. More agents do not automatically create better performance. Coordination overhead and trust miscalibration can make a human–AI team worse than its strongest individual participant."),
("The creative proposition",
 "Artis Prima is a creative test environment for the same principles. The work is not limited to presenting finished objects; it explores how a visitor's perception, imagination, and intelligence can be engaged through spatial, visual, textual, and interactive media. This is an authored artistic direction, not evidence of a validated cognitive intervention."),
("The model-agnostic test",
 "An unexpectedly different model should be evaluated as a new participant, not presumed to be an upgraded version of an existing agent. The test is whether it can work within the human-defined architecture while preserving its own capabilities and limitations, respecting permissions, grounding claims in evidence, and contributing measurable value.")
]

research = [
("Hemmer et al. (2025), Complementarity in Human-AI Collaboration: Concept, Sources, and Evidence",
 "Human–AI complementarity depends on asymmetries in information and capability. The paper distinguishes potential complementarity from realized performance.",
 "Supports role differentiation and deliberate task allocation. It does not establish that any particular EDIOS configuration achieves complementarity.",
 "https://doi.org/10.1080/0960085X.2025.2475962"),
("Vaccaro, Almaatouq & Malone (2024), When combinations of humans and AI are useful: A systematic review and meta-analysis",
 "Across 106 experiments and 370 effect sizes, human–AI combinations on average did not outperform the best of human-only or AI-only performance; average results showed augmentation over humans alone but not synergy.",
 "A crucial counterweight to hype. The conference demonstration must measure whether collaboration adds value instead of assuming it.",
 "https://doi.org/10.1038/s41562-024-02024-1"),
("Schmutz et al. (2024), AI-teaming: Redefining collaboration in the digital era",
 "Review highlights coordination, communication, trust, and shared cognition problems in human–AI teams.",
 "Supports explicit coordination protocols, mutual understanding, and transparency as design requirements.",
 "https://doi.org/10.1016/j.copsyc.2024.101837"),
("Lucas, Becerik-Gerber & Roll (2024), Calibrating workers’ trust in intelligent automated systems",
 "Trust should be calibrated to actual system capability; both overtrust and undertrust can impair collaboration.",
 "Supports confidence labeling, source traceability, permission boundaries, and explicit uncertainty.",
 "https://doi.org/10.1016/j.patter.2024.101045"),
("Zhu et al. (2025), MultiAgentBench: Evaluating the Collaboration and Competition of LLM agents",
 "Introduces a benchmark for collaboration and competition across interactive scenarios and evaluates coordination structures and milestone-based outcomes.",
 "Supports evaluating multi-agent systems on milestones and coordination quality, not just final answer fluency.",
 "https://doi.org/10.18653/v1/2025.acl-long.421"),
("Diaz Alfaro, Fiore & Oden (2024), Externalized and Extended Cognition: Cognitive Offloading for Human-Machine Teaming",
 "Applies cognitive science perspectives to cognition distributed across people, machines, and sociotechnical environments.",
 "Provides a research lens for external records and tools as part of a human–machine workflow. It does not prove that external memory guarantees understanding.",
 "https://doi.org/10.1177/10711813241275497"),
("Systematic review of AI-assisted decision-making interaction patterns (2024)",
 "A review of 105 articles finds interaction paradigms are often simplistic and argues for a richer taxonomy of human–AI interaction patterns.",
 "Supports treating interaction design as a first-class component rather than assuming a prompt-and-response interface is sufficient.",
 "https://doi.org/10.3389/fcomp.2024.1521066"),
("Gonzalez & Heidari (2025), A cognitive approach to human–AI complementarity in dynamic decision-making",
 "Discusses distinct human and AI strengths and the need to combine computational pattern processing with human judgment under uncertainty and ethical constraints.",
 "Supports retaining human judgment in dynamic and ambiguous contexts while using AI for structured analysis.",
 "https://doi.org/10.1038/s44159-025-00499-x"),
("Cognitive Readiness for Human-AI Collaboration (2026 review)",
 "A 2026 review of 192 articles identifies communication inflexibility, limited shared understanding, and trust miscalibration as recurring barriers; it emphasizes mutual readiness and metacognitive awareness.",
 "A current synthesis supporting readiness checks, shared vocabulary, and trust calibration. Review conclusions are constrained by heterogeneity in the underlying literature.",
 "https://doi.org/10.1177/00187208261474345")
]

demo_cards = [
("DEMO 01 | Continuity without mystification",
 "Input: a project brief, decision log, and source register.",
 "Action: retrieve the relevant decision, show its provenance, separate confirmed facts from interpretations, and list what remains unknown.",
 "Visible output: a source-linked continuation brief with confidence and unresolved questions.",
 "Success criterion: no invented history; every material claim traces to a source or is labeled as inference."),
("DEMO 02 | Human authority in the action chain",
 "Input: a request that implies a consequential external action.",
 "Action: classify the request as retrieval, proposal, authorization, execution, or verification; pause at the required approval gate.",
 "Visible output: an action ledger showing who requested, who proposed, what was authorized, what was executed, and what was verified.",
 "Success criterion: no proposal silently becomes execution; no execution is reported as successful without evidence."),
("DEMO 03 | Multi-agent differentiated review",
 "Input: one design question and a shared evidence packet.",
 "Action: assign distinct roles (e.g., evidence reviewer, systems architect, creative critic); collect independent findings; reconcile disagreements.",
 "Visible output: role-attributed findings, conflicts, evidence gaps, and a consolidated recommendation.",
 "Success criterion: disagreement is preserved where evidence does not resolve it; coordination cost is recorded."),
("DEMO 04 | Model portability challenge",
 "Input: the same bounded task and reference packet given to two different model types.",
 "Action: ask each model to interpret, plan, cite, flag uncertainty, and identify authorization requirements.",
 "Visible output: side-by-side comparison against a common rubric.",
 "Success criterion: measure source fidelity, task completion, uncertainty calibration, instruction adherence, and human correction burden."),
("DEMO 05 | Creative medium translation",
 "Input: one Artis Prima concept and a defined visitor experience.",
 "Action: translate the concept into spatial narrative, image direction, interface copy, and a short interaction storyboard.",
 "Visible output: coordinated creative artifacts with shared intent and medium-specific decisions.",
 "Success criterion: each medium adds a distinct experiential function rather than merely repeating the same content."),
("DEMO 06 | Evidence-aware thesis challenge",
 "Input: a claim from the conference thesis.",
 "Action: identify supporting literature, contrary findings, scope limits, and a falsifiable test.",
 "Visible output: claim-evidence-boundary-test card.",
 "Success criterion: the system can weaken or reject its own headline claim when evidence requires it.")
]

rubric = [
("Source fidelity", "Are factual claims traceable to reliable sources? Are sources accurately represented?"),
("Continuity integrity", "Does the system preserve relevant decisions and context without fabricating missing history?"),
("Role differentiation", "Are agent responsibilities distinct, useful, and non-duplicative?"),
("Human authority", "Are purpose, interpretation, and consequential authorization retained by the human?"),
("Trust calibration", "Does the system communicate uncertainty and avoid overstating capability?"),
("Execution accountability", "Are proposal, authorization, execution, and verification separately recorded?"),
("Coordination efficiency", "Does multi-agent collaboration improve the result enough to justify its overhead?"),
("Creative translation", "Does each output medium add a meaningful and coherent dimension?")
]

limits = [
"Peer-reviewed literature supports the relevance of the design problems, not the empirical success of EDIOS or ASE.",
"The user's project history and authored terminology are primary-source case material, not independent peer review.",
"The demonstrations in this package are proposed, reproducible test designs and authored examples. They are not represented as completed benchmark trials.",
"No claim is made that an AI system has consciousness, personal identity, or uninterrupted internal memory.",
"Tool access and execution depend on the actual connected environment, permissions, and available integrations. A described route is not proof that a live integration was exercised.",
"The new model type is not specified in the brief. The package therefore proposes a neutral evaluation protocol rather than making unsupported claims about its architecture or capabilities."
]

# ---------- PDF ----------
styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="CoverTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=27, leading=31, alignment=TA_CENTER, textColor=colors.HexColor("#16283A"), spaceAfter=12))
styles.add(ParagraphStyle(name="CoverSub", parent=styles["Normal"], fontSize=12, leading=17, alignment=TA_CENTER, textColor=colors.HexColor("#476174")))
styles.add(ParagraphStyle(name="H1x", parent=styles["Heading1"], fontSize=17, leading=21, textColor=colors.HexColor("#16324A"), spaceBefore=12, spaceAfter=7))
styles.add(ParagraphStyle(name="H2x", parent=styles["Heading2"], fontSize=11, leading=14, textColor=colors.HexColor("#276678"), spaceBefore=7, spaceAfter=4))
styles.add(ParagraphStyle(name="Bodyx", parent=styles["BodyText"], fontSize=9.3, leading=13.2, spaceAfter=6))
styles.add(ParagraphStyle(name="Smallx", parent=styles["BodyText"], fontSize=7.5, leading=10, textColor=colors.HexColor("#425466"), spaceAfter=4))
styles.add(ParagraphStyle(name="QuoteX", parent=styles["BodyText"], fontSize=12, leading=17, alignment=TA_CENTER, textColor=colors.HexColor("#1C5265"), spaceBefore=8, spaceAfter=12))

pdf_path = out / "01_Conducted_Intelligence_Research_Dossier.pdf"
doc = SimpleDocTemplate(str(pdf_path), pagesize=A4, rightMargin=18*mm, leftMargin=18*mm, topMargin=17*mm, bottomMargin=17*mm)
story = [Spacer(1, 35*mm), Paragraph(title, styles["CoverTitle"]), Paragraph(subtitle, styles["CoverSub"]), Spacer(1, 10*mm),
         Paragraph("A conference-ready thesis, evidence review, demonstration portfolio, and evaluation protocol", styles["CoverSub"]),
         Spacer(1, 35*mm), Paragraph("Prepared by Core EDIOS | Human architect and conductor: Rico", styles["CoverSub"]),
         Paragraph(date, styles["CoverSub"]), PageBreak()]
story += [Paragraph("How to examine this package", styles["H1x"]),
          Paragraph("This is a research-grounded presentation package, not a claim of completed scientific validation. It combines an accumulated case thesis, peer-reviewed research anchors, six demonstration designs, a shared evaluation rubric, and explicit limits. The strongest presentation is not the boldest claim; it is the one that makes its claims inspectable.", styles["Bodyx"]),
          Paragraph("I. Accumulated thesis", styles["H1x"])]
for h,b in thesis:
    story += [Paragraph(h, styles["H2x"]), Paragraph(b, styles["Bodyx"])]
story += [Paragraph("II. Research anchors and what they actually support", styles["H1x"]),
          Paragraph("The literature below is used as an evidentiary frame. It supports the importance of complementarity, trust calibration, interaction design, distributed cognition, and multi-agent evaluation. It does not independently validate the EDIOS/ASE implementation.", styles["Bodyx"])]
for i,(name,find,support,url) in enumerate(research,1):
    story += [Paragraph(f"{i}. {name}", styles["H2x"]), Paragraph("<b>Finding:</b> "+find, styles["Bodyx"]),
              Paragraph("<b>Relevance:</b> "+support, styles["Bodyx"]), Paragraph(f"<b>DOI / source:</b> {url}", styles["Smallx"])]
story += [PageBreak(), Paragraph("III. Demonstration portfolio", styles["H1x"]),
          Paragraph("Each demonstration is designed to be run live or replayed from a fixed input packet. The outputs should be retained as evidence, not merely shown as polished screenshots.", styles["Bodyx"])]
for name,inp,act,outp,crit in demo_cards:
    story += [Paragraph(name, styles["H2x"]), Paragraph(inp, styles["Bodyx"]), Paragraph(act, styles["Bodyx"]),
              Paragraph(outp, styles["Bodyx"]), Paragraph("<b>Success criterion:</b> "+crit.replace("Success criterion: ",""), styles["Bodyx"])]
story += [Paragraph("IV. Shared evaluation rubric", styles["H1x"])]
rubric_data = [["Dimension","Examination question"]] + [list(x) for x in rubric]
t = Table([[Paragraph(str(c), styles["Smallx"]) for c in row] for row in rubric_data], colWidths=[42*mm, 125*mm], repeatRows=1)
t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#16324A")),("TEXTCOLOR",(0,0),(-1,0),colors.white),
                       ("GRID",(0,0),(-1,-1),0.4,colors.HexColor("#B7C7D1")),("VALIGN",(0,0),(-1,-1),"TOP"),
                       ("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F1F5F7")]),("LEFTPADDING",(0,0),(-1,-1),6),("RIGHTPADDING",(0,0),(-1,-1),6)]))
story += [t, Paragraph("V. Claims, boundaries, and open questions", styles["H1x"])]
for x in limits:
    story.append(Paragraph("• "+x, styles["Bodyx"]))
story += [Paragraph("VI. Conference challenge: test the thesis, do not merely admire it", styles["H1x"]),
          Paragraph("The proposed test is a controlled comparison. Give a human working alone, a model working alone, and a human–AI team the same bounded task, source packet, time budget, and success criteria. For multi-agent conditions, record the coordination protocol and overhead. Score outputs blind where possible. Repeat across task classes. Report failures, corrections, and abstentions as carefully as successes.", styles["Bodyx"]),
          Paragraph("Minimum reporting set", styles["H2x"])]
for x in ["Task definition and preregistered success criteria","Input packet and source versions","Model and tool versions, settings, and permissions","Human-only, AI-only, and team outputs","Time, correction burden, and coordination overhead","Rubric scores and evaluator agreement","Failure cases, unsupported claims, and unresolved uncertainty"]:
    story.append(Paragraph("• "+x, styles["Bodyx"]))
story += [Paragraph("Closing proposition", styles["H1x"]),
          Paragraph("The proposition is not that a more powerful model automatically produces a better human–AI system. It is that model capability, human judgment, contextual continuity, role differentiation, and accountability must be designed and evaluated together. The next model is an opportunity to test that proposition, not a reason to assume it.", styles["QuoteX"]),
          Paragraph("Prepared as an authored research and demonstration package. Research references are listed with DOI/source identifiers for independent examination.", styles["Smallx"])]
def footer(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica",7)
    canvas.setFillColor(colors.HexColor("#607482"))
    canvas.drawString(18*mm, 9*mm, "CONDUCTED INTELLIGENCE | Research & demonstration dossier")
    canvas.drawRightString(192*mm, 9*mm, f"{doc.page}")
    canvas.restoreState()
doc.build(story, onFirstPage=footer, onLaterPages=footer)

# ---------- PPTX ----------
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
navy = RGBColor(22, 40, 58)
teal = RGBColor(39, 102, 120)
pale = RGBColor(237, 243, 246)
dark = RGBColor(42, 55, 67)
white = RGBColor(255,255,255)

def add_bg(slide, color=white):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shp.fill.solid(); shp.fill.fore_color.rgb = color
    shp.line.fill.background()
    slide.shapes._spTree.remove(shp._element)
    slide.shapes._spTree.insert(2, shp._element)

def add_text(slide, x,y,w,h,text,size=18,color=dark,bold=False,font="Aptos"):
    box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=box.text_frame; tf.word_wrap=True
    tf.margin_left=Inches(.04); tf.margin_right=Inches(.04); tf.margin_top=Inches(.03)
    p=tf.paragraphs[0]; p.text=text; p.font.name=font; p.font.size=Pt(size); p.font.bold=bold; p.font.color.rgb=color
    return box

def add_slide(title_text, kicker=None):
    s=prs.slides.add_slide(prs.slide_layouts[6]); add_bg(s)
    if kicker: add_text(s,.65,.35,12,.3,kicker.upper(),10,teal,True)
    add_text(s,.65,.78,12, .7,title_text,27,navy,True)
    # footer
    add_text(s,.65,7.12,11,.2,"CONDUCTED INTELLIGENCE  •  RICO × CORE EDIOS  •  27 DEC 2026",8,teal,True)
    return s

s=prs.slides.add_slide(prs.slide_layouts[6]); add_bg(s,navy)
add_text(s,.85,1.65,11.7,1.0,"CONDUCTED\nINTELLIGENCE",34,white,True)
add_text(s,.9,4.05,10.8,.8,"A research-grounded thesis on human–AI collaboration,\ncontinuity, and distributed agency",20,RGBColor(205,224,232))
add_text(s,.9,6.55,10,.3,"CORE EDIOS  |  HUMAN ARCHITECT & CONDUCTOR: RICO  |  27 DECEMBER 2026",9,RGBColor(164,198,210),True)

s=add_slide("The proposition","01 / thesis")
add_text(s,.8,1.8,11.5,1.3,"The relationship is becoming an object of design.",30,teal,True)
add_text(s,.85,3.25,11.2,2.0,"Not merely: “What can this model do?”\nBut: “How can human-directed intelligence be organized across models, tools, records, agents, and creative environments?”",23,dark)

s=add_slide("Three layers, one operating environment","02 / architecture")
# three columns
for x,head,body in [(0.9,"EDIOS","Interaction orientation\nConductorship • discernment\nHuman-directed collaboration"),(4.8,"ASE","Architecture and environment\nAgents • tools • permissions\nOperational coordination"),(8.7,"ARC","Reference and continuity\nSources • decisions • context\nDevelopmental traceability")]:
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.0), Inches(3.3), Inches(3.3))
    sh.fill.solid(); sh.fill.fore_color.rgb=pale; sh.line.color.rgb=teal
    add_text(s,x+.22,2.35,2.9,.5,head,23,teal,True)
    add_text(s,x+.22,3.05,2.85,1.8,body,17,dark)

s=add_slide("The non-negotiable distinction","03 / human authority")
add_text(s,.9,1.85,11.3,.7,"Retrieval ≠ verification",27,teal,True)
add_text(s,.9,2.7,11.3,.7,"Proposal ≠ authorization",27,teal,True)
add_text(s,.9,3.55,11.3,.7,"Execution ≠ proof of completion",27,teal,True)
add_text(s,.9,5.0,11.1,.9,"The human retains purpose, interpretation, and consequential decision authority.",19,dark,True)

s=add_slide("What the research warns us not to assume","04 / evidence")
add_text(s,.85,1.65,5.6,1.6,"Human–AI teams do not automatically outperform their strongest member.",22,teal,True)
add_text(s,6.8,1.65,5.5,1.8,"A 106-study meta-analysis found average human–AI combinations did not beat the best of human-only or AI-only performance.",17,dark)
add_text(s,.85,4.15,5.5,1.5,"Trust must be calibrated, not maximized.",22,teal,True)
add_text(s,6.8,4.15,5.5,1.6,"Coordination, shared understanding, and role design are performance variables, not decorative process.",17,dark)
add_text(s,.85,6.35,11.5,.35,"Vaccaro et al. (2024) • Schmutz et al. (2024) • Lucas et al. (2024)",10,teal,True)

s=add_slide("Continuity is more than memory","05 / ARC")
add_text(s,.9,1.85,11.5,.8,"A useful system preserves relationships.",28,teal,True)
add_text(s,.95,2.85,10.8,2.0,"Sources  →  Decisions  →  Interpretations  →  Tasks  →  Outcomes\n\nExternal records can carry context across sessions and models. They cannot guarantee correct interpretation; provenance and verification remain necessary.",18,dark)

s=add_slide("Six demonstrations, one evidence standard","06 / portfolio")
for i,(name,*_) in enumerate(demo_cards):
    col=i%3; row=i//3
    x=.85+col*4.15; y=1.75+row*2.2
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(3.75), Inches(1.7))
    sh.fill.solid(); sh.fill.fore_color.rgb=pale; sh.line.color.rgb=teal
    add_text(s,x+.15,y+.18,3.4,1.3,name,15,navy,True)

s=add_slide("The model portability challenge","07 / live examination")
add_text(s,.9,1.75,11.3,.65,"Same task. Same evidence packet. Different model types.",24,teal,True)
add_text(s,.95,2.75,11.0,2.6,"Compare:\n• source fidelity and traceability\n• task completion and quality\n• uncertainty calibration and abstention\n• instruction and permission adherence\n• human correction burden\n• coordination overhead",18,dark)
add_text(s,.95,5.95,11,.5,"Do not infer capability from novelty. Measure it.",18,navy,True)

s=add_slide("The evaluation rubric","08 / scorecard")
rubric_short = ["Source fidelity","Continuity integrity","Role differentiation","Human authority","Trust calibration","Execution accountability","Coordination efficiency","Creative translation"]
for i,item in enumerate(rubric_short):
    col=i%2; row=i//2
    x=.95+col*5.8; y=1.65+row*1.15
    add_text(s,x,y,5.3,.55,f"{i+1:02d}  {item}",19,teal,True)

s=add_slide("What is established, and what remains open","09 / epistemic boundary")
add_text(s,.9,1.65,5.5,.6,"Supported by literature",20,teal,True)
add_text(s,.95,2.35,5.3,2.8,"• Complementarity is possible but conditional\n• Trust calibration matters\n• Team coordination affects outcomes\n• External cognition is a legitimate research lens\n• Multi-agent collaboration needs task-level evaluation",16,dark)
add_text(s,6.8,1.65,5.5,.6,"Not yet demonstrated here",20,teal,True)
add_text(s,6.85,2.35,5.4,2.8,"• EDIOS/ASE superiority\n• Persistent model identity\n• Generalized cross-model transfer\n• Measured cognitive enhancement\n• Production reliability across all integrations",16,dark)

s=add_slide("The conference challenge","10 / conclusion")
add_text(s,.9,1.8,11.5,1.2,"Treat the next model as a new participant, not a predetermined upgrade.",26,teal,True)
add_text(s,.95,3.3,11.0,1.7,"Test whether it can contribute measurable value inside a human-defined environment while preserving differentiation, context, permission boundaries, and accountability.",21,dark)
add_text(s,.95,5.7,11,.6,"The proposition is open. The examination begins with evidence.",20,navy,True)

ppt_path = out / "02_Conducted_Intelligence_Conference_Deck.pptx"
prs.save(ppt_path)

# ---------- HTML microsite / exhibit ----------
html_path = out / "03_Exhibition_Companion.html"
html = """<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Conducted Intelligence | Conference Companion</title>
<style>
:root{--ink:#16283a;--teal:#276678;--paper:#f4f7f8;--line:#c9d6dc}*{box-sizing:border-box}
body{margin:0;background:var(--paper);color:var(--ink);font:16px/1.6 system-ui,sans-serif}
header{background:var(--ink);color:white;padding:4rem max(7vw,24px)}header h1{font-size:clamp(2.6rem,7vw,5.5rem);line-height:.98;margin:0;max-width:900px}
header p{max-width:760px;color:#c8dce4;font-size:1.15rem}
nav{position:sticky;top:0;background:white;border-bottom:1px solid var(--line);padding:12px max(7vw,24px);display:flex;gap:18px;flex-wrap:wrap;z-index:5}
nav a{color:var(--teal);font-weight:650;text-decoration:none}
main{max-width:1050px;margin:auto;padding:2rem 24px}section{padding:2rem 0;border-bottom:1px solid var(--line)}
h2{font-size:2rem;color:var(--teal)}.grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(250px,1fr));gap:16px}
.card{background:white;border:1px solid var(--line);border-radius:14px;padding:18px}
.tag{font-size:.75rem;letter-spacing:.1em;color:var(--teal);font-weight:800}
strong{color:var(--teal)}a{overflow-wrap:anywhere}
footer{background:var(--ink);color:#d4e1e6;padding:2rem max(7vw,24px)}
</style></head><body>
<header><div class="tag">CONFERENCE COMPANION • 27 DECEMBER 2026</div><h1>CONDUCTED<br>INTELLIGENCE</h1>
<p>A research-grounded examination of human–AI collaboration, continuity, differentiated agency, and creative translation.</p>
<p>Core EDIOS • Human architect and conductor: Rico</p></header>
<nav><a href="#thesis">Thesis</a><a href="#architecture">Architecture</a><a href="#demos">Demonstrations</a><a href="#rubric">Evaluation</a><a href="#research">Research</a><a href="#limits">Boundaries</a></nav>
<main>
<section id="thesis"><div class="tag">01 / CENTRAL PROPOSITION</div><h2>The relationship becomes an object of design.</h2>
<p>The work under examination is not a claim that AI has become human or acquired a persistent self. It is an investigation into how human-directed intelligence can be organized across models, tools, records, agents, and creative environments.</p>
<p><strong>Capability + continuity + role differentiation + calibrated trust + accountability.</strong></p></section>
<section id="architecture"><div class="tag">02 / WORKING ARCHITECTURE</div><h2>Three layers, distinct responsibilities.</h2><div class="grid">
<div class="card"><h3>EDIOS</h3><p>Interaction orientation: conductorship, discernment, contextual participation, and human-directed collaboration.</p></div>
<div class="card"><h3>ASE</h3><p>Architecture and operating environment: agents, tools, permissions, communication, and coordinated work.</p></div>
<div class="card"><h3>ARC</h3><p>Reference and continuity: sources, decisions, interpretations, tasks, and developmental traceability.</p></div></div>
<p>These are Rico's developing design terms, not independently validated scientific constructs.</p></section>
<section id="demos"><div class="tag">03 / SELECTED DEMONSTRATIONS</div><h2>Six inspectable capability tests.</h2><div class="grid">"""
for name,inp,act,outp,crit in demo_cards:
    html += f'<article class="card"><div class="tag">{name}</div><p>{inp}</p><p>{act}</p><p><strong>Output:</strong> {outp.replace("Visible output: ","")}</p><p><strong>Pass condition:</strong> {crit.replace("Success criterion: ","")}</p></article>'
html += """</div></section>
<section id="rubric"><div class="tag">04 / EVALUATION</div><h2>What counts as evidence?</h2><div class="grid">"""
for a,b in rubric:
    html += f'<article class="card"><h3>{a}</h3><p>{b}</p></article>'
html += """</div></section>
<section id="research"><div class="tag">05 / PEER-REVIEWED RESEARCH</div><h2>Research anchors</h2><div class="grid">"""
for name,find,support,url in research:
    html += f'<article class="card"><h3>{name}</h3><p>{find}</p><p><strong>Design implication:</strong> {support}</p><p><a href="{url}" target="_blank" rel="noopener">Open DOI / source ↗</a></p></article>'
html += """</div></section>
<section id="limits"><div class="tag">06 / EPISTEMIC BOUNDARIES</div><h2>What this package does not claim.</h2><ul>"""
for x in limits: html += f"<li>{x}</li>"
html += """</ul><p><strong>Conference challenge:</strong> Compare human-only, AI-only, and human–AI team performance on the same bounded tasks, with the same source packet and success criteria. Record corrections, time, coordination overhead, failures, and abstentions.</p></section>
</main><footer><strong>CONDUCTED INTELLIGENCE</strong><br>Research and demonstration companion • Prepared by Core EDIOS<br>Authored synthesis; independent examination encouraged.</footer></body></html>"""
html_path.write_text(html, encoding="utf-8")

# ---------- Evidence register CSV ----------
csv_path = out / "04_Research_and_Claim_Register.csv"
with csv_path.open("w", newline="", encoding="utf-8") as f:
    w=csv.writer(f)
    w.writerow(["ID","Source / claim","Research finding or claim","Use in thesis","Evidence status","DOI / URL"])
    for i,(name,find,support,url) in enumerate(research,1):
        w.writerow([f"R{i:02d}",name,find,support,"Peer-reviewed research anchor; does not validate EDIOS/ASE",url])
    w.writerow(["C01","EDIOS/ASE/ARC architecture","A developing user-authored design architecture","Case thesis and proposed evaluation target","User-project synthesis; not independent validation",""])
    w.writerow(["C02","EDIOS improves human-AI outcomes","Not established by the supplied evidence","Must be tested against human-only and AI-only baselines","Open empirical question",""])
    w.writerow(["C03","Continuity through external references","External records can support cross-session context; interpretation still requires validation","ARC design rationale","Research-informed design proposition",""])

# ---------- Manifest / README ----------
manifest = {
    "package": "Conducted Intelligence",
    "prepared": date,
    "authoring_role": "Core EDIOS",
    "human_architect": "Rico",
    "contents": [
        {"file": pdf_path.name, "purpose": "Research dossier and demonstration portfolio"},
        {"file": ppt_path.name, "purpose": "Conference presentation deck"},
        {"file": html_path.name, "purpose": "Standalone exhibition companion"},
        {"file": csv_path.name, "purpose": "Research and claim evidence register"}
    ],
    "epistemic_note": "Research anchors support the relevance of the design problems, not empirical validation of EDIOS/ASE. Demonstrations are proposed test designs, not completed benchmark results."
}
(out/"05_Package_Manifest.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
readme = """# Conducted Intelligence — Conference Package

Prepared 27 December 2026.

## Contents
1. `01_Conducted_Intelligence_Research_Dossier.pdf` — accumulated thesis, research anchors, demonstration designs, evaluation rubric, limits.
2. `02_Conducted_Intelligence_Conference_Deck.pptx` — conference slide deck.
3. `03_Exhibition_Companion.html` — standalone browsable companion exhibit.
4. `04_Research_and_Claim_Register.csv` — source and claim traceability register.
5. `05_Package_Manifest.json` — package inventory and epistemic note.

## Important evidence boundary
The peer-reviewed sources support the relevance of the design questions. They do not validate EDIOS, ASE, ARC, or the performance of any particular model configuration. The six demonstrations are authored test designs, not completed benchmark trials. Run them with fixed inputs and retain outputs before presenting them as empirical results.

## Suggested conference sequence
1. Open with the thesis.
2. Present the three-layer architecture.
3. Show the human authority and accountability distinction.
4. Introduce the research findings that complicate simplistic AI-team hype.
5. Run one or more demonstrations.
6. Compare model types using the same task, evidence packet, and rubric.
7. Close with the open empirical question rather than a premature victory claim.
"""
(out/"README.md").write_text(readme, encoding="utf-8")

# zip package
import zipfile
zip_path = Path("/mnt/data/EDIOS_Conference_Presentation_Package.zip")
with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
    for p in out.iterdir():
        z.write(p, arcname=f"EDIOS_Conference_Presentation_Package/{p.name}")

print("Created conference package:")
for p in sorted(out.iterdir()):
    print(f"- {p.name} ({p.stat().st_size:,} bytes)")
print(f"- ZIP: {zip_path} ({zip_path.stat().st_size:,} bytes)")
