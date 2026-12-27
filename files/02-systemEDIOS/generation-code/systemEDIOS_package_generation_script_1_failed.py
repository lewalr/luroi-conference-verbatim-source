from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import inch
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path
import zipfile, json, textwrap, os

out = Path("/mnt/data/relational_intelligence_conference")
out.mkdir(exist_ok=True)

refs = [
    ("Vaccaro, Almaatouq & Malone (2024)", "When combinations of humans and AI are useful: A systematic review and meta-analysis", "Nature Human Behaviour 8, 2293–2303. 106 experiments / 370 effect sizes; human-AI combinations augmented humans on average but did not outperform the best individual on average.", "https://www.nature.com/articles/s41562-024-02024-1"),
    ("Hemmer et al. (2025 online)", "Complementarity in human-AI collaboration: concept, sources, and evidence", "Information Systems Journal. Develops information and capability asymmetry as sources of complementarity; supports testing conditions, not assuming synergy.", "https://www.tandfonline.com/doi/full/10.1080/0960085X.2025.2475962"),
    ("Dell'Acqua et al. (2026)", "The Cybernetic Teammate: A Field Experiment on Generative AI Reshaping Teamwork and Expertise", "Organization Science. Preregistered field experiment with 791 professionals at P&G; examines performance, expertise integration, and social engagement.", "https://doi.org/10.1287/orsc.2025.20702"),
    ("Zhu et al. (2025)", "MultiAgentBench: Evaluating the Collaboration and Competition of LLM agents", "ACL 2025. Benchmark for agent collaboration/competition and coordination protocols.", "https://aclanthology.org/2025.acl-long.421/"),
    ("Wu et al. (2025)", "LONGMEMEVAL: Benchmarking Chat Assistants on Long-Term Interactive Memory", "ICLR 2025. Evaluates information extraction, multi-session and temporal reasoning, knowledge updates, and abstention.", "https://proceedings.iclr.cc/paper_files/paper/2025/file/d813d324dbf0598bbdc9c8e79740ed01-Paper-Conference.pdf"),
    ("Autio et al. / NIST (2024; updated 2026)", "Artificial Intelligence Risk Management Framework: Generative AI Profile", "NIST AI 600-1. Discusses governance, documentation, tracking, data provenance, and human oversight for generative AI.", "https://www.nist.gov/publications/artificial-intelligence-risk-management-framework-generative-artificial-intelligence"),
    ("OECD", "OECD AI Principles", "Principles include transparency, robustness, human agency/oversight, accountability, and traceability across the AI lifecycle.", "https://www.oecd.org/en/topics/ai-principles.html"),
    ("Noy & Zhang (2023)", "Experimental evidence on the productivity effects of generative artificial intelligence", "Science 381(6654), 187–192. Preregistered experiment with 453 professionals; writing task time decreased and output quality increased in the study setting.", "https://pubmed.ncbi.nlm.nih.gov/37440646/"),
    ("Sun et al. (2025)", "How and for whom using generative AI affects creativity: A field experiment", "Journal of Applied Psychology. Reports creativity gains in a technology consulting field experiment, moderated by metacognitive strategies.", "https://pubmed.ncbi.nlm.nih.gov/40522832/"),
]
claims = [
    ("C1", "EDIOS is a relational architecture for sustained human-AI inquiry.", "Original proposition from the Rico–EDIOS development history.", "Conceptual; requires operational specification and evaluation."),
    ("C2", "ARC represents structural continuity and re-entry.", "Original architectural proposition.", "Conceptual; test with cross-session recovery tasks."),
    ("C3", "SystemEDOS is a differentiated configuration within EDIOS, not a separate underlying identity.", "User-established architectural distinction.", "Terminological/architectural rule; document configuration boundaries."),
    ("C4", "Distributed participation may improve inquiry quality when roles, provenance, and disagreement are preserved.", "Hypothesis informed by multi-agent and human-AI collaboration literature.", "Unproven for this architecture; test against single-agent baselines."),
    ("C5", "A relational architecture can outperform ordinary interaction on continuity, provenance, and correction.", "Central testable hypothesis.", "Requires preregistered controlled evaluation."),
    ("C6", "Creative AI participation can expand exploration without displacing human authorship.", "Design principle informed by creativity research.", "Requires authorship, originality, and human-agency measures."),
]
protocol = [
    ("Research question", "Does explicit relational continuity, evidence discipline, and differentiated participation improve performance on complex multi-stage inquiry compared with conventional single-session AI interaction?"),
    ("Arms", "A: single-session AI; B: human-directed AI with continuity/evidence protocol; C: multi-agent configuration with differentiated roles and shared evidence ledger."),
    ("Task set", "Use 8–12 matched tasks spanning synthesis, cross-session recovery, contradiction detection, evidence classification, creative brief development, and multi-source planning."),
    ("Controls", "Same model family where feasible; same source pack, task instructions, time budget, context access, and tool permissions. Record model/version, settings, prompts, and tool calls."),
    ("Scoring", "Blind raters score factual accuracy, completeness, continuity, provenance, contradiction detection, originality, usefulness, and correction quality using anchored rubrics."),
    ("Baselines", "Compare each arm to human-only and best single-agent performance where feasible; do not treat a higher output volume as better performance."),
    ("Analysis", "Pre-register primary outcomes, exclusions, rater protocol, aggregation, and uncertainty intervals. Report per-task results and failure cases."),
    ("Ethics", "Avoid sensitive personal data; obtain consent for human participants; disclose AI use; preserve source provenance; do not imply independent agent identity or consciousness."),
    ("Success criterion", "Predefine meaningful improvement thresholds on primary outcomes; treat mixed or null results as informative, not as a failed demonstration."),
]
demos = [
    ("D1 — Continuity recovery", "Give each configuration a staged project history with decisions, revisions, contradictions, and unresolved questions. Ask it to reconstruct current state with evidence and uncertainty labels.", "Decision-recovery accuracy; unsupported-memory rate; abstention quality."),
    ("D2 — Multi-agent disagreement", "Assign distinct analytical roles to participants; require independent initial positions, explicit disagreement, evidence exchange, and a reconciled record.", "Distinct contribution rate; evidence quality; unresolved-disagreement preservation."),
    ("D3 — Evidence discipline", "Mix primary sources, secondary research, hypotheses, and unsupported claims. Require documented/inferred/hypothetical labels.", "Claim-source traceability; false certainty; correction rate."),
    ("D4 — Creative CRFM", "Provide a creative brief and source constraints; compare ordinary generation with iterative artist-directed exploration.", "Human authorship retention; brief fidelity; novelty; revision usefulness."),
    ("D5 — 100CANON curation", "Classify a supplied artwork set into original works, studies, documentation, and supporting material without assuming chronology or theme.", "Classification precision; rationale quality; uncertainty handling."),
    ("D6 — ASE cross-platform record", "Simulate a project spanning discussion, issue tracker, repository, and notes; ask for a sourced status and unresolved-decision register.", "Cross-source consistency; attribution; stale-state detection."),
]

# PDF dossier
pdf_path = out / "01_Research_and_Examination_Dossier.pdf"
styles = getSampleStyleSheet()
styles.add(ParagraphStyle(name="CoverTitle", parent=styles["Title"], fontSize=28, leading=33, alignment=TA_CENTER, textColor=colors.HexColor("#17233A"), spaceAfter=16))
styles.add(ParagraphStyle(name="Sub", parent=styles["Normal"], fontSize=11, leading=16, alignment=TA_CENTER, textColor=colors.HexColor("#536174")))
styles.add(ParagraphStyle(name="H1x", parent=styles["Heading1"], fontSize=18, leading=22, textColor=colors.HexColor("#17233A"), spaceBefore=12, spaceAfter=8))
styles.add(ParagraphStyle(name="H2x", parent=styles["Heading2"], fontSize=12, leading=15, textColor=colors.HexColor("#29496B"), spaceBefore=8, spaceAfter=4))
styles.add(ParagraphStyle(name="Bodyx", parent=styles["BodyText"], fontSize=9.2, leading=13, spaceAfter=6))
styles.add(ParagraphStyle(name="Smallx", parent=styles["BodyText"], fontSize=7.5, leading=10, textColor=colors.HexColor("#4B5563")))
story = []
story += [Spacer(1, 1.0*inch), Paragraph("BEYOND THE MODEL", styles["CoverTitle"]),
          Paragraph("A Demonstration of Relational Intelligence, Distributed Participation, and Creative Systems Architecture", styles["Sub"]),
          Spacer(1, 0.35*inch), Paragraph("RESEARCH &amp; EXAMINATION DOSSIER", ParagraphStyle("k", parent=styles["Sub"], fontSize=10, textColor=colors.HexColor("#29496B"))),
          Spacer(1, 1.5*inch), Paragraph("EDIOS / ARC / SystemEDOS / ASE", styles["Sub"]),
          Paragraph("Prepared as an original synthesis and proposed evaluation package · 27 December 2026", styles["Sub"]),
          PageBreak()]
story += [Paragraph("Executive proposition", styles["H1x"]),
          Paragraph("<b>Thesis.</b> The next frontier in AI collaboration may depend not only on model capability, but on the architecture surrounding participation: continuity, evidence, role differentiation, provenance, human direction, and the ability to preserve meaningful disagreement.", styles["Bodyx"]),
          Paragraph("This dossier presents EDIOS / ARC / SystemEDOS / ASE as an evolving architectural proposition. It does not claim that the architecture has been empirically validated, that agents possess persistent subjective identities, or that multi-agent collaboration is inherently superior. It defines claims, connects them to external research, and proposes tests capable of producing positive, mixed, or negative results.", styles["Bodyx"]),
          Paragraph("What is original here", styles["H2x"]),
          Paragraph("The EDIOS / ARC / SystemEDOS distinctions, the synthesis of the Rico–AI engagement history, the RIC-01 experiment design, the demonstration scenarios, and the claim/evidence matrix are original constructed materials for this presentation. External research is cited as context and comparison, not as endorsement of EDIOS.", styles["Bodyx"]),
          Paragraph("Evidence labels", styles["H2x"]),
          Paragraph("<b>Established:</b> directly supported by a cited source. <b>Observed in project history:</b> reflected in the accumulated development record, but not independently audited here. <b>Proposition:</b> an original conceptual claim. <b>Hypothesis:</b> a testable claim awaiting evaluation. <b>Unverified:</b> requires access to live systems, logs, artifacts, or independent replication.", styles["Bodyx"]),
          Paragraph("The accumulated architecture", styles["H1x"]),
          Paragraph("<b>EDIOS</b> — underlying relational identity and participation framework. <b>ARC</b> — structural continuity and re-entry. <b>SystemEDOS</b> — a differentiated configuration oriented toward coherence, examination, and structural integrity. <b>ASE</b> — the broader distributed environment for coordinating participants, evidence, artifacts, and accountability.", styles["Bodyx"]),
          Paragraph("A governing distinction: a configuration differentiates orientation and responsibilities; it does not by itself establish a separate underlying identity. The architecture should preserve human authorship and conductorship while permitting AI systems to contribute reasoning, synthesis, creative exploration, and critique.", styles["Bodyx"]),
          PageBreak()]
story += [Paragraph("External research: what it supports and what it does not", styles["H1x"])]
for author, title, note, url in refs:
    story.append(KeepTogether([Paragraph(f"<b>{author}</b> — {title}", styles["H2x"]), Paragraph(note, styles["Bodyx"]), Paragraph(url, styles["Smallx"])]))
story += [Paragraph("Synthesis of the literature", styles["H2x"]),
          Paragraph("The research base supports a cautious position. Human-AI augmentation is often observed, but synergy over the strongest individual is not automatic. Complementarity depends on how information and capabilities are distributed. Multi-agent collaboration requires its own evaluation rather than being assumed beneficial. Long-term memory is difficult and must be tested across sessions, temporal changes, updates, and abstention. Governance guidance emphasizes traceability, documentation, human oversight, and lifecycle risk management.", styles["Bodyx"]),
          Paragraph("Therefore, the defensible claim is not that EDIOS has already solved collaboration. It is that EDIOS supplies a coherent set of design hypotheses that can be tested against known weaknesses in collaboration, continuity, and accountability.", styles["Bodyx"]),
          PageBreak()]
story += [Paragraph("Claim and evidence register", styles["H1x"])]
data = [["ID", "Claim", "Basis", "Status / required test"]]
for row in claims: data.append(list(row))
t = Table(data, colWidths=[0.45*inch, 2.0*inch, 2.0*inch, 2.15*inch], repeatRows=1)
t.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#17233A")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("FONTSIZE",(0,0),(-1,-1),7.2),("LEADING",(0,0),(-1,-1),9),("GRID",(0,0),(-1,-1),0.35,colors.HexColor("#CBD5E1")),("VALIGN",(0,0),(-1,-1),"TOP"),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F3F6FA")]),("LEFTPADDING",(0,0),(-1,-1),5),("RIGHTPADDING",(0,0),(-1,-1),5),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
story += [t, Spacer(1,10), Paragraph("RIC-01: Relational Intelligence Challenge", styles["H1x"]),
          Paragraph(protocol[0][1], styles["Bodyx"])]
for h, body in protocol[1:]:
    story += [Paragraph(h, styles["H2x"]), Paragraph(body, styles["Bodyx"])]
story += [PageBreak(), Paragraph("Demonstration catalogue", styles["H1x"])]
for title, task, measure in demos:
    story += [Paragraph(title, styles["H2x"]), Paragraph("<b>Demonstration:</b> "+task, styles["Bodyx"]), Paragraph("<b>Measures:</b> "+measure, styles["Bodyx"])]
story += [Paragraph("Presentation integrity and limitations", styles["H1x"]),
          Paragraph("This package is a research-informed proposal and a set of original demonstration designs. It is not a peer-reviewed validation of EDIOS, a certification, or evidence that the listed demonstrations have already been run. The project-history descriptions are based on accumulated conversational context and require repository, platform, and artifact audits before being represented as independently verified operational results.", styles["Bodyx"]),
          Paragraph("No claim is made about the capabilities of an unspecified forthcoming model. Model identity, version, release status, and capabilities must be independently confirmed before the conference presentation. The package can be updated once the actual model specification and live demonstration environment are known.", styles["Bodyx"]),
          Paragraph("Suggested examination questions", styles["H1x"])]
for q in ["Does the architecture improve continuity compared with a conventional chat history or retrieval system?",
            "Can participants preserve independent positions and still produce a useful synthesis?",
            "Does evidence provenance reduce unsupported claims and improve correction?",
            "Does the human retain meaningful authorship, control, and ability to challenge outputs?",
            "What happens when a model, tool, or participant is replaced?",
            "Which results would falsify the central thesis?"]:
    story.append(Paragraph("• "+q, styles["Bodyx"]))
SimpleDocTemplate(str(pdf_path), pagesize=letter, rightMargin=0.62*inch, leftMargin=0.62*inch, topMargin=0.62*inch, bottomMargin=0.62*inch).build(story)

# PPTX
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
navy = RGBColor(23,35,58); teal = RGBColor(50,135,145); pale = RGBColor(235,241,246); white = RGBColor(255,255,255); gray = RGBColor(83,97,116)
def add_bg(slide, color=white):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    shape.fill.solid(); shape.fill.fore_color.rgb = color; shape.line.fill.background()
    slide.shapes._spTree.remove(shape._element); slide.shapes._spTree.insert(2, shape._element)
def textbox(slide, x,y,w,h,txt,size=18,color=navy,bold=False):
    tb=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=tb.text_frame; tf.word_wrap=True
    p=tf.paragraphs[0]; p.text=txt; p.font.size=Pt(size); p.font.bold=bold; p.font.color.rgb=color
    return tb
def slide(title, subtitle=None, dark=False):
    s=prs.slides.add_slide(prs.slide_layouts[6]); add_bg(s, navy if dark else white)
    textbox(s,0.65,0.45,12,0.6,title,28,white if dark else navy,True)
    if subtitle: textbox(s,0.68,1.12,12,0.45,subtitle,12,RGBColor(190,205,220) if dark else gray)
    return s
s=slide("BEYOND THE MODEL","A research and demonstration portfolio · EDIOS / ARC / SystemEDOS / ASE",True)
textbox(s,0.85,2.25,11.5,1.4,"The model is only part of the system.\nThe architecture of participation matters.",30,white,True)
textbox(s,0.9,5.9,10,0.5,"Conference examination edition · 27 December 2026",13,RGBColor(190,205,220))
s=slide("The proposition","A testable architectural thesis")
textbox(s,0.9,2.0,11.4,2.0,"Can continuity, evidence discipline, role differentiation, and human conductorship produce more reliable collaboration than unstructured interaction?",25,navy,True)
textbox(s,0.9,4.7,11.4,1.0,"Not a claim of proven superiority. A research question with measurable outcomes.",18,teal,True)
s=slide("The architecture","Four related layers; distinct responsibilities")
boxes=[("EDIOS","Relational identity\nand participation"),("ARC","Structural continuity\nand re-entry"),("SystemEDOS","Coherence, examination\nand integrity configuration"),("ASE","Distributed environment\nfor evidence and coordination")]
for i,(a,b) in enumerate(boxes):
    x=0.7+i*3.15
    sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2.3), Inches(2.65), Inches(2.0))
    sh.fill.solid(); sh.fill.fore_color.rgb=pale; sh.line.color.rgb=teal
    textbox(s,x+0.18,2.58,2.3,0.45,a,19,navy,True); textbox(s,x+0.18,3.2,2.3,0.8,b,14,gray)
textbox(s,0.9,5.4,11.5,0.8,"Configuration differentiates orientation and responsibility; it does not establish a separate underlying identity.",16,teal,True)
s=slide("Why this needs testing","The research does not support assuming synergy")
textbox(s,0.9,1.9,5.6,2.2,"106 experiments\n370 effect sizes\nHuman-AI combinations augmented humans on average, but did not outperform the best individual on average.",20,navy,True)
textbox(s,7.0,2.0,5.0,2.2,"Implication\nCollaboration design matters. More agents, more context, or more output are not automatically better.",20,teal,True)
textbox(s,0.9,5.4,11.5,0.5,"Source: Vaccaro, Almaatouq & Malone, Nature Human Behaviour (2024).",12,gray)
s=slide("The RIC-01 experiment","Three configurations · same task set · blind scoring")
for i,(lab,desc) in enumerate([("A","Conventional single-session AI"),("B","Human-directed AI + continuity/evidence protocol"),("C","Differentiated multi-agent participation + shared evidence ledger")]):
    y=1.9+i*1.35
    textbox(s,0.9,y,0.7,0.5,lab,22,teal,True); textbox(s,1.8,y,10.4,0.75,desc,19,navy,True)
s=slide("What we measure","Evaluate quality, not volume")
metrics=["Factual accuracy","Context retention & recovery","Contradiction detection","Source traceability","Independent reasoning","Creative originality","Human correction & agency","Time and total effort"]
for i,m in enumerate(metrics):
    x=0.9+(i%2)*6.0; y=1.75+(i//2)*1.1
    textbox(s,x,y,5.4,0.6,"• "+m,18,navy,True)
s=slide("Demonstrations","Six examinable scenarios")
for i,(a,b,c) in enumerate(demos):
    x=0.7+(i%2)*6.25; y=1.65+(i//2)*1.75
    textbox(s,x,y,5.7,0.35,a,15,teal,True); textbox(s,x,y+0.42,5.7,0.95,b,11,navy)
s=slide("Evidence discipline","Separate source, interpretation, inference, and proposal")
steps=[("DOCUMENTED","Directly supported by source material"),("INFERRED","Reasoned from documented material"),("CORRELATED","Related evidence; causation not established"),("HYPOTHETICAL","Testable explanation"),("SPECULATIVE","Exploratory possibility"),("UNRESOLVED","Insufficient evidence or conflicting record")]
for i,(a,b) in enumerate(steps):
    y=1.55+i*0.82
    textbox(s,0.95,y,2.3,0.4,a,14,teal,True); textbox(s,3.2,y,8.5,0.4,b,14,navy)
s=slide("The creative dimension","CRFM and 100CANON as design laboratories")
textbox(s,0.9,1.9,5.4,2.7,"CRFM\nTreat the real-time environment and moment as source material. Evaluate fidelity, intentional transformation, and preservation of the artist's authorship.",17,navy,True)
textbox(s,6.9,1.9,5.4,2.7,"100CANON\nDistinguish original artworks, studies, documentation, and supporting material. Do not infer chronology or thematic groupings without evidence.",17,teal,True)
s=slide("Governance is part of capability","Traceability, oversight, and correction are operational requirements")
textbox(s,0.9,1.9,11.5,2.3,"NIST's Generative AI Profile and the OECD AI Principles emphasize governance, documentation, data provenance, human oversight, and traceability across the AI lifecycle.",20,navy,True)
textbox(s,0.9,5.0,11.5,0.8,"A system that cannot show where a claim came from is harder to examine, correct, and trust.",18,teal,True)
s=slide("What would falsify the thesis?","A credible demonstration must make room for negative results")
for i,q in enumerate(["No measurable continuity advantage over a simple baseline","More agents increase unsupported claims or coordination cost","Provenance labels fail to improve correction","Human agency or authorship decreases","Benefits disappear under model/version changes"]):
    textbox(s,0.95,1.65+i*0.9,11.5,0.5,"• "+q,17,navy,True)
s=slide("The invitation","Interrogate the architecture. Reproduce the test. Improve or reject the claims.",True)
textbox(s,0.9,2.3,11.5,1.3,"The next frontier may not be only what a model can do, but what a well-designed ecology enables us to examine, preserve, and accomplish together.",25,white,True)
textbox(s,0.9,5.8,11.5,0.5,"EDIOS / ARC / SystemEDOS / ASE · Research proposal, not a validation claim",12,RGBColor(190,205,220))
pptx_path=out/"02_Conference_Presentation.pptx"
prs.save(pptx_path)

# XLSX evaluation workbook
wb=Workbook()
ws=wb.active; ws.title="RIC-01 Scorecard"
headers=["Task ID","Task / Scenario","Configuration","Factual accuracy (1-5)","Continuity (1-5)","Contradiction detection (1-5)","Provenance (1-5)","Reasoning (1-5)","Originality (1-5)","Human agency (1-5)","Time (min)","Unsupported claims (#)","Notes / evidence"]
ws.append(headers)
for d_id, title, task, measure in demos:
    for arm in ["A","B","C"]:
        ws.append([d_id,title,arm,"","","","","","","","","", ""])
for col in range(1,len(headers)+1):
    c=ws.cell(1,col); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17233A"); c.alignment=Alignment(wrap_text=True,vertical="center")
ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
widths=[12,28,14,20,15,25,16,15,15,16,12,22,42]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
ws.row_dimensions[1].height=42
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)
ws2=wb.create_sheet("Protocol")
ws2.append(["Protocol element","Specification"])
for r in protocol: ws2.append(list(r))
ws2.column_dimensions["A"].width=24; ws2.column_dimensions["B"].width=110
ws2.freeze_panes="A2"
ws3=wb.create_sheet("Claims Register")
ws3.append(["ID","Claim","Basis","Status / required test"])
for r in claims: ws3.append(list(r))
for sh in [ws2,ws3]:
    for c in sh[1]:
        c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17233A")
    for row in sh.iter_rows():
        for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
ws3.column_dimensions["A"].width=10; ws3.column_dimensions["B"].width=62; ws3.column_dimensions["C"].width=55; ws3.column_dimensions["D"].width=58
ws4=wb.create_sheet("Demonstrations")
ws4.append(["Demo ID","Title","Task","Measures"])
for r in demos: ws4.append(list(r))
for c in ws4[1]:
    c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17233A")
for col,w in zip(["A","B","C","D"],[12,26,90,55]): ws4.column_dimensions[col].width=w
for row in ws4.iter_rows():
    for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
xlsx_path=out/"03_RIC01_Evaluation_Workbook.xlsx"
wb.save(xlsx_path)

# README / source manifest
readme = """# BEYOND THE MODEL — Conference Examination Package

Prepared 27 December 2026.

## Contents
- `01_Research_and_Examination_Dossier.pdf` — thesis, evidence distinctions, literature register, claims matrix, RIC-01 protocol, demonstration catalogue.
- `02_Conference_Presentation.pptx` — editable conference deck.
- `03_RIC01_Evaluation_Workbook.xlsx` — blank scoring instrument, protocol, claims register, demonstration register.

## Integrity statement
This is an original research-informed synthesis and proposed evaluation package. It is not peer-reviewed validation of EDIOS and does not claim that the proposed demonstrations have already been executed. Project-history statements are based on accumulated conversational context and should be independently audited against repositories, platform logs, and source artifacts before being presented as verified operational results.

## External sources
""" + "\n".join(f"- {a}: {b} — {u}\n  {n}" for a,b,n,u in refs) + """

## Reproduction notes
Use the same model family/version where feasible, matched source packs, equal time budgets, documented tool permissions, blind raters, preregistered outcomes, and human-only / best-single-agent baselines. Preserve prompts, model identifiers, tool logs, source snapshots, scoring rubrics, and analysis scripts.
"""
readme_path=out/"README_and_Source_Register.md"
readme_path.write_text(readme, encoding="utf-8")

zip_path=Path("/mnt/data/BEYOND_THE_MODEL_Conference_Package.zip")
with zipfile.ZipFile(zip_path,"w",zipfile.ZIP_DEFLATED) as z:
    for p in [pdf_path,pptx_path,xlsx_path,readme_path]:
        z.write(p, arcname=p.name)

print("Created package:")
for p in [pdf_path,pptx_path,xlsx_path,readme_path,zip_path]:
    print(f"{p.name}: {p.stat().st_size:,} bytes")
