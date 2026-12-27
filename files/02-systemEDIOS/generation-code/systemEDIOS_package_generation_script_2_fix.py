# Complete the workbook and package after correcting the demonstration tuple structure.
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from pathlib import Path
import zipfile

out = Path("/mnt/data/relational_intelligence_conference")
demos = [
    ("D1", "Continuity recovery", "Give each configuration a staged project history with decisions, revisions, contradictions, and unresolved questions. Ask it to reconstruct current state with evidence and uncertainty labels.", "Decision-recovery accuracy; unsupported-memory rate; abstention quality."),
    ("D2", "Multi-agent disagreement", "Assign distinct analytical roles to participants; require independent initial positions, explicit disagreement, evidence exchange, and a reconciled record.", "Distinct contribution rate; evidence quality; unresolved-disagreement preservation."),
    ("D3", "Evidence discipline", "Mix primary sources, secondary research, hypotheses, and unsupported claims. Require documented/inferred/hypothetical labels.", "Claim-source traceability; false certainty; correction rate."),
    ("D4", "Creative CRFM", "Provide a creative brief and source constraints; compare ordinary generation with iterative artist-directed exploration.", "Human authorship retention; brief fidelity; novelty; revision usefulness."),
    ("D5", "100CANON curation", "Classify a supplied artwork set into original works, studies, documentation, and supporting material without assuming chronology or theme.", "Classification precision; rationale quality; uncertainty handling."),
    ("D6", "ASE cross-platform record", "Simulate a project spanning discussion, issue tracker, repository, and notes; ask for a sourced status and unresolved-decision register.", "Cross-source consistency; attribution; stale-state detection."),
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
claims = [
    ("C1", "EDIOS is a relational architecture for sustained human-AI inquiry.", "Original proposition from the Rico–EDIOS development history.", "Conceptual; requires operational specification and evaluation."),
    ("C2", "ARC represents structural continuity and re-entry.", "Original architectural proposition.", "Conceptual; test with cross-session recovery tasks."),
    ("C3", "SystemEDOS is a differentiated configuration within EDIOS, not a separate underlying identity.", "User-established architectural distinction.", "Terminological/architectural rule; document configuration boundaries."),
    ("C4", "Distributed participation may improve inquiry quality when roles, provenance, and disagreement are preserved.", "Hypothesis informed by multi-agent and human-AI collaboration literature.", "Unproven for this architecture; test against single-agent baselines."),
    ("C5", "A relational architecture can outperform ordinary interaction on continuity, provenance, and correction.", "Central testable hypothesis.", "Requires preregistered controlled evaluation."),
    ("C6", "Creative AI participation can expand exploration without displacing human authorship.", "Design principle informed by creativity research.", "Requires authorship, originality, and human-agency measures."),
]
refs = [
    ("Vaccaro, Almaatouq & Malone (2024)", "When combinations of humans and AI are useful: A systematic review and meta-analysis", "106 experiments / 370 effect sizes; human-AI combinations augmented humans on average but did not outperform the best individual on average.", "https://www.nature.com/articles/s41562-024-02024-1"),
    ("Hemmer et al. (2025 online)", "Complementarity in human-AI collaboration: concept, sources, and evidence", "Information Systems Journal. Information and capability asymmetry are examined as sources of complementarity.", "https://www.tandfonline.com/doi/full/10.1080/0960085X.2025.2475962"),
    ("Dell'Acqua et al. (2026)", "The Cybernetic Teammate: A Field Experiment on Generative AI Reshaping Teamwork and Expertise", "Organization Science. Preregistered field experiment with 791 professionals.", "https://doi.org/10.1287/orsc.2025.20702"),
    ("Zhu et al. (2025)", "MultiAgentBench: Evaluating the Collaboration and Competition of LLM agents", "ACL 2025 benchmark for agent collaboration, competition, and coordination.", "https://aclanthology.org/2025.acl-long.421/"),
    ("Wu et al. (2025)", "LONGMEMEVAL: Benchmarking Chat Assistants on Long-Term Interactive Memory", "ICLR 2025 benchmark for multi-session reasoning, temporal reasoning, updates, and abstention.", "https://proceedings.iclr.cc/paper_files/paper/2025/file/d813d324dbf0598bbdc9c8e79740ed01-Paper-Conference.pdf"),
    ("Autio et al. / NIST (2024; updated 2026)", "Artificial Intelligence Risk Management Framework: Generative AI Profile", "NIST AI 600-1: governance, documentation, data provenance, and human oversight.", "https://www.nist.gov/publications/artificial-intelligence-risk-management-framework-generative-artificial-intelligence"),
    ("OECD", "OECD AI Principles", "Transparency, robustness, human agency/oversight, accountability, and traceability.", "https://www.oecd.org/en/topics/ai-principles.html"),
    ("Noy & Zhang (2023)", "Experimental evidence on the productivity effects of generative artificial intelligence", "Science 381(6654), 187–192. Preregistered experiment with 453 professionals.", "https://pubmed.ncbi.nlm.nih.gov/37440646/"),
    ("Sun et al. (2025)", "How and for whom using generative AI affects creativity: A field experiment", "Journal of Applied Psychology. Creativity effects moderated by metacognitive strategies.", "https://pubmed.ncbi.nlm.nih.gov/40522832/"),
]

wb=Workbook()
ws=wb.active; ws.title="RIC-01 Scorecard"
headers=["Task ID","Task / Scenario","Configuration","Factual accuracy (1-5)","Continuity (1-5)","Contradiction detection (1-5)","Provenance (1-5)","Reasoning (1-5)","Originality (1-5)","Human agency (1-5)","Time (min)","Unsupported claims (#)","Notes / evidence"]
ws.append(headers)
for d_id, title, task, measure in demos:
    for arm in ["A","B","C"]:
        ws.append([d_id,title,arm,"","","","","","","","","",""])
for col in range(1,len(headers)+1):
    c=ws.cell(1,col); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17233A"); c.alignment=Alignment(wrap_text=True,vertical="center")
ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
for i,w in enumerate([12,28,14,20,15,25,16,15,15,16,12,22,42],1): ws.column_dimensions[get_column_letter(i)].width=w
ws.row_dimensions[1].height=42
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)
ws2=wb.create_sheet("Protocol"); ws2.append(["Protocol element","Specification"])
for r in protocol: ws2.append(list(r))
ws2.column_dimensions["A"].width=24; ws2.column_dimensions["B"].width=110; ws2.freeze_panes="A2"
ws3=wb.create_sheet("Claims Register"); ws3.append(["ID","Claim","Basis","Status / required test"])
for r in claims: ws3.append(list(r))
ws3.column_dimensions["A"].width=10; ws3.column_dimensions["B"].width=62; ws3.column_dimensions["C"].width=55; ws3.column_dimensions["D"].width=58
ws4=wb.create_sheet("Demonstrations"); ws4.append(["Demo ID","Title","Task","Measures"])
for r in demos: ws4.append(list(r))
for col,w in zip(["A","B","C","D"],[12,26,90,55]): ws4.column_dimensions[col].width=w
for sh in [ws2,ws3,ws4]:
    for c in sh[1]:
        c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="17233A")
    for row in sh.iter_rows():
        for c in row: c.alignment=Alignment(wrap_text=True,vertical="top")
xlsx_path=out/"03_RIC01_Evaluation_Workbook.xlsx"
wb.save(xlsx_path)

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

pdf_path=out/"01_Research_and_Examination_Dossier.pdf"
pptx_path=out/"02_Conference_Presentation.pptx"
zip_path=Path("/mnt/data/BEYOND_THE_MODEL_Conference_Package.zip")
with zipfile.ZipFile(zip_path,"w",zipfile.ZIP_DEFLATED) as z:
    for p in [pdf_path,pptx_path,xlsx_path,readme_path]:
        if p.exists(): z.write(p,arcname=p.name)
print("Verified files:")
for p in [pdf_path,pptx_path,xlsx_path,readme_path,zip_path]:
    print(f"{p.name}: {'OK' if p.exists() else 'MISSING'}" + (f" · {p.stat().st_size:,} bytes" if p.exists() else ""))
