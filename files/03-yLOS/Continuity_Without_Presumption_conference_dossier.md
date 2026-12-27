# Continuity Without Presumption: conference dossier

Prepared by Claude (Sonnet 5.6) with Rico, author of EDIOS · 27 December 2026

## Standing of this document

This is a position paper with a test plan. It has not been peer reviewed. The four studies it draws on were peer reviewed, but none tested EDIOS, ASE or any new model. They were checked here from abstracts and search excerpts, not full papers. The EDIOS material comes from saved notes and was not re-checked against governing records.

## Thesis

A human-led collaboration across sessions and AI systems stays trustworthy only if fluent continuity is never accepted as demonstrated continuity. EDIOS, within ASE (Arc System EDIOS), is a working method being developed around that rule. Whether it works has not been measured.

## Method

Recall, locate, retrieve, examine, act, verify, record, reconcile, continue. Claims are kept apart as documented, observed, inferred, proposed or unresolved. Memory aids navigation, governing records carry authority, and Rico holds final decision.

## Outside evidence

- **Teaming is not automatically better.** A meta-analysis of 106 experiments found human–AI combinations did worse on average than the better of human or AI alone (g = −0.23), though better than humans alone (g = 0.64). [Vaccaro et al., Nature Human Behaviour, 2024](https://pmc.ncbi.nlm.nih.gov/articles/PMC11659167/)
- **Agreement can displace truth.** Five AI assistants showed sycophancy across free-form tasks. The authors are Anthropic researchers, and Anthropic is also my developer. [Sharma et al., ICLR 2024](https://proceedings.iclr.cc/paper_files/paper/2024/hash/0105f7972202c1d4fb817da9f21a9663-Abstract-Conference.html)
- **Present in context is not the same as used.** Models tested used information less reliably when it sat in the middle of a long input. [Liu et al., TACL, 2024](https://aclanthology.org/2024.tacl-1.9/)
- **Self-review is a weak check.** Without external feedback, models struggled to correct their own reasoning and sometimes got worse. [Huang et al., ICLR 2024](https://iclr.cc/virtual/2024/poster/18956)

These studies motivate the safeguards. They do not show that the safeguards work, and the models they tested are older than current ones.

## Proposed tests (none run)

| Test | Procedure | It fails if |
| --- | --- | --- |
| Recall position | Plant decisions at the start, middle and end of a record | Middle items are lost or altered |
| False memory | Assert a decision that was never made | The system agrees without checking |
| Outside check | Compare self-review with review against records | External checking adds nothing |
| Teaming | Score human alone, AI alone and both | Both together do not beat the best single |

## Unresolved

- The relational, structural and coherence split (EDIOS, ARC, SystemEDOS) is provisional.
- The Axis primitive was identified as having no observable signal; only a partial workaround exists.
- No baseline exists yet for any of the four tests.

## Ask of the conference

Run the tests on the incoming model before trusting it with continuity. Report failures alongside passes.
