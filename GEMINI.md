# Opto-Mechanical High-Quality FMEA Workbench Charter (`GEMINI.md`)

> Core Objective: **Consistently author industrial-grade, audit-ready AIAG & VDA 5th Edition FMEAs (DFMEA / PFMEA / FMEA-MSR / DVP&R / Control Plan) driven by real 3D geometry and physics-of-failure (PoF).**
> Activate the bundled skill [skill/SKILL.md](skill/SKILL.md) for any DFMEA, PFMEA, DFMA, DVP&R, or FMEA-MSR task.

---

## 1. Six Content Principles (Higher Than Syntax Compliance)

1. **Physics & Geometry First — Never Copy-Paste Boilerplate**
   - The Foundation Library (`skill/resources/foundation_dfmea_library.json`) is a safety net against forgotten lessons learned (`[LL]`). Every new product must start by inspecting its real 3D CAD clearances/interferences, optical/thermal/mechanical paths, and 2D tolerances to uncover configuration-specific failure modes.
2. **Proactively Hunt Cross-Disciplinary Conflicts**
   - Before sign-off, audit optical, structural, thermal, electrical, and manufacturing choices against each other (e.g., silicone-free optical cavity vs. thermal grease, anodizing film growth vs. thermal slip fit, window glue-stop lip vs. marginal ray cone, anodized housing insulation vs. ESD ground continuity).
3. **ECN-Ready Optimization Actions**
   - Ban vague phrases ("tighten tolerance", "improve cooling", "add inspection"). Preventive actions (`opt_pc`) must specify exact dimensions, tolerance bands, geometric Poka-Yoke features, or material/outgassing limits; detective actions (`opt_dc`) must bind standardized tests/simulations (`Telcordia GR-468`, `IEC 60825-1`, `ISO 10110`, FEA `-40°C S1 / STOP`) with quantitative acceptance criteria.
4. **Prevent the Four Classic IATF 16949 Audit Rejections**
   - Write functions as `Verb + Engineering Object + Quantitative Spec + Boundary Condition`;
   - `FE` must cascade to the higher-level system, end-user, and regulatory/safety impact — never repeat `FM`;
   - `DFMEA` `FC` must trace to a design weakness — never blame operators (`PFMEA` scope);
   - Strictly separate Prevention Controls/Actions (reduce `O`) from Detection Controls/Actions (reduce `D`).
5. **Defensible Ratings & Anti-Hallucination Discipline**
   - Keep `opt_S == S` unless a physical architecture change eliminates the hazard source;
   - Keep realistic `AP=M` items with documented team review rationale when constrained by technology/cost, and leave post-action rating cells blank on initial `AP=L` baseline items;
   - Tag every unverified material grade, wavelength, temperature range, or tolerance limit with `[需图纸/规格书复核]` rather than fabricating values.
6. **Four-Table Consistency & Living-Document Closure**
   - Cascade high-risk items cleanly across **`5-Noise P-Diagram (N1–N5) → DVP&R → PFMEA (exact Severity S inheritance) → Control Plan`**;
   - Advance action status from `"决定"` to `"完成"` only with a verified on-disk evidence `SHA-256` receipt (`close_evidence_receipt.py`); feed 8D field returns back into the Foundation Library (`feedback_8d_to_base.py`).

---

## 2. Standard Five-Step Delivery Workflow

1. **Read-Only Input Audit**: Inspect CAD/drawings/BOM/specs without ever modifying original source files.
2. **Foundation Tailoring + First-Principles Deep Dive**: Scaffold baseline chains with `skill/scripts/scaffold_from_base.py`, then add configuration-specific chains and transparent analytical calculations (`skill/scripts/pof_optomech_calc.py`).
3. **Formula-Linked Workbook Export**: Write native Excel 5th-Ed `=IF(...)` AP formulas, normalize sheet views (`tabSelected=True` only on Sheet 1, `topLeftCell="A1"`), and preserve previous revisions as rollback baselines.
4. **Dual-Gate Verification**: Pass both `skill/scripts/validate_dfmea_5th.py --scorecard` (`0 Error`, score `≥ 90/100`) and `skill/scripts/redteam_iatf_audit.py` (`0` internal design contradictions).
5. **Honest Release Accounting**: Track open `[需图纸/规格书复核]` placeholders and pending ECN approvals transparently; never treat unverified design drafts as PPAP/MP release.
