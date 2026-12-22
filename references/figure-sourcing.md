# Scientific Figure Sourcing & Mechanism Schematics

Choose visual assets by **what the slide needs to prove**, not by an arbitrary AI-image quota. A researcher needs two completely different workflows depending on whether a figure is **evidence** or a **concept/mechanism schematic**.

## 1. Evidence-based routing table

| Figure type | Preferred route | AI boundary |
|---|---|---|
| **Empirical evidence** (OCT/OCTA, fundus photo, microscopy, pathology, western blot, statistical plots, cited paper figures) | **The user's existing figure, as it is** (`result-figures.md`). Plot from raw data only when no figure of that result exists. Keep scale bars, panel labels, and citations. For missing clinical examples, query open-licensed repositories (`scripts/fetch_assets.py`) or user-authorized institutional libraries. | **Never** generate, redraw, or alter with AI. Never redraw natively without asking first. |
| **Precise signaling pathways / cascades** (molecular interactions, gene/protein cascades) | Verify entities & direction against **Reactome** / **KEGG** / primary literature; draw nodes and directed arrows natively via `ppt_kit` (`add_arrow`, shapes) or deterministic SVG/Matplotlib. | AI must not bake arrows, receptor interactions, or text labels into raster images. |
| **Anatomical / pathological / mechanism overview** (e.g. inner BRB breakdown, disease progression, grant hypothesis summary) | Open vector assets first. If none fit, **write a prompt** for the user to run outside (`figure-prompts.md`), then check the returned image and add **all** labels, lines and arrows as native PPT objects. | The skill never generates this art itself. Always label as **概念示意 / concept schematic**. |
| **Reusable biomedical icons / cell elements** (endothelial cell, pericyte, antibody, organ, receptor, lab equipment) | Open vector libraries (**Bioicons**, **NIH BioArt**, **SciDraw**, **Iconify** via `fetch_assets.py`) — sharper, faster to edit, consistent across slides. | Prefer vector assembly over full-scene AI generation for standard components. |
| **Pipelines / study design / comparisons** | Native PowerPoint shapes (`layouts.md` + `ppt_kit.py`). | Usually no image generation needed. |
| **Covers / section dividers / atmospheric backdrops** | Open-licensed photography, or a prompt for the user to run: low-saturation texture with empty space for text. | No fixed slide quota; keep visually distinct from empirical evidence slides. |

## 2. Mechanism & pathology diagrams (5 steps)

Use this whenever a concept cannot be photographed (e.g. barrier breakdown, cellular crosstalk, disease hypothesis):

1. **Lock compartment & baseline first**: Be explicit about exact anatomical compartment (e.g. **inner BRB** retinal capillary wall vs **outer BRB** RPE — never mix layers) and species/stage context.
2. **Get a clean text-free base**: open vector assets, or a prompt the user runs outside. Slot card, prompt rules, trial image, checks and vectorising are in `figure-prompts.md`. For control-vs-disease pairs, reuse the exact same base.
3. **Overlay editable PowerPoint semantics**:
   - Place with `ppt_kit.add_svg_shapes()` when tracing is clean, else `ppt_kit.add_pic_fit()` (never cover-crop scientific diagrams or clinical lesions).
   - Add all Chinese/English entity labels, protein names, leader lines, and anchor dots with `ppt_kit.add_callout()`.
   - Add directed, bidirectional, or inhibition (`⊣`) edges with `ppt_kit.add_arrow()`.
4. **Distinguish evidence grade visually**:
   - **Solid arrow** (`dash=None`): established/widely supported relationship.
   - **Dashed arrow** (`dash="dash"`) + legend: hypothesis, pending validation, or context-dependent review synthesis.
   - Never treat an indirect readout (e.g. increased vascular permeability) as standalone proof of a specific protein downregulation or leakage route unless sourced.
5. **Write a lightweight manifest** (`figure_manifest.json`) alongside the `.pptx` and run `ppt_kit.verify_manifest()`:
   - Tracks `entities`, `edges` (`from`, `to`, `relation`, `line_style`, `evidence_grade`), `compartment`, `anatomical_note`, `ai_generated_components`, and external asset licenses.
   - Prevents the most dangerous silent failure: **clean layout, passing render check, but an arrow pointing to the wrong target or reversing causality**.

## 3. Lightweight user confirmation protocol

The skill writes every prompt in full; the user only pastes it into the image model and returns the result. The skill decides layout, palette, framing, wording and file format.

Before writing the prompt for a scientific mechanism figure whose details are not already stated in the user's text/sources, ask **one single-line confirmation** covering only the scientific contract:

```text
请确认机制图要素：模型/区室=[物种，具体屏障或组织层级]；实体=[核心细胞/分子]；关系=[实线=公认 / 虚线=假说，A→B / A⇄B / C⊣D]；语境=[对照 vs 病理阶段]。回复 OK 或直接改哪条。
```

- If the user's manuscript, script, or prompt already defines these elements, proceed without re-asking.
- **Never fabricate** doses, incubation times, fold changes, p-values, or unverified molecular links — leave them blank (`待填`) or omit unconfirmed edges.

## 4. Open-access clinical & scientific asset repositories

| Source | Best for | Key required? | Notes / License check |
|---|---|---|---|
| **Wikimedia Commons API** (`fetch_assets.py wikimedia`) | Real fundus/clinical photos, anatomy diagrams, textbook imagery | No | Check `extmetadata` license (`CC BY`, `CC BY-SA`, `Public domain`) and keep attribution in speaker notes or footer. |
| **Europe PMC OA API** (`fetch_assets.py epmc`) | Peer-reviewed open-access biomedical papers with specific modalities (e.g. OCT/OCTA/FFA) | No | Filter `OPEN_ACCESS:y` + `LICENSE:"cc by"`. **Never scrape or bypass paywalls.** |
| **Figure captions in open-access papers** (`fetch_assets.py figs`, `figs-get`) | wAMD, OIR, flat mounts, OCTA, FFA: anything Wikimedia lacks | No | Reads each article's own licence. Skip hits with `third_party_warning: true` unless the source is cleared. Cite the paper. |
| **Iconify API** (`fetch_assets.py iconify`) | Clean single-color SVG/PNG icons tinted to the deck's exact hex | No | Check collection license (most common sets are MIT/CC0/Apache). |
| **Bioicons / NIH BioArt / SciDraw** | Open-source cells, membranes, organs, receptors, lab gear (SVG/PNG) | No (web download) | Verify per-asset license (`CC0` / `CC-BY`) and note attribution. |
| **Reactome / KEGG** | Reference verification of signaling pathways & species mapping | No (reference lookup) | Use to verify entity spelling and causal direction before drawing. |
| **NEI (National Eye Institute)** | Public-domain ophthalmic photography & educational diagrams | No (web download) | Verify per-item credit/usage notice. |

### Search recipes for common retinal backgrounds
Wikimedia is good for RVO and usable for DR, weak for wAMD, and had nothing for OIR (checked 2026-12-22). Start with the caption search when Wikimedia is thin.

| Topic | `figs` query | `--must` |
|---|---|---|
| DR | `diabetic retinopathy\|PDR\|NPDR` | `fundus photograph,OCTA,fluorescein angiography` |
| wAMD | `neovascular age-related macular degeneration\|neovascular AMD\|wet AMD\|nAMD\|exudative AMD` | `OCT,OCTA,optical coherence tomography,fluorescein angiography` |
| RVO | `retinal vein occlusion\|BRVO\|CRVO` | `fundus photograph,OCT,OCTA,fluorescein angiography` |
| OIR | `oxygen-induced retinopathy\|OIR` | `flat mount,flat-mount,flat mounts,whole mount,whole-mount,wholemount` |

(Write a plain `|` in the command.) A caption match is only a candidate: many hits are multi-panel figures. The store's copies are web size (often 500 to 900 px wide): fine for half a slide or less. For a larger slot, open `page_url` and get the full-size figure. Download, look, choose the panel, and show the user 2 or 3 options with source and licence.

## 5. Quality gate (before delivering slides)

### Retrieved real clinical images (check after downloading)
1. **Disease / laterality / modality match**: Reject wrong-disease hits (e.g. DME returned when searching RVO + OCT).
2. **Pre-existing annotations / watermarks**: Flag baked-in arrows, letters, or device brand marks before using.
3. **Resolution**: Ensure crisp projection quality (avoid upscaling tiny thumbnails).
4. **De-identification**: Remove or reject images showing patient names, IDs, or sensitive metadata.
5. **Attribution**: Save `sources.json` and place author/journal/license credits in speaker notes or quiet captions.

### Prompt-made mechanism schematics (after the checks in `figure-prompts.md`)
1. **Compartment & anatomical accuracy** (e.g. iBRB vs oBRB; note any pedagogical simplifications honestly).
2. **Zero AI-baked text or arrows** inside raster components.
3. **Control vs pathology structural parity** (same base cutaway/scale/palette).
4. **Manifest consistency check** (`verify_manifest()` passes; every edge matches visual arrow endpoints and solid/dashed legend).
5. **Status label**: Mark draft concept art as `概念示意（非实测影像）`. For manuscript/grant submission, remind the user to verify the target journal or funder's current AI-illustration and licensing policies.

## 6. Cross-agent & no-key compatibility

- **Default behavior**: zero API keys. `scripts/fetch_assets.py` for real images, prompts for concept art, local tracing with `figure_intake.py`, native `ppt_kit` overlays.
- **Even when the host has an image tool**, hand over the prompt instead of generating, unless the user asks for that image in this session.
- **Paid/cloud image-to-vector reconstruction**: Only invoke external upload/reconstruction tools after explicit user approval of both upload and cost; never treat vector tracing as scientific verification.

## 7. Minimal `figure_manifest.json` example

```json
{
  "schema_version": "1.0",
  "title": "High-glucose induced inner BRB breakdown (concept schematic)",
  "compartment": "inner_BRB (retinal capillary; excludes outer BRB / RPE)",
  "evidence_status": "concept_schematic_not_experimental_data",
  "ai_generated_components": [
    {"file": "ibrb_normal_clean.png", "role": "text-free normal base", "contains_text_or_arrows": false}
  ],
  "entities": [
    {"id": "HG", "name_zh": "高糖应激", "name_en": "High glucose", "layer": "lumen"},
    {"id": "TJ", "name_zh": "紧密连接", "name_en": "Tight junction", "layer": "endothelial_cleft"}
  ],
  "edges": [
    {"from": "HG", "to": "TJ", "relation": "impairs", "line_style": "solid", "evidence_grade": "established_literature"}
  ]
}
```
