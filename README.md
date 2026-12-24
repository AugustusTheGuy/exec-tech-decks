# Executive Technical Decision Decks (`python-pptx` + `lxml`)

Programmatic executive presentation system built with Python (`python-pptx` + `lxml`) that generates **4 fully editable PowerPoint decks (33 slides, 7 native PowerPoint charts, structured tables, native vector diagrams, and speaker notes)** from reproducible source code.

Every chart, table, connector, callout box, and slide master theme is emitted as a **native, editable PowerPoint object**—zero rasterized screenshots, zero locked templates.

---

## Design System Architecture

- **`source/deckkit.py`** — Lightweight executive layout & theme engine over `python-pptx` and `lxml`:
  - Custom widescreen `13.333" × 7.5"` slide master theme (`NAVY #1E3A5F`, `TEAL #0F766E`, `ORANGE #C2410C`, `GREY #9AA3AF`, `Calibri`)
  - Native editable PowerPoint charts (`bars`, horizontal/vertical, custom data labels, log-scale support, point-level highlight colors)
  - Structured tables, KPI stat cards, vector process/architecture diagrams with routed connectors, inline bold markdown parsing, consistent headers/footers, and speaker notes
  - Automatic unique `p:cNvPr` shape ID normalization on save so PowerPoint opens every deck cleanly with zero repair prompts
- **`source/build_decks.py`** — Reproducible data-to-deck generator for all 4 executive presentations

---

## Included Presentations

| # | Deck | Slides | Audience | Core Decision / Deliverable |
|---|------|--------|----------|-----------------------------|
| 1 | [`1_Index_Decision_Review.pptx`](1_Index_Decision_Review.pptx) ([PDF](PDF/1_Index_Decision_Review.pdf)) | 7 | Engineering Lead | Add three PostgreSQL indexes to a 10M-row partitioned event store using an online `CONCURRENTLY` build |
| 2 | [`2_Cloud_Platform_Decision.pptx`](2_Cloud_Platform_Decision.pptx) ([PDF](PDF/2_Cloud_Platform_Decision.pdf)) | 8 | Technical Director | Launch the webhook relay on Google Cloud Run ($0 idle) while retaining AWS ECS Express Mode as Plan B |
| 3 | [`3_AI_Reviewer_Go_No_Go.pptx`](3_AI_Reviewer_Go_No_Go.pptx) ([PDF](PDF/3_AI_Reviewer_Go_No_Go.pdf)) | 7 | Product Owner | Keep the AI trade reviewer in advisory mode (no trade-blocking authority) until four measurable gates pass |
| 4 | [`4_Slide_Rebuilds_With_Change_Log.pptx`](4_Slide_Rebuilds_With_Change_Log.pptx) ([PDF](PDF/4_Slide_Rebuilds_With_Change_Log.pdf)) | 11 | Executive / Stakeholder | Before-and-after executive rebuilds of three dense technical README pages with explicit decision change logs |

---

## Slide Previews

### 1. Event Store Index Decision Review (7 slides)
*Headline takeaway:* Three everyday lookups drop from up to **465 ms** to **0.06–0.2 ms** at a cost of **+41% disk** and **2.25× slower bulk inserts**, while an online partition-by-partition build eliminates a **23-second writer freeze**.

![Index Decision Review — Title](previews/deck1_01_title.png)
![Index Decision Review — Query Latency Chart](previews/deck1_03_query_latency_chart.png)
![Index Decision Review — Online Build vs Normal Build](previews/deck1_05_online_build.png)

### 2. Cloud Platform Decision: Cloud Run vs. AWS ECS Express Mode (8 slides)
*Headline takeaway:* Launch on **Google Cloud Run** ($0/month idle, fewer moving parts, OIDC keyless deploys) and keep **AWS ECS Express Mode** ready after AWS closed App Runner to new customers.

![Cloud Platform Decision — Recommendation](previews/deck2_02_recommendation.png)
![Cloud Platform Decision — Architecture Comparison](previews/deck2_04_architecture.png)
![Cloud Platform Decision — Idle Cost Comparison](previews/deck2_06_cost_chart.png)

### 3. AI Trade Reviewer Go / No-Go Review (7 slides)
*Headline takeaway:* **Hold advisory mode.** Replay evaluations showed timeouts at 1.2s and insufficient veto safety at 10s; defines four explicit quantitative go/no-go gates before granting blocking authority.

![AI Reviewer Go/No-Go — Decision](previews/deck3_02_decision.png)
![AI Reviewer Go/No-Go — Replay Eval Chart](previews/deck3_04_eval_chart.png)

### 4. Executive Slide Rebuilds with Change Logs (11 slides)
*Headline takeaway:* Converts three raw engineering README sections (idempotent webhook retries, 25-case LLM agent evaluation results, and Temporal human-in-the-loop approval gates) into decision-ready executive slides with line-by-line change logs.

![Slide Rebuilds — Agent Eval After Slide](previews/deck4_07_after_agent_eval.png)
![Slide Rebuilds — Human Approval Flow After Slide](previews/deck4_10_after_approval_flow.png)

---

## Reproducible Build

Requires Python 3.10+ and `python-pptx` (which installs `lxml`):

```bash
# Option A: uv (zero-setup)
uv run --no-project --with python-pptx python source/build_decks.py

# Option B: standard venv / pip
python3 -m venv .venv
source .venv/bin/activate
pip install python-pptx
python3 source/build_decks.py
```

Running `source/build_decks.py` regenerates all four `.pptx` files in the repository root.

---

**Author:** Robert Heinz
