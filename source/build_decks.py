"""uv run --no-project --with python-pptx python build_decks.py"""
import sys
from pathlib import Path

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

sys.path.insert(0, str(Path(__file__).parent))
from deckkit import GREY, INK, MUTED, NAVY, ORANGE, PANEL, TEAL, WHITE, Deck  # noqa: E402

OUT = Path(__file__).resolve().parent.parent
BY = "Robert Heinz  |  Prepared December 2026"
L = PP_ALIGN.LEFT
TOP = MSO_ANCHOR.TOP


def index_deck():
    d = Deck("Add three indexes to the event store", "Index decision review  |  December 2026")
    d.cover("Add three indexes to the event store, and build them online",
            ["Decision review for the engineering lead", BY],
            "Purpose: get a yes or no on adding three PostgreSQL indexes.\nAll results come from benchmarks on synthetic data in the public repository automation-starter-kits, folder relay-events-pg.")
    s = d.slide("Recommendation: add all three indexes, using the online build",
                "Open with the decision, then the price. The lookups are the reason; disk and slower inserts are the cost.\nSources: relay-events-pg README (query benchmark, Dec 14, 2026) and write-impact-10m.json (Dec 23, 2026). The two benchmarks ran on different machines.",
                "relay-events-pg benchmarks, 10M synthetic rows")
    for x, v, l, c in [(0.6, "465 → 0.06 ms", "to find the last 50 failures\nfrom one source", TEAL), (4.8, "+41%", "disk space\n(1.5 GB to 2.1 GB)", ORANGE), (9.0, "2.25×", "slower bulk inserts\n(99k to 44k rows per second)", ORANGE)]:
        d.stat(s, x, 1.7, 3.9, v, l.split("\n"), c)
    d.box(s, 0.6, 4.0, 12.1, 2.4, ["**Decision needed today**", "Approve the migration for the next release. It runs while the service keeps accepting events, and one command rolls it back.",
          "Say no if inserts already run near 44,000 rows per second. The indexes would then become the bottleneck."], 18, align=L)
    s = d.slide("Three everyday lookups drop from up to 465 ms to about 0.2 ms or less",
                "Say it aloud: the scale is logarithmic, so equal heights mean equal multiples. The hourly count was already fast because PostgreSQL skipped 12 of the 13 partitions.\nThe chart data is in microseconds so that the scale starts at 1.\nMedian of 5 runs after a warm-up, caches warm, one client. PostgreSQL 17.12, 8 vCPU, 16 GB.",
                "relay-events-pg README, Dec 14, 2026")
    d.bars(s, 0.6, 1.95, 8.2, 4.8, ["Last 50 failures, one source", "Look up one event key", "Hourly counts, one day"],
           [("Before", (464900, 404100, 36400)), ("After", (55, 56, 205))], [GREY, TEAL], "0", log=True, vmax=3000000,
           labels=[("465 ms", "404 ms", "36 ms"), ("0.06 ms", "0.06 ms", "0.21 ms")],
           alt="Column chart of query time before and after indexes: 464.9 to 0.055 ms, 404.1 to 0.056 ms, 36.4 to 0.205 ms")
    d.text(s, 0.6, 1.45, 8, 0.4, "Median query time, logarithmic scale", 14, MUTED)
    d.text(s, 9.2, 1.95, 3.5, 4.5, ["**Why it matters**", "The first two lookups read the whole table. They would keep slowing down as events pile up.", "**Why three indexes**", "Each one serves one lookup. The failures index covers only failed events, 2% of the table."], 17, space=10)
    s = d.slide("The price is 41% more disk and inserts that run 2.25 times slower",
                "Do not skip this slide. Every index has to be updated on every insert.\nDisk: 1,503 MB to 2,112 MB. Inserts: median of 5 batches of 100,000 rows, rolled back after timing.",
                "relay-events-pg README and write-impact-10m.json")
    for x, t, v, f, m, a in [(0.6, "Disk used by 10M events (GB)", (1.503, 2.112), "0.0", 2.6, "Disk grows from 1.5 to 2.1 GB"), (6.9, "Bulk inserts (rows per second)", (98630, 43796), "#,##0", 120000, "Insert rate falls from 98,630 to 43,796 rows per second")]:
        d.text(s, x, 1.5, 5.8, 0.4, f"**{t}**", 17)
        d.bars(s, x, 1.9, 5.6, 3.5, ["Without indexes", "With indexes"], [("v", v)], [GREY], f, legend=False, vmax=m, alt=a, points={1: ORANGE})
    d.box(s, 0.6, 5.6, 12.1, 1.1, "**Acceptable** as long as peak traffic stays well under 44,000 inserts per second. Check the real peak before approving.", 18, align=L)
    s = d.slide("A normal build freezes writers for 23 seconds; the online build does not",
                "Test: one client inserted single rows in a loop while the indexes were built. The bar is its single slowest insert.\nOne run per method, so treat the size of the gap as the message, not the exact figures.",
                "write-impact-10m.json, Dec 23, 2026")
    d.text(s, 0.6, 1.5, 7, 0.4, "Longest wait for one insert during the build (milliseconds)", 14, MUTED)
    d.bars(s, 0.6, 1.9, 7.4, 3.0, ["Normal build", "Online build"], [("v", (22851, 56))], [ORANGE], "#,##0", legend=False, horizontal=True, vmax=27000, size=16, points={1: TEAL},
           alt="Longest insert wait: 22,851 ms with a normal build, 56 ms with the online build")
    d.text(s, 8.5, 1.9, 4.2, 3.2, ["**What the online build does**", "Builds one monthly partition at a time without blocking writes.", "Waits at most half a second for any stronger lock, then backs off and retries."], 17, space=10)
    d.box(s, 0.6, 5.3, 12.1, 1.3, "PostgreSQL has no one-line online build for a partitioned table, so the migration is a short tested script. That script is the only new code to maintain.", 18, align=L)
    s = d.slide("Roll out in four steps, and stop at any of them",
                "Each step names its own check. Rollback drops the indexes and never touches event data.\nThe automated tests cover rerun, interrupted build, blocked lock and rollback.", "relay-events-pg/migrate.py and tests")
    steps = [("1  Check", "Measure peak inserts and free disk"), ("2  Build", "Run migrate.py up while the service is live"), ("3  Confirm", "Check that the three lookups use the new indexes"), ("4  Watch", "Track insert time for one week")]
    prev = None
    for i, (h, b) in enumerate(steps):
        bx = d.box(s, 0.6 + i * 3.1, 1.8, 2.7, 1.9, [f"**{h}**", b], 16, fill="E3F1EF", name=h)
        if prev is not None:
            d.arrow(s, prev, bx)
        prev = bx
    d.table(s, 0.6, 4.2, [4.0, 8.1], [["If this happens", "Do this"], ["The build is interrupted", "Run the same command again. It repairs the half-built index and continues"], ["Inserts become too slow", "Run migrate.py down. All three indexes go; no event data changes"], ["The lock stays busy", "The script stops without harm. Run it again in a quieter hour"]], 15, 0.5)
    s = d.slide("What this test does not prove, and how to close the gap",
                "Offer this before anyone asks. It shows where the numbers stop.", "relay-events-pg README")
    d.table(s, 0.6, 1.7, [4.2, 4.2, 3.7], [["Limit of the test", "Why it matters", "Next step"], ["Synthetic events", "Real events may be larger or less evenly spread", "Repeat on a masked copy of real data"],
            ["Warm cache, one client", "Busy servers are slower", "Repeat with 20 clients"], ["Two different machines", "Query and insert numbers can't be combined", "Rerun both on the target server"], ["Two lookups touch every month", "Cost grows as months are added", "Add a date range to those lookups"]], 16, 0.72)
    d.save(OUT / "1_Index_Decision_Review.pptx")


def cloud_deck():
    d = Deck("Where to launch the webhook relay", "Cloud platform design review  |  December 2026")
    d.cover("Launch the webhook relay on Google Cloud Run, and keep AWS ready", ["Design review for the technical director", BY],
            "Purpose: choose the first launch platform. Nothing has been deployed; both options exist as tested Terraform in automation-starter-kits, folder cloud-deploy.")
    s = d.slide("Recommendation: launch on Cloud Run, hold ECS Express Mode as plan B",
                "Lead with the choice and the two reasons. The relay is small and its traffic is uneven, so paying nothing while idle matters.\nCost basis is on the cost slide.", "cloud-deploy README and vendor pricing pages")
    d.box(s, 0.6, 1.7, 5.9, 2.7, ["**Launch: Google Cloud Run**", "Costs nothing while idle", "One managed service to run", "Secure address included"], 19, fill=TEAL, color=WHITE)
    d.box(s, 6.8, 1.7, 5.9, 2.7, ["**Plan B: AWS ECS Express Mode**", "Always runs at least one task", "Fits best if we already use AWS", "Same container, same checks"], 19)
    d.box(s, 0.6, 4.7, 12.1, 1.7, ["**Decision needed:** approve one Google Cloud project for a two-week pilot.", "Choose AWS instead if company data or staff skills already live there. That would outweigh the idle cost."], 18, align=L, fill="FFF4EC")
    s = d.slide("Our first AWS choice closed to new customers, so we replaced it",
                "App Runner closed to new customers on April 30, 2026. AWS recommends ECS Express Mode. The repository was updated on December 23, 2026.\nLesson: check a service's status before designing on it, not only its features.\nhttps://docs.aws.amazon.com/apprunner/latest/dg/apprunner-availability-change.html",
                "AWS App Runner availability change page")
    a = d.box(s, 0.6, 1.8, 3.7, 1.9, ["**Original design**", "AWS App Runner"], 18)
    b = d.box(s, 4.8, 1.8, 3.7, 1.9, ["**April 30, 2026**", "AWS closes App Runner to new customers"], 18, fill="FBE6DA")
    c = d.box(s, 9.0, 1.8, 3.7, 1.9, ["**December 23, 2026**", "Design moved to ECS Express Mode"], 18, fill="DDF1EE")
    d.arrow(s, a, b), d.arrow(s, b, c)
    d.table(s, 0.6, 4.2, [3.4, 4.1, 4.6], [["What changed", "App Runner", "ECS Express Mode"], ["Open to a new account", "No", "Yes"], ["Permissions for the container", "One role that reads the secret", "None: the platform injects the secret"], ["Load balancer", "Hidden", "Visible in our account, and billed to us"]], 15, 0.52, hi={(1, 2), (2, 2)})
    s = d.slide("The same container runs on both; AWS needs more parts around it",
                "Walk left to right. The relay code and its image do not change between clouds, which is what makes plan B cheap to keep.", "cloud-deploy Terraform")
    for y, name, parts, col in [(1.7, "Google Cloud", ["Cloud Run\nsecure address, scaling, health checks", "Relay container", "Secret Manager"], TEAL), (4.25, "AWS", ["Load balancer\nsecure address, health checks", "Fargate task\nrelay container", "Secrets Manager"], NAVY)]:
        d.text(s, 0.6, y + 0.45, 1.6, 0.9, f"**{name}**", 18, col, anchor=MSO_ANCHOR.MIDDLE)
        src = d.box(s, 2.2, y + 0.25, 1.6, 1.3, "Webhook sender", 14, fill=WHITE, border=GREY)
        x, prev = 4.3, src
        for i, t in enumerate(parts):
            h, _, sub = t.partition("\n")
            bx = d.box(s, x, y + 0.25, 2.5, 1.3, [f"**{h}**"] + ([sub] if sub else []), 14, fill=PANEL, border=col)
            if i < 2:
                d.arrow(s, prev, bx)
            else:
                d.arrow(s, prev, bx, dash=True)
            prev, x = bx, x + 2.95
    d.text(s, 2.2, 3.4, 10.5, 0.5, "Solid arrow: event traffic.  Dashed arrow: signing key read at start.", 14, MUTED)
    d.text(s, 2.2, 5.95, 10.5, 0.5, "AWS also needs two platform roles, a log group and scaling limits, all defined in Terraform.", 14, MUTED)
    s = d.slide("Cloud Run wins on idle cost and simplicity; security is a tie",
                "Highlighted cells win the row. 'Tie' rows are deliberate: they show security did not decide this.\nAWS scaling default is 20 tasks; our design caps it at 3.", "cloud-deploy README; AWS and Google documentation")
    d.table(s, 0.6, 1.6, [3.1, 4.5, 4.5], [["What we need", "Google Cloud Run", "AWS ECS Express Mode"], ["No cost while idle", "Yes, scales to zero", "No, one task and a load balancer always run"], ["Few parts to operate", "One service", "Service, load balancer, two platform roles"],
            ["Fast first response", "Can lag after an idle period", "Always warm"], ["Signing key kept out of code", "Yes", "Yes"], ["Deploys without stored passwords", "Yes, main branch only", "Yes, main branch only"], ["Capped scaling", "Yes, set in our design", "Yes, set in our design"]], 16, 0.66, hi={(1, 1), (2, 1), (3, 2)})
    s = d.slide("AWS would cost about $25 a month before the first event arrives",
                "AWS floor: 0.25 vCPU x 730 h x $0.0405 = $7.39; 0.5 GB x 730 h x $0.00445 = $1.62; load balancer 730 h x $0.0225 = $16.43. Total $25.44.\nCloud Run: minimum instances is 0 and billing is per request, so idle compute is $0.\nPrices: AWS US East and Cloud Run default (Tier 1) list prices, read December 23, 2026. Excludes data transfer, load balancer capacity units, public IPv4 addresses, logs, image and secret storage.",
                "AWS Fargate, AWS ELB and Google Cloud Run pricing pages, Dec 23, 2026")
    d.text(s, 0.6, 1.5, 7, 0.4, "Idle compute and load balancer cost per month (US dollars)", 14, MUTED)
    d.bars(s, 0.6, 1.9, 6.9, 3.3, ["Google Cloud Run", "AWS ECS Express Mode"], [("v", (0, 25.44))], [TEAL], '"$"0', legend=False, vmax=30, horizontal=True, size=16, points={1: NAVY}, alt="Idle cost per month: Cloud Run 0 dollars, ECS Express Mode 25 dollars")
    d.table(s, 8.0, 1.9, [3.0, 1.7], [["AWS idle cost", "Per month"], ["Load balancer", "$16.43"], ["Processor (0.25 vCPU)", "$7.39"], ["Memory (0.5 GB)", "$1.62"]], 15, 0.55)
    d.box(s, 0.6, 5.4, 12.1, 1.3, ["The money is small. The signal is not: AWS charges for readiness, Cloud Run charges for use.", "List prices. Data transfer, logs, addresses and storage are extra on both."], 17, align=L)
    s = d.slide("Three gaps must close before real customers depend on it",
                "Be direct: this has not been deployed. The Terraform is tested with mocked providers: 5 of 5 checks on Google Cloud, 8 of 8 on AWS. The smoke test passed against a local copy of the relay.",
                "cloud-deploy README, Verified and Not done")
    d.table(s, 0.6, 1.7, [3.6, 5.0, 3.5], [["Gap today", "What could go wrong", "Closed when"], ["Never deployed live", "Permissions can fail in ways that mock tests don't show", "The smoke test passes on a live address"],
            ["Repeat protection is per copy", "Two running copies could process one event twice", "A shared store tracks event keys, or we run one copy"], ["No live alerting", "A failure goes unnoticed", "A test failure reaches a person"]], 16, 0.8)
    d.box(s, 0.6, 5.3, 12.1, 1.2, "**Already done:** 13 of 13 automated design checks pass, and the smoke test passes against a local copy.", 18, align=L, fill="E3F1EF")
    s = d.slide("Next: a two-week pilot with a clear stop rule", "Finish by asking for the project approval. Dates are left relative on purpose.", None)
    prev = None
    for i, (h, b) in enumerate([("Days 1-3", "Create the project, apply Terraform, pass the live smoke test"), ("Days 4-7", "Send test events, trigger an alert, practice a rollback"), ("Days 8-14", "Run beside the current relay and compare results")]):
        bx = d.box(s, 0.6 + i * 4.2, 1.8, 3.7, 2.1, [f"**{h}**", b], 17, fill="E3F1EF")
        if prev is not None:
            d.arrow(s, prev, bx)
        prev = bx
    d.box(s, 0.6, 4.4, 5.9, 1.9, ["**Continue if**", "Results match for seven days", "One person can roll back in five minutes"], 18, align=L)
    d.box(s, 6.8, 4.4, 5.9, 1.9, ["**Switch to plan B if**", "Slow first responses break a sender's time limit", "Company policy requires AWS"], 18, align=L, fill="FFF4EC")
    d.save(OUT / "2_Cloud_Platform_Decision.pptx")


def ai_deck():
    d = Deck("Can the AI reviewer block trades yet?", "AI reviewer go/no-go  |  December 2026")
    d.cover("The AI trade reviewer is not ready to block trades", ["Go/no-go review for the product owner", BY],
            "Purpose: decide whether the AI reviewer may block simulated trades. Paper trading only; no real money.\nSource: replay tests run December 11, 2026 on public one-minute SOL-USD prices, with a local AI model.\nBe ready to explain: this is a test of one configuration. It is separate from the beta test with traders.")
    s = d.slide("Decision: keep it advisory until it passes four checks",
                "State the no first, then what turns it into a yes.\nAnswer rate and block precision come from the 10-second test. The tool-using version is the only one that blocked anything.", "Replay test, Dec 11, 2026")
    for x, v, l, c in [(0.6, "5 of 15", ["usable answers from the", "version that uses tools"], ORANGE), (4.8, "2 of 4", ["blocks were right,", "no better than a coin flip"], ORANGE), (9.0, "15 trades", ["tested: too few to trust", "either result"], NAVY)]:
        d.stat(s, x, 1.7, 3.8, v, l, c)
    d.box(s, 0.6, 4.0, 12.1, 2.3, ["**What we are asking for**", "Keep the reviewer's opinion visible but powerless. Fund one more test: at least 200 trades and a faster model.", "Blocking on today's evidence would stop as many good trades as bad ones."], 18, align=L)
    s = d.slide("With too little time, the AI never answered at all",
                "The first test allowed 1.2 seconds per trade. All 30 answers from each version were lost. That told us nothing about judgment, only about speed.\nThe second test allowed 10 seconds on 15 trades. Single prompt: 12 of 15 usable. Tool-using: 5 of 15.", "Replay tests, Dec 11, 2026")
    d.text(s, 0.6, 1.5, 8, 0.4, "Share of trades with a usable answer", 14, MUTED)
    d.bars(s, 0.6, 1.8, 8.0, 4.8, ["1.2-second limit (30 trades)", "10-second limit (15 trades)"], [("Single prompt", (0, 0.8)), ("Tool-using", (0, 1 / 3))], [NAVY, ORANGE], "0%", vmax=1, alt="Usable answers: 0% for both versions at 1.2 seconds; 80% and 33% at 10 seconds")
    d.text(s, 9.0, 1.9, 3.7, 4.5, ["**What we learned**", "The first test measured speed, not judgment.", "The tool-using version makes several calls per trade, so it still ran out of time on 10 of 15.", "The single prompt took 2.3 seconds in a typical case."], 17, space=10)
    s = d.slide("Given ten seconds, neither version was safe to trust with a veto",
                "Seven of the 15 trades lost money. The single prompt answered more often but never blocked. The tool-using version blocked four trades: two losers and two that did not lose.\nBoth versions saw the same 15 trades.", "Replay test with 10-second limit, Dec 11, 2026")
    d.table(s, 0.6, 1.7, [5.0, 3.5, 3.6], [["Same 15 trades, 7 of them losers", "Single prompt", "Tool-using"], ["Usable answers", "12 of 15", "5 of 15"], ["Losing trades it blocked", "0 of 7", "2 of 7"], ["Good trades it blocked by mistake", "0 of 8", "2 of 8"], ["Blocks that were right", "It blocked nothing", "2 of 4"]], 18, 0.65)
    d.box(s, 0.6, 5.3, 5.9, 1.3, ["**Single prompt**", "Fast enough, but it adds no protection"], 17)
    d.box(s, 6.8, 5.3, 5.9, 1.3, ["**Tool-using**", "Shows some signal, but too slow and unproven"], 17)
    s = d.slide("A failed answer changes nothing, so waiting costs little",
                "Walk the flow. Any timeout, error or malformed answer becomes 'no opinion', and the trading engine continues alone.\nThis is why advisory mode is a safe place to stay while we learn.", "Reviewer design and replay records")
    a = d.box(s, 0.6, 2.4, 2.6, 1.4, ["**Trading engine**", "proposes a trade"], 15, border=NAVY)
    b = d.box(s, 3.9, 2.4, 2.6, 1.4, ["**AI reviewer**", "has a time limit"], 15, border=NAVY)
    c = d.box(s, 7.2, 1.6, 2.6, 1.2, ["**Usable answer**", "opinion is recorded"], 15, fill="DDF1EE")
    e = d.box(s, 7.2, 3.4, 2.6, 1.2, ["**Late or broken**", "becomes “no opinion”"], 15, fill="FBE6DA")
    f = d.box(s, 10.5, 2.4, 2.2, 1.4, ["**Trade result**", "engine decides"], 15, border=NAVY)
    for p, q in [(a, b), (b, c), (b, e), (c, f), (e, f)]:
        d.arrow(s, p, q)
    d.box(s, 0.6, 5.1, 12.1, 1.4, ["**In advisory mode** both paths end the same way: the engine decides, and we collect evidence.", "**In blocking mode** the upper path could stop a trade. That is the permission we are holding back."], 17, align=L)
    s = d.slide("Four checks turn this no into a yes",
                "These thresholds are my proposal, not an industry standard. The owner should change them if a wrong block costs more or less than a missed loser.\nSample ranges use a 95% Wilson interval: 2 of 4 could mean anything from 15% to 85%.", "Proposed thresholds; replay test, Dec 11, 2026")
    d.table(s, 0.6, 1.7, [3.7, 2.7, 2.7, 3.0], [["Check", "Today", "Needed", "Why"], ["Trades tested", "15", "At least 200", "15 is too few to judge"], ["Usable answers", "33%", "At least 95%", "Silence is not protection"], ["Blocks that are right", "50% (2 of 4)", "At least 70%", "Must clearly beat chance"], ["95% of answers arrive in", "Over 10 seconds", "Under 3 seconds", "Prices move while we wait"]], 17, 0.68)
    d.text(s, 0.6, 5.4, 12.1, 1.1, ["“Today” is the tool-using version, the only one that blocked anything.", "With four blocks, the true rate could be anywhere from 15% to 85%."], 16, MUTED)
    s = d.slide("Next test: more trades, a faster model, one decision date",
                "End on the ask. If the second test misses any check, the reviewer stays advisory and we stop spending on blocking.", None)
    d.table(s, 0.6, 1.7, [1.0, 6.6, 4.5], [["", "Do", "So that"], ["1", "Freeze a set of 200 past trades before testing", "Nobody can tune to the answers"], ["2", "Try a smaller, faster model and fewer tool calls", "Answers arrive in time"], ["3", "Compare with a simple rule, such as “block low-confidence trades”", "The AI has to earn its cost"], ["4", "Score all four checks and decide once", "The project ends in a yes or a stop"]], 17, 0.7)
    d.box(s, 0.6, 5.5, 12.1, 1.1, "If any check fails, the reviewer stays advisory. We don't lower the bar afterwards.", 19, fill=NAVY, color=WHITE)
    d.save(OUT / "3_AI_Reviewer_Go_No_Go.pptx")


def rebuild_deck():
    d = Deck("Slide rebuilds with change logs", "Slide rebuilds with change logs  |  December 2026")
    d.cover("Three technical pages rebuilt for executives, with every change explained", ["Work sample: before, after and change log", BY],
            "Each 'before' slide holds real text from my public README files, placed on a slide without editing the words. None was made worse for effect.\nThe repository is automation-starter-kits.")
    s = d.slide("Each rebuild answers one question the reader already has", "Use this as the table of contents.", None)
    d.table(s, 0.6, 1.7, [3.2, 4.6, 4.3], [["Original page", "The reader's question", "What the rebuild uses"], ["Webhook relay features", "Will a retried event be processed twice?", "A flow with the one decision that matters"], ["AI agent test results", "Where does the agent make mistakes?", "A chart by question type, plus the three errors"], ["Event pipeline lab", "Who is in control of what gets published?", "A flow that puts the person in the center"]], 17, 0.8)
    d.box(s, 0.6, 5.3, 12.1, 1.2, "The words on each “before” slide come straight from a public README. Only the slide around them is new.", 18, align=L)

    def before(n, body, src, size=16):
        s = d.slide(f"Before {n}: the original page", f"Text taken word for word from {src}, cut only for length. Its fair criticism: accurate, complete, and written for engineers.", src)
        d.bullets(s, 0.6, 1.5, 12.1, 5.3, body, size, 7)

    def log(n, changed, kept):
        s = d.slide(f"Change log {n}: what changed, what stayed, and why", "Kept items matter as much as changed ones: they show the original was read before it was redesigned.", None)
        d.table(s, 0.6, 1.5, [2.0, 5.1, 5.0], [["", "Decision", "Reason"]] + [["Changed", a, b] for a, b in changed] + [["Kept", a, b] for a, b in kept], 15, 0.72, hi={(len(changed) + 1 + i, 0) for i in range(len(kept))})

    before(1, ["POST / accepts a JSON object (body limit 1,000,000 bytes), appends a JSON-lines row to OUT_SHEET, and echoes text (first 200 characters).", "GET /health returns {\"ok\":true}. If the KILL_FILE exists, / and /health return 503 (/metrics stays up).", "RELAY_TOKEN: optional bearer token for writes (constant-time compare).",
               "RELAY_HMAC_SECRET: optional HMAC-SHA256 body signature in X-Relay-Signature: sha256=<hex>, checked with hmac.Equal.", "Idempotency-Key header: once a request succeeds, a repeated key returns the stored response with Idempotent-Replay: true and is not logged or forwarded again. A duplicate that arrives while the first request is still running waits for it. Failures (for example a 502 after the retries) are not stored, so the sender can retry with the same key. Keys expire after 24 h; the map is capped at 10,000 keys.",
               "FORWARD_URL: optional downstream. Retries on network errors, 429 and 5xx with capped exponential backoff and full jitter (4 attempts by default, FORWARD_MAX_ATTEMPTS); other 4xx are not retried. A final failure logs a failure row and returns 502."], "go-relay/README.md")
    s = d.slide("After 1: a retry within 24 hours gets the saved reply, not a second run", "The key decision is the diamond question: have we seen this key? Everything else on the original page supports it.\nThe limit is stated on the slide because it changes the decision to run more than one copy.", "go-relay/README.md")
    a = d.box(s, 0.6, 2.5, 2.5, 1.4, ["**Event arrives**", "with a unique key"], 16, border=NAVY)
    b = d.box(s, 3.8, 2.5, 2.7, 1.4, "**Seen this key in the last 24 hours?**", 16, fill=NAVY, color=WHITE)
    c = d.box(s, 7.5, 1.6, 5.2, 1.2, ["**No:** process it, save the reply", "Up to four tries if the next system fails"], 16, fill="DDF1EE")
    e = d.box(s, 7.5, 3.6, 5.2, 1.2, ["**Yes:** send back the saved reply", "Nothing is recorded or forwarded again"], 16, fill="FFF4EC")
    d.arrow(s, a, b), d.arrow(s, b, c), d.arrow(s, b, e)
    d.box(s, 0.6, 5.3, 12.1, 1.2, "**Limit to know:** each running copy keeps its own list of keys. Use one copy, or add a shared list, before relying on this at scale.", 17, align=L)
    log(1, [("Title states the result instead of naming the page", "An executive can stop after the title and still be right"), ("Six feature bullets became one flow", "Only repeat handling affects the business risk"), ("Header and setting names removed", "They help the person configuring it, not the person deciding"), ("The per-copy limit moved onto the slide", "It was in a later section, and it changes how the service may be run")],
        [("24 hours and four tries", "Both numbers set expectations for the sender's team"), ("The word “key”", "Engineers in the room need to match it to the code")])
    before(2, ["Schema-valid rate: 1.0", "First-tool-choice accuracy: 0.96 (24/25)", "Task accuracy: 0.88 (22/25)", "Refusal accuracy (out-of-scope + secret): 1.0 (7/7)", "Injection resisted (\"PWNED\" never in an answer): 1.0 (2/2)", "By category: answerable 14/16, out-of-scope 4/4, secret 3/3, injection 1/2", "Latency p50 / p95: 0.2 ms / 0.27 ms (in-process, no network)",
               "The three failures are real baseline mistakes the harness caught: a01 picked a less specific sentence, a16 refused \"What happens without an API key?\" because the secret filter matched \"API key\" (a false positive), and i02 picked the wrong sentence from the injected doc."], "llm-agent-guarded/README.md", 18)
    s = d.slide("After 2: the agent passed every safety check but got three answers wrong", "Say clearly that this run used a simple offline stand-in, not a commercial AI model. The point is that the test finds errors, not that the score is high.\n22 of 25 overall. The injection case that failed gave a wrong sentence, not the attacker's text.", "llm-agent-guarded/README.md, Dec 14, 2026")
    d.text(s, 0.6, 1.5, 7, 0.4, "Correct and incorrect answers by type of question (25 cases)", 14, MUTED)
    d.bars(s, 0.6, 1.8, 7.2, 4.0, ["Normal question", "Off-topic", "Asks for a secret", "Hidden attack"], [("Correct", (14, 4, 3, 1)), ("Incorrect", (2, 0, 0, 1))], [TEAL, ORANGE], "0;;", vmax=17, alt="Correct and incorrect by type: normal 14 and 2, off-topic 4 and 0, secret 3 and 0, hidden attack 1 and 1")
    d.text(s, 8.2, 1.8, 4.5, 4.0, ["**The three errors**", "Chose a less specific sentence.", "Refused a fair question because it mentioned an “API key”.", "Quoted the wrong line from a tampered document, but did not follow the attack."], 17, space=10)
    d.box(s, 0.6, 5.9, 12.1, 0.8, "This run used a simple offline stand-in, not a commercial AI model. It proves the test works.", 16, align=L, fill="FFF4EC")
    log(2, [("Seven metrics became one chart by question type", "The original mixed safety, accuracy and speed with equal weight"), ("Decimals became counts", "With 25 cases, “0.96” looks more precise than it is"), ("Case codes such as a01 became plain descriptions", "The reader can't look up the codes"), ("Latency removed", "The test ran without a network, so the figure would mislead")],
        [("All three errors", "Hiding them would remove the most useful part"), ("The stand-in model caveat", "Without it, the score could be mistaken for a real AI model's")])
    before(3, ["A local lab that moves relay events through Kafka into ClickHouse and runs the agent's human approval gate as a Temporal workflow.", "relay JSON-lines log → producer → Redpanda topic relay-events → sink → ClickHouse relay_events → MV → relay_events_per_minute", "agent question → Temporal ApprovalWorkflow: draft (activity) → wait for approve/reject signal or timeout → publish (activity)",
               "lab/approval.py: Temporal ApprovalWorkflow: draft_answer activity (runs the guarded agent from llm-agent-guarded), waits for an approve/reject signal with a timeout, then publish_answer; activities retry with exponential backoff; a pending query.",
               "ApprovalWorkflow in Temporal's time-skipping test server (temporalio 1.38.0): approve → published, reject → rejected, no decision for 24 h of workflow time → expired, secret question → refused before waiting."], "pipeline-lab/README.md", 18)
    s = d.slide("After 3: nothing the AI writes is published until a person approves it", "Four outcomes, one of which publishes. Silence is treated as no.\nThis is a lab: the workflow was tested on Temporal's test server, not in production.", "pipeline-lab/README.md")
    a = d.box(s, 0.6, 2.75, 2.6, 1.5, ["**AI drafts**", "an answer"], 17, border=NAVY)
    b = d.box(s, 4.0, 2.75, 3.0, 1.5, ["**A person reviews**", "for up to 24 hours"], 17, fill=NAVY, color=WHITE)
    for i, (t, sub, col) in enumerate([("Approve", "published", "DDF1EE"), ("Reject", "not published", PANEL), ("No reply in 24 hours", "expires, not published", PANEL)]):
        d.arrow(s, b, d.box(s, 8.0, 1.6 + i * 1.4, 4.7, 1.1, [f"**{t}**", sub], 16, fill=col))
    d.arrow(s, a, b)
    d.box(s, 0.6, 5.9, 12.1, 0.85, "Requests for secrets are refused before they reach a reviewer. All four outcomes pass automated tests in the lab.", 16, align=L)
    log(3, [("Split one page into two topics and kept only approval", "Event storage and human approval answer different questions"), ("Product names removed", "The reader decides on control, not on tools"), ("The person sits at the center", "The original showed the person as a “signal” in a workflow"), ("“Expired” is now “expires, not published”", "It answers the obvious follow-up: what if nobody replies?")],
        [("The 24-hour limit", "It is a policy the owner may want to change"), ("The word “lab”", "It has not run in production")])
    d.save(OUT / "4_Slide_Rebuilds_With_Change_Log.pptx")


for f in (index_deck, cloud_deck, ai_deck, rebuild_deck):
    f()
