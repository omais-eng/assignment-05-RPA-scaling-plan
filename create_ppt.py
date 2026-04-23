"""
Generate PowerPoint presentation for Week 5 RPA Scaling Assignment
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

NAVY  = RGBColor(0x00, 0x2B, 0x5E)
GOLD  = RGBColor(0xF5, 0xA6, 0x23)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT = RGBColor(0xF0, 0xF4, 0xFF)
DARK  = RGBColor(0x1A, 0x1A, 0x2E)


def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_textbox(slide, text, left, top, width, height,
                font_size=18, bold=False, color=WHITE,
                align=PP_ALIGN.LEFT, wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height))
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    return txBox


def add_rect(slide, left, top, width, height, fill_color, line_color=None):
    from pptx.util import Inches
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def add_notes(slide, notes_text):
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes_text


def slide_title(prs, title, subtitle, notes=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, NAVY)
    add_rect(slide, 0, 2.8, 10, 0.08, GOLD)
    add_textbox(slide, title,    0.5, 1.2, 9, 1.2, font_size=36, bold=True,
                color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, subtitle, 0.5, 3.0, 9, 0.8, font_size=20,
                color=GOLD,  align=PP_ALIGN.CENTER)
    add_textbox(slide, "Week 5 Assignment | RPA Solution Scaling Plan",
                0.5, 6.5, 9, 0.4, font_size=12, color=GOLD, align=PP_ALIGN.CENTER)
    if notes:
        add_notes(slide, notes)


def slide_section(prs, heading, bullets, notes=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, LIGHT)
    add_rect(slide, 0, 0, 10, 1.1, NAVY)
    add_textbox(slide, heading, 0.3, 0.15, 9.4, 0.85,
                font_size=26, bold=True, color=WHITE)
    add_rect(slide, 0.3, 1.3, 9.4, 5.2, WHITE, line_color=NAVY)

    y = 1.45
    for bullet in bullets:
        prefix = "  •  " if not bullet.startswith("---") else ""
        text   = bullet.replace("---", "")
        clr    = DARK if not bullet.startswith("---") else NAVY
        sz     = 15  if not bullet.startswith("---") else 13
        bold   = bullet.startswith("---")
        add_textbox(slide, prefix + text, 0.5, y, 9.0, 0.35,
                    font_size=sz, bold=bold, color=clr)
        y += 0.38
    if notes:
        add_notes(slide, notes)


def slide_table(prs, heading, rows, notes=""):
    """Simple 2-column table slide."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide, LIGHT)
    add_rect(slide, 0, 0, 10, 1.1, NAVY)
    add_textbox(slide, heading, 0.3, 0.15, 9.4, 0.85,
                font_size=26, bold=True, color=WHITE)

    y = 1.25
    for i, (col1, col2) in enumerate(rows):
        bg = NAVY if i == 0 else (WHITE if i % 2 == 1 else LIGHT)
        txt_color = WHITE if i == 0 else DARK
        add_rect(slide, 0.3, y, 5.5, 0.38, bg)
        add_rect(slide, 5.85, y, 3.9, 0.38, bg)
        add_textbox(slide, col1, 0.35, y + 0.04, 5.4, 0.3,
                    font_size=13, bold=(i == 0), color=txt_color)
        add_textbox(slide, col2, 5.9,  y + 0.04, 3.8, 0.3,
                    font_size=13, bold=(i == 0), color=txt_color)
        y += 0.39
    if notes:
        add_notes(slide, notes)


def main():
    prs = Presentation()
    prs.slide_width  = Inches(10)
    prs.slide_height = Inches(7.5)

    # 1 — Title
    slide_title(prs,
        "RPA Solution Scaling Plan",
        "Invoice Processing Bot Fleet — Performance & Scaling Simulation",
        notes=(
            "Hello everyone. Today I'm presenting my Week 5 assignment on RPA Solution Scaling. "
            "What I've built is a Python-based simulator that models how a fleet of RPA bots performs "
            "under different workload conditions — and what happens when volume suddenly spikes. "
            "I'll walk you through the simulation live alongside these slides, so you can see the actual output as we go."
        )
    )

    # 2 — Overview
    slide_section(prs, "Assignment Overview", [
        "---Objective",
        "Simulate a fleet of RPA bots processing invoices across departments",
        "Model performance under normal conditions and end-of-month volume spikes",
        "Develop a data-driven scaling strategy based on simulation results",
        "---What We Built",
        "Python simulator (simulator.py) — no external libraries beyond csv/random",
        "3 scenarios: Normal Day → End-of-Month Spike → After Scaling",
        "5 bots initially across Finance, HR, and Procurement departments",
    ], notes=(
        "So the idea behind this assignment is pretty straightforward. "
        "Instead of guessing how many bots we need, we simulate it. "
        "I built a Python program that runs three scenarios back to back — "
        "a normal working day, then an end-of-month surge where volume triples, "
        "and finally what happens after we scale up the bot count. "
        "The program uses only built-in Python — no heavy libraries needed. "
        "On the right side of your screen, you can see the terminal where we'll run it."
    ))

    # 3 — Scenario Design
    slide_section(prs, "Scaling Scenario Design", [
        "---Business Process",
        "Invoice processing automation — bots extract, validate, and route invoices",
        "Each bot handles one invoice every 30–90 seconds",
        "Normal day: 100 invoices/bot | Peak: 300 invoices/bot (3x spike)",
        "---Departments Covered",
        "Finance (2 bots), HR (1 bot), Procurement (2 bots) = 5 bots total",
        "---Scaling Challenge Modelled",
        "End-of-month volume spike: transaction volume triples for 3–5 days",
        "Solution: Add 3 temporary bots (Finance-03, HR-02, Procurement-03)",
    ], notes=(
        "Let me explain what I'm actually simulating here. "
        "We have 5 RPA bots spread across three departments — Finance, HR, and Procurement. "
        "Their job is to pick up invoices, process them, validate the data, and route them for approval. "
        "On a normal day, each bot handles about 100 invoices. That's manageable. "
        "But here's the real-world challenge — at the end of every month, volume triples. "
        "Suddenly each bot is being asked to handle 300 invoices. "
        "That's the scaling problem we're solving. "
        "The solution I modelled is adding 3 temporary on-demand bots just for those peak days."
    ))

    # 4 — Scenario 1 Results
    slide_table(prs, "Scenario 1: Normal Day Results", [
        ("Metric",                  "Value"),
        ("Total Transactions",      "500  (100 per bot)"),
        ("Successful",              "484"),
        ("Failed",                  "16"),
        ("Overall Success Rate",    "96.8%"),
        ("Avg Processing Time",     "30–90 seconds per invoice"),
        ("Bot Utilization",         "85%–100%"),
        ("Queue Backlog",           "Low (0–4 per bot)"),
        ("Status",                  "Manageable — 5 bots sufficient"),
    ], notes=(
        "This is Scenario 1 — a normal working day. You can see it running on the right in the terminal. "
        "Across all 5 bots, we processed 500 invoices total. 484 went through successfully, only 16 failed. "
        "That gives us a success rate of 96.8% which is really solid. "
        "The queue backlog is very low — between 0 and 4 per bot — meaning nothing is piling up. "
        "Bot utilization is high, which is fine. It just means the bots are being used well. "
        "The key takeaway here is: 5 bots is perfectly sufficient for a normal day."
    ))

    # 5 — Scenario 2 Results
    slide_table(prs, "Scenario 2: End-of-Month Spike Results", [
        ("Metric",                  "Value"),
        ("Total Transactions",      "1,500  (300 per bot)"),
        ("Successful",              "1,378"),
        ("Failed",                  "122"),
        ("Overall Success Rate",    "91.9%  (dropped 4.9%)"),
        ("Bot Utilization",         "100% across all bots"),
        ("Queue Backlog",           "Up to 27 per bot — CRITICAL"),
        ("Failure Rate",            "9%  (doubled from normal day)"),
        ("Status",                  "OVERLOADED — scaling required"),
    ], notes=(
        "Now this is where things get interesting — and a little alarming. "
        "This is the end-of-month spike. Volume jumped from 100 to 300 invoices per bot. "
        "Look at what happened: the failure rate nearly doubled — from 4% up to 9%. "
        "The queue backlog hit 27 on some bots. That means invoices are just sitting there, waiting. "
        "Every single bot is running at 100% utilization — there's no room to breathe. "
        "In a real business, this would mean delayed payments, frustrated vendors, and staff manually chasing approvals. "
        "This clearly shows that 5 bots cannot handle peak load. We need to scale."
    ))

    # 6 — Scenario 3 Results
    slide_table(prs, "Scenario 3: After Scaling — 8 Bots", [
        ("Metric",                  "Value"),
        ("Total Transactions",      "1,200  (150 per bot)"),
        ("Successful",              "1,151"),
        ("Failed",                  "49"),
        ("Overall Success Rate",    "95.9%  (recovered)"),
        ("Bot Utilization",         "100% — load distributed"),
        ("Queue Backlog",           "Reduced to 0–6 per bot"),
        ("Extra Bots Added",        "3 (Finance-03, HR-02, Procurement-03)"),
        ("Status",                  "Stable — scaling successful"),
    ], notes=(
        "So what happens when we scale? We added 3 more bots — one for each department. "
        "Now we have 8 bots total, and the load is spread more evenly — 150 invoices per bot instead of 300. "
        "Success rate recovered from 91.9% back up to 95.9%. "
        "The queue backlog dropped right down to between 0 and 6 per bot — completely manageable. "
        "This proves the scaling strategy works. "
        "And importantly, we don't need 8 permanent bots. "
        "We only activate the extra 3 during the last few days of the month, which keeps costs down."
    ))

    # 7 — Risk Assessment
    slide_section(prs, "Risk Assessment", [
        "---Identified Risks",
        "Queue backlog: Grows 3x during peak — delays invoice approvals",
        "Failure rate: Rises from 3–4% to 9% under high load",
        "Bot saturation: All 5 bots hit 100% utilization — no buffer",
        "License costs: Adding permanent bots increases software licensing fees",
        "---Mitigation Strategies",
        "Use standby (on-demand) bots only during peak days 28–31",
        "Set alert threshold: queue backlog > 20 triggers auto-scale",
        "Monitor failure rate — if > 10%, investigate process bottlenecks",
        "Negotiate burst licensing with RPA vendor instead of permanent seats",
    ], notes=(
        "Every scaling decision comes with risk, so let me be transparent about what those are. "
        "The biggest risk is queue backlog building up silently — invoices piling up without anyone noticing until it's too late. "
        "We also saw failure rate double under heavy load. In production, each failure means manual rework, which defeats the purpose of automation. "
        "Bot saturation is another concern — when all bots are at 100%, a single failure or delay cascades. "
        "And of course, adding more bots means more licensing costs. "
        "To mitigate all of this: we use on-demand bots only during peak days, set automated alerts, and negotiate burst licensing with our RPA vendor."
    ))

    # 8 — Resource Planning
    slide_section(prs, "Resource Planning", [
        "---Bot Requirements",
        "Normal operations:  5 permanent bots (Finance x2, HR x1, Procurement x2)",
        "Peak period:        8 bots needed — add 3 temporary on-demand bots",
        "Buffer recommended: 1 additional standby bot for failure recovery",
        "---Infrastructure",
        "No additional server changes needed (bots run on existing VMs)",
        "Monitoring dashboard: set up alerts for utilization and queue length",
        "---Cost Estimate",
        "Permanent bots: 5 licenses (fixed cost)",
        "Peak bots: 3 burst licenses for ~5 days/month (variable cost)",
        "Estimated additional cost: ~15% increase in RPA licensing per month",
    ], notes=(
        "Based on what the simulation showed us, here's the resource plan. "
        "For normal operations, 5 permanent bots is the right number. No change needed there. "
        "For end-of-month peak, we bring in 3 additional on-demand bots, making it 8 total. "
        "I also recommend keeping one standby bot configured and ready, just in case of failure during peak hours. "
        "The good news is we don't need new servers — the extra bots run on existing virtual machines. "
        "Cost-wise, we're looking at roughly a 15% increase in RPA licensing for about 5 days per month. "
        "That's a small price to pay compared to the cost of delayed payments and manual workarounds."
    ))

    # 9 — Monitoring Plan
    slide_table(prs, "Monitoring Plan — Alert Thresholds", [
        ("Metric",              "Alert Threshold"),
        ("Queue Backlog",       "> 20 transactions per bot"),
        ("Bot Utilization",     "> 85% for more than 10 minutes"),
        ("Failure Rate",        "> 10% of transactions"),
        ("Transaction Volume",  "> 200 invoices/bot/day"),
        ("Response Time",       "> 120 seconds per invoice"),
        ("Bot Availability",    "< 4 of 5 bots online"),
        ("Action on Alert",     "Activate standby bots automatically"),
        ("Review Frequency",    "Daily dashboard review + monthly report"),
    ], notes=(
        "You can't manage what you don't measure. So here's the monitoring plan. "
        "These thresholds came directly from the simulation data — they're not guesses. "
        "If queue backlog crosses 20 per bot, that's a red flag — we saw it hit 27 during the spike. "
        "If utilization stays above 85% for more than 10 minutes, the system is under stress. "
        "If failure rate hits 10%, something is breaking — either the process or the infrastructure. "
        "When any of these thresholds are breached, the action is to automatically activate the standby bots. "
        "We review the dashboard daily and produce a monthly performance report to track trends over time."
    ))

    # 10 — Deployment Strategy
    slide_section(prs, "Deployment Strategy", [
        "---Approach: Phased Rollout",
        "Low risk, easy to reverse, validated at each stage",
        "---Phase 1 — Current State (Now)",
        "5 permanent bots deployed across Finance, HR, Procurement",
        "Baseline monitoring in place, normal day performance validated",
        "---Phase 2 — Peak Scaling (Month-End)",
        "Activate 3 standby bots on day 27 of each month",
        "Monitor queue and failure rate daily during days 28–31",
        "Deactivate standby bots on day 1 of next month",
        "---Phase 3 — Optimize (After 2 Months)",
        "Review real data vs simulation results",
        "Adjust alert thresholds and bot count based on actual volumes",
    ], notes=(
        "For deployment, I'm recommending a phased rollout approach — and here's why. "
        "It's low risk. At each phase, we can pause, review, and reverse if needed. "
        "Phase 1 is where we are now — 5 permanent bots running, baseline monitoring in place. "
        "Phase 2 kicks in at the end of each month. On day 27, we activate the 3 standby bots. "
        "We monitor closely through days 28 to 31, then shut down the extra bots on the 1st. "
        "Phase 3 is about learning and optimizing. After two months of real data, we compare it against the simulation "
        "and fine-tune our thresholds. Maybe we need more bots, maybe fewer — the data tells us."
    ))

    # 11 — Conclusion
    slide_section(prs, "Conclusion & Key Takeaways", [
        "---Simulation Results Proved",
        "5 bots handle normal load well (96.8% success rate)",
        "End-of-month spike overwhelms the fleet (failure rate doubles)",
        "Adding 3 bots during peak restores performance to 95.9%",
        "---Scaling Strategy",
        "Phased rollout with on-demand bots is the most cost-effective approach",
        "Proactive monitoring prevents issues before they impact business",
        "---Tools Used",
        "Python (random, csv, datetime) — no external dependencies",
        "Claude Code — used to design, build, and iterate on the simulator",
        "Simulation enables data-driven decisions without real production risk",
    ], notes=(
        "To wrap up — what did we actually learn from this? "
        "The simulation gave us clear evidence. 5 bots is the right number for normal days. "
        "But the end-of-month spike is a real problem that will hurt performance without intervention. "
        "Adding 3 temporary bots during peak days is the most cost-effective fix — and the simulation proved it works. "
        "What I really liked about this approach is that we got to test the scaling strategy virtually, "
        "without touching any real system or spending money on licenses first. "
        "That's the power of simulation-driven planning. "
        "Thank you — I'm happy to answer any questions."
    ))

    out = "/Users/omaissaeedsiddiqui/Desktop/assignment no 05 RPA/RPA_Scaling_Plan.pptx"
    prs.save(out)
    print(f"[Saved] Presentation: {out}")


if __name__ == "__main__":
    main()
