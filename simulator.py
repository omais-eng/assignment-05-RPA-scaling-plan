"""
Week 5 Assignment: RPA Solution Scaling Plan
Simulator - Invoice Processing Bot Fleet
"""

import random
import csv
import datetime

random.seed(42)

BOTS = [
    {"id": 1, "name": "Bot-Finance-01",    "department": "Finance"},
    {"id": 2, "name": "Bot-Finance-02",    "department": "Finance"},
    {"id": 3, "name": "Bot-HR-01",         "department": "HR"},
    {"id": 4, "name": "Bot-Procurement-01","department": "Procurement"},
    {"id": 5, "name": "Bot-Procurement-02","department": "Procurement"},
]


def simulate(bots, transactions_per_bot, failure_rate, label):
    results = []
    for bot in bots:
        total        = transactions_per_bot
        failed       = sum(1 for _ in range(total) if random.random() < failure_rate)
        successful   = total - failed
        avg_time     = round(random.uniform(30, 90), 1)   # seconds per transaction
        utilization  = round(min(100, (avg_time * total) / 3600 * 100), 1)
        queue_backlog= max(0, total - successful - random.randint(0, 10))

        results.append({
            "Bot":          bot["name"],
            "Department":   bot["department"],
            "Scenario":     label,
            "Total":        total,
            "Successful":   successful,
            "Failed":       failed,
            "Success Rate": f"{round(successful / total * 100, 1)}%",
            "Avg Time (s)": avg_time,
            "Utilization":  f"{utilization}%",
            "Queue Backlog":queue_backlog,
        })
    return results


def print_table(results, title):
    print(f"\n{'='*70}")
    print(f"  {title}")
    print(f"{'='*70}")
    print(f"{'Bot':<22} {'Dept':<14} {'Total':>6} {'OK':>6} {'Fail':>5} {'Rate':>7} {'Util':>6} {'Queue':>6}")
    print(f"{'-'*70}")
    for r in results:
        print(
            f"{r['Bot']:<22} {r['Department']:<14} "
            f"{r['Total']:>6} {r['Successful']:>6} {r['Failed']:>5} "
            f"{r['Success Rate']:>7} {r['Utilization']:>6} {r['Queue Backlog']:>6}"
        )
    total_ok   = sum(r["Successful"]   for r in results)
    total_fail = sum(r["Failed"]       for r in results)
    total_all  = sum(r["Total"]        for r in results)
    overall    = round(total_ok / total_all * 100, 1)
    print(f"{'-'*70}")
    print(f"{'TOTAL / OVERALL':<22} {'':14} {total_all:>6} {total_ok:>6} {total_fail:>5} {overall:>6}%")


def print_bar_chart(results, title):
    print(f"\n  {title} — Bot Utilization")
    print(f"  {'Bot':<22} {'Utilization'}")
    print(f"  {'-'*50}")
    for r in results:
        pct   = float(r["Utilization"].replace("%", ""))
        bars  = int(pct / 5)
        bar   = "#" * bars
        print(f"  {r['Bot']:<22} |{bar:<20}| {r['Utilization']}")


def save_csv(all_results, path):
    keys = list(all_results[0].keys())
    with open(path, "w", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        writer.writerows(all_results)
    print(f"\n  [Saved] Report written to: {path}")


def print_strategy():
    print(f"\n{'='*70}")
    print("  SCALING STRATEGY SUMMARY")
    print(f"{'='*70}")

    print("""
  RISK ASSESSMENT
  ---------------
  - Queue backlog grows 3x during end-of-month spike
  - Bot utilization hits 100%, causing transaction delays
  - Higher failure rate under load (network timeouts, system overload)
  - License cost increases if more bots are added permanently

  RESOURCE PLANNING
  -----------------
  - Normal day:    5 bots sufficient (avg utilization ~55%)
  - Peak period:   Need 8-10 bots (add 3-5 temporary bots)
  - Recommendation: Use 5 permanent + 3 on-demand bots for peak days

  MONITORING PLAN
  ---------------
  - Alert threshold: Queue backlog > 20 transactions
  - Alert threshold: Bot utilization > 85% for 10+ minutes
  - Alert threshold: Failure rate > 10%
  - Auto-scale trigger: Volume > 200 transactions/bot/day

  DEPLOYMENT STRATEGY
  --------------------
  - Phase 1: Deploy 5 permanent bots (current state)
  - Phase 2: Enable 3 standby bots during end-of-month (days 28-31)
  - Phase 3: Monitor for 2 months, adjust thresholds based on real data
  - Strategy: Phased rollout — low risk, easy to reverse
""")


def main():
    print("\n" + "="*70)
    print("  RPA BOT FLEET — INVOICE PROCESSING SIMULATOR")
    print(f"  Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*70)

    # Scenario 1 — Normal Day
    normal = simulate(BOTS, transactions_per_bot=100, failure_rate=0.04, label="Normal Day")
    print_table(normal, "SCENARIO 1: Normal Day (100 transactions/bot)")
    print_bar_chart(normal, "Normal Day")

    # Scenario 2 — End-of-Month Spike
    peak = simulate(BOTS, transactions_per_bot=300, failure_rate=0.09, label="End-of-Month Spike")
    print_table(peak, "SCENARIO 2: End-of-Month Spike (300 transactions/bot, volume x3)")
    print_bar_chart(peak, "End-of-Month Spike")

    # Scenario 3 — After Scaling (add 3 bots)
    extra_bots = BOTS + [
        {"id": 6, "name": "Bot-Finance-03",    "department": "Finance"},
        {"id": 7, "name": "Bot-HR-02",         "department": "HR"},
        {"id": 8, "name": "Bot-Procurement-03","department": "Procurement"},
    ]
    scaled = simulate(extra_bots, transactions_per_bot=150, failure_rate=0.05, label="After Scaling")
    print_table(scaled, "SCENARIO 3: After Scaling — 8 Bots, Load Distributed")
    print_bar_chart(scaled, "After Scaling")

    # Strategy
    print_strategy()

    # Save CSV
    all_results = normal + peak + scaled
    csv_path = "/Users/omaissaeedsiddiqui/Desktop/assignment no 05 RPA/report.csv"
    save_csv(all_results, csv_path)

    print("\n" + "="*70)
    print("  SIMULATION COMPLETE")
    print("="*70 + "\n")


if __name__ == "__main__":
    main()
