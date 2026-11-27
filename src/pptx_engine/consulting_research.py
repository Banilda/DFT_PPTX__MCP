from __future__ import annotations

import json
from pathlib import Path


RESEARCH = {
    "method": "Review of public primary-source reports; information patterns only, no copied visual styling.",
    "sources": [
        {"company": "McKinsey", "url": "https://www.mckinsey.com/kr/our-insights/mckinsey-global-institute-2025-in-charts", "observed": ["answer-first exhibit titles", "waterfall bridges", "small multiples", "2x2 automation matrix", "heatmaps", "bubble charts"]},
        {"company": "BCG", "url": "https://www.bcg.com/publications/2024/belgium-at-the-energy-crossroads-building-a-secure-resilient-and-competitive-future", "observed": ["strategy agenda", "sector decomposition", "recommendation sequence", "systems framing"]},
        {"company": "Deloitte", "url": "https://www.deloitte.com/content/dam/assets-zone2/middle-east/en/docs/industries/consumer/2025/Deloitte-insight-report-2025.pdf", "observed": ["editorial spreads", "at-a-glance KPI pages", "foreword/commentary", "photo-led section openers"]},
        {"company": "Accenture", "url": "https://www.accenture.com/en/insights/technology/technology-trends-2025", "observed": ["numbered trend chapters", "survey KPI clusters", "action statement after each trend", "trust/impact framing"]},
        {"company": "PwC", "url": "https://www.pwc.com/gx/en/global-investor-survey/pwc-global-investor-survey-2025.pdf", "observed": ["ranked bars", "100% survey distributions", "paired questions", "capital-allocation comparison", "implication statements"]},
        {"company": "World Economic Forum", "url": "https://www.weforum.org/stories/geo-economics-and-politics/inflection-points-7-global-shifts-defining-2025-so-far-in-charts", "observed": ["chart-led narrative", "one global shift per exhibit", "source-rich explanatory captions"]},
    ],
    "new_components": ["insight_exhibit", "ranked_bar", "waterfall", "survey_distribution", "small_multiples", "scenario_range", "action_agenda", "executive_summary", "heatmap"],
    "selection_principles": [
        "Use answer-first headlines instead of topic labels.",
        "Every analytical exhibit must have an explicit implication.",
        "Use repeated scales for small multiples.",
        "Use waterfall only for an additive bridge between totals.",
        "Use survey distribution only when rows total approximately 100%.",
        "Keep the client's visual language; do not imitate consultancy branding.",
    ],
}


def write_research(output_dir: Path) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    path = output_dir / "consulting-patterns.json"
    path.write_text(json.dumps(RESEARCH, ensure_ascii=False, indent=2), encoding="utf-8")
    return path
