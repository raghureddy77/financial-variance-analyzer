"""ai_commentary.py — generates CFO-style narrative using the Anthropic API."""
import os
import json
import urllib.request
from variance_engine import VarianceSummary


def _get_api_key() -> str:
    key = os.getenv("ANTHROPIC_API_KEY", "")
    if not key:
        raise EnvironmentError("ANTHROPIC_API_KEY not set.")
    return key


def _build_prompt(summary: VarianceSummary) -> str:
    cats = "\n".join(
        f"  - {cat}: budget ${v['budget']:,.0f}, actuals ${v['actuals']:,.0f}, "
        f"variance ${v['variance']:+,.0f} ({v['variance_pct']:+.1%})"
        for cat, v in summary.category_stats.items()
    )
    adverse_lines = "\n".join(
        f"  - {r['Sub-Category']} ({r['Category']}): {r['Variance (%)']:+.1%}"
        for r in summary.top_adverse
    )
    fav_lines = "\n".join(
        f"  - {r['Sub-Category']} ({r['Category']}): {r['Variance (%)']:+.1%}"
        for r in summary.top_favorable
    )
    return f"""You are a senior FP&A analyst writing a variance commentary for leadership.

FINANCIAL DATA
==============
Total Budget:   ${summary.total_budget:,.0f}
Total Actuals:  ${summary.total_actuals:,.0f}
Total Variance: ${summary.total_variance:+,.0f} ({summary.variance_pct:+.1%})

Category Breakdown:
{cats}

Top 3 Adverse Variances:
{adverse_lines}

Top 3 Favorable Variances:
{fav_lines}

INSTRUCTIONS
============
Write a concise executive commentary (3–4 paragraphs) covering:
1. Overall performance summary (one sentence with the headline number).
2. Key drivers of adverse variances — be specific and suggest likely root causes.
3. Key drivers of favorable variances — acknowledge wins.
4. Forward-looking recommendation or action item for management.

Tone: professional, direct, data-driven. No bullet points. Plain prose only.
Do NOT restate every number verbatim — synthesize and interpret."""


def generate_commentary(summary: VarianceSummary) -> str:
    """Returns AI-written CFO commentary. Falls back to rule-based if API unavailable."""
    try:
        api_key = _get_api_key()
        payload = json.dumps({
            "model": "claude-opus-4-5",
            "max_tokens": 600,
            "messages": [{"role": "user", "content": _build_prompt(summary)}],
        }).encode()

        req = urllib.request.Request(
            "https://api.anthropic.com/v1/messages",
            data=payload,
            headers={
                "Content-Type":      "application/json",
                "x-api-key":         api_key,
                "anthropic-version": "2023-06-01",
            },
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = json.loads(resp.read())
        return data["content"][0]["text"].strip()

    except EnvironmentError:
        return _fallback_commentary(summary)
    except Exception as e:
        return f"[API error — using fallback commentary]\n\n{_fallback_commentary(summary)}"


def _fallback_commentary(summary: VarianceSummary) -> str:
    direction = "over" if summary.total_variance > 0 else "under"
    lines = [
        f"The organisation recorded actuals of ${summary.total_actuals:,.0f} against a budget "
        f"of ${summary.total_budget:,.0f}, finishing ${abs(summary.total_variance):,.0f} "
        f"({abs(summary.variance_pct):.1%}) {direction} budget for the period.",
        "",
    ]
    for cat, v in summary.category_stats.items():
        sign = "above" if v["variance"] > 0 else "below"
        lines.append(
            f"{cat} came in ${abs(v['variance']):,.0f} ({abs(v['variance_pct']):.1%}) {sign} budget."
        )
    lines.append("")
    lines.append("Management should review key drivers and adjust forecasts accordingly.")
    return "\n".join(lines)
