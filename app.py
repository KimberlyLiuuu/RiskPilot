
import json
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from io import BytesIO
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

import pandas as pd
import pycountry
import pydeck as pdk
import requests
import math
import streamlit as st
import streamlit.components.v1 as components

# ============================================================
# PAGE CONFIG
# ============================================================

st.set_page_config(
    page_title="RiskPilot · Global Construction Risk Manager",
    page_icon="🌍",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# STORAGE
# ============================================================

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
PROJECTS_FILE = DATA_DIR / "projects.json"

RISK_TO_SCORE = {"LOW": 1, "MEDIUM": 2, "HIGH": 3}


def ensure_data_dir():
    DATA_DIR.mkdir(parents=True, exist_ok=True)


def risk_icon(risk):
    return {"HIGH": "🔴", "MEDIUM": "🟠", "LOW": "🟢"}.get(
        str(risk).upper(), "⚪"
    )


def level_from_score(score):
    if score >= 70:
        return "HIGH"
    if score >= 45:
        return "MEDIUM"
    return "LOW"


def risk_score(risk):
    return RISK_TO_SCORE.get(str(risk).upper(), 1)


DEFAULT_PROJECTS = {
    "Nairobi Affordable Housing": {
        "country": "Kenya", "city": "Nairobi", "address": "Nairobi, Kenya",
        "type": "Residential Construction", "workers": 320,
        "project_scale": "Large", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 58,
        "risk": "Medium", "daily_logs": [],
        "baseline_risk": {
            "level": "MEDIUM", "score": 58, "terrain": "Urban",
            "drainage": "Moderate", "rainfall": "High",
            "earthquake": "Low",
            "risks": {
                "heavy_rainfall": "MEDIUM", "flooding": "MEDIUM",
                "landslide": "LOW", "earthquake": "LOW",
                "extreme_heat": "LOW", "strong_wind": "LOW"
            },
            "selected_hazards": {
                "heavy_rainfall": True, "flooding": True,
                "landslide": False, "earthquake": False,
                "extreme_heat": False, "strong_wind": False,
                "drought": False, "wildfire": False, "other": False
            },
            "risk_chains": [
                "Heavy Rainfall → Increased Surface Runoff → Drainage Pressure → Site Water Accumulation → Safety + Schedule + Quality Risks"
            ],
            "impacts": [
                "Weather-sensitive outdoor work may be interrupted.",
                "Excavation areas may accumulate water."
            ],
            "actions": [
                "Monitor weather conditions and prepare temporary rain protection.",
                "Inspect drainage systems and prepare emergency pumping equipment.",
                "Add identified environmental risks to the project risk register."
            ]
        }
    },
    "Nairobi Infrastructure": {
        "country": "Kenya", "city": "Nairobi", "address": "Nairobi, Kenya",
        "type": "Infrastructure", "workers": 180,
        "project_scale": "Medium", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 38,
        "risk": "Low", "daily_logs": [],
        "baseline_risk": {
            "level": "LOW", "score": 38, "terrain": "Urban",
            "drainage": "Good", "rainfall": "Moderate", "earthquake": "Low",
            "risks": {
                "heavy_rainfall": "LOW", "flooding": "LOW",
                "landslide": "LOW", "earthquake": "LOW",
                "extreme_heat": "LOW", "strong_wind": "LOW"
            },
            "selected_hazards": {}, "risk_chains": [],
            "impacts": ["No major environmental construction impact identified."],
            "actions": [
                "Continue routine environmental monitoring.",
                "Add identified environmental risks to the project risk register."
            ]
        }
    },
    "São Paulo Infrastructure": {
        "country": "Brazil", "city": "São Paulo", "address": "São Paulo, Brazil",
        "type": "Infrastructure", "workers": 210,
        "project_scale": "Large", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 52,
        "risk": "Medium", "daily_logs": [],
        "baseline_risk": {
            "level": "MEDIUM", "score": 52, "terrain": "Urban",
            "drainage": "Moderate", "rainfall": "High", "earthquake": "Low",
            "risks": {
                "heavy_rainfall": "MEDIUM", "flooding": "MEDIUM",
                "landslide": "LOW", "earthquake": "LOW",
                "extreme_heat": "LOW", "strong_wind": "LOW"
            },
            "selected_hazards": {}, "risk_chains": [
                "Heavy Rainfall → Increased Surface Runoff → Drainage Pressure → Site Water Accumulation → Safety + Schedule Risks"
            ],
            "impacts": ["Weather-sensitive outdoor work may be interrupted."],
            "actions": ["Monitor weather conditions.", "Inspect drainage systems regularly."]
        }
    },
    "Brazil Housing Project": {
        "country": "Brazil", "city": "São Paulo", "address": "São Paulo, Brazil",
        "type": "Housing Construction", "workers": 150,
        "project_scale": "Medium", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 35,
        "risk": "Low", "daily_logs": [],
        "baseline_risk": {
            "level": "LOW", "score": 35, "terrain": "Urban",
            "drainage": "Good", "rainfall": "Moderate", "earthquake": "Low",
            "risks": {}, "selected_hazards": {}, "risk_chains": [],
            "impacts": [],
            "actions": ["Continue routine environmental monitoring."]
        }
    },
    "Johannesburg Project": {
        "country": "South Africa", "city": "Johannesburg", "address": "Johannesburg, South Africa",
        "type": "Construction", "workers": 260,
        "project_scale": "Large", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 49,
        "risk": "Medium", "daily_logs": [],
        "baseline_risk": {
            "level": "MEDIUM", "score": 49, "terrain": "Hilly",
            "drainage": "Moderate", "rainfall": "High", "earthquake": "Low",
            "risks": {
                "heavy_rainfall": "MEDIUM", "flooding": "MEDIUM",
                "landslide": "MEDIUM", "earthquake": "LOW",
                "extreme_heat": "LOW", "strong_wind": "LOW"
            },
            "selected_hazards": {}, "risk_chains": [], "impacts": [],
            "actions": ["Inspect drainage systems.", "Monitor slope stability."]
        }
    },
    "Cape Town Housing": {
        "country": "South Africa", "city": "Cape Town", "address": "Cape Town, South Africa",
        "type": "Housing", "workers": 140,
        "project_scale": "Medium", "start_date": "2026-01-01",
        "end_date": "2027-12-31", "baseline_score": 34,
        "risk": "Low", "daily_logs": [],
        "baseline_risk": {
            "level": "LOW", "score": 34, "terrain": "Coastal",
            "drainage": "Good", "rainfall": "Low", "earthquake": "Low",
            "risks": {}, "selected_hazards": {}, "risk_chains": [],
            "impacts": [],
            "actions": ["Continue routine environmental monitoring."]
        }
    }
}


def save_projects(projects):
    ensure_data_dir()
    PROJECTS_FILE.write_text(
        json.dumps(projects, ensure_ascii=False, indent=2),
        encoding="utf-8"
    )


def load_projects():
    ensure_data_dir()
    if not PROJECTS_FILE.exists():
        projects = deepcopy(DEFAULT_PROJECTS)
        save_projects(projects)
        return projects

    try:
        projects = json.loads(PROJECTS_FILE.read_text(encoding="utf-8"))
        if not isinstance(projects, dict) or not projects:
            projects = deepcopy(DEFAULT_PROJECTS)
    except Exception:
        projects = deepcopy(DEFAULT_PROJECTS)

    changed = False
    for project in projects.values():
        if "daily_logs" not in project:
            project["daily_logs"] = []
            changed = True
        if "address" not in project:
            project["address"] = f'{project.get("city","")}, {project.get("country","")}'
            changed = True
        if "starred" not in project:
            project["starred"] = False
            changed = True
        if "pinned" not in project:
            project["pinned"] = False
            changed = True
        if "archived" not in project:
            project["archived"] = False
            changed = True
        if "ended_at" not in project:
            project["ended_at"] = None
            changed = True
        for log in project.get("daily_logs", []):
            if "log_id" not in log:
                log["log_id"] = datetime.now().strftime("%Y%m%d%H%M%S%f")
                changed = True
            if "ai_analysis" not in log:
                level = {"LOW":"LOW","MEDIUM":"MEDIUM","HIGH":"HIGH","Low":"LOW","Medium":"MEDIUM","High":"HIGH"}.get(str(log.get("severity","LOW")), "LOW")
                log["ai_analysis"] = {
                    "level": level,
                    "score": {"LOW":25,"MEDIUM":55,"HIGH":80}.get(level,25),
                    "summary": "Imported from an earlier RiskPilot log.",
                    "risks": [],
                    "source": "Migrated",
                }
                changed = True

    if changed:
        save_projects(projects)

    return projects


if "projects" not in st.session_state:
    st.session_state.projects = load_projects()

if "selected_project" not in st.session_state:
    st.session_state.selected_project = None

if "dashboard_view" not in st.session_state:
    st.session_state.dashboard_view = "overview"


def persist():
    save_projects(st.session_state.projects)


# ============================================================
# COUNTRY DATA
# ============================================================

COUNTRIES = sorted(
    [country.name for country in pycountry.countries],
    key=str.lower
)



# ============================================================
# CONTINENT CLASSIFICATION
# ============================================================

CONTINENT_CODES = {
    "Africa": set(
        "DZ AO BJ BW BF BI CV CM CF TD KM CG CD CI DJ EG GQ ER SZ ET GA GM GH GN GW KE LS LR LY MG MW ML MR MU MA MZ NA NE NG RW ST SN SC SL SO ZA SS SD TZ TG TN UG ZM ZW".split()
    ),
    "Asia": set(
        "AF AM AZ BH BD BT BN KH CN CY GE IN ID IR IQ IL JP JO KZ KW KG LA LB MY MV MN MM NP KP OM PK PS PH QA SA SG KR LK SY TJ TH TL TR TM AE UZ VN YE".split()
    ),
    "Europe": set(
        "AL AD AT BY BE BA BG HR CZ DK EE FI FR DE GR HU IS IE IT LV LI LT LU MT MD MC ME NL MK NO PL PT RO RU SM RS SK SI ES SE CH UA GB VA".split()
    ),
    "North America": set(
        "CA US MX AG BS BB BZ CR CU DM DO SV GD GT HT HN JM NI PA KN LC VC TT".split()
    ),
    "South America": set(
        "AR BO BR CL CO EC GY PY PE SR UY VE".split()
    ),
    "Oceania": set(
        "AU FJ KI MH FM NR NZ PW PG WS SB TO TV VU".split()
    ),
}


def get_continent(country_name):
    try:
        country = pycountry.countries.get(name=country_name)
        code = country.alpha_2 if country else ""
    except Exception:
        code = ""

    for continent, codes in CONTINENT_CODES.items():
        if code in codes:
            return continent

    # Useful fallbacks for common names / territories.
    normalized = str(country_name).strip().lower()
    fallback = {
        "russia": "Europe",
        "taiwan": "Asia",
        "kosovo": "Europe",
        "western sahara": "Africa",
        "réunion": "Africa",
        "reunion": "Africa",
    }
    return fallback.get(normalized, "Other")


CONTINENT_ORDER = [
    "Africa",
    "Asia",
    "Europe",
    "North America",
    "South America",
    "Oceania",
    "Other",
]

CONTINENT_ICONS = {
    "Africa": "🌍",
    "Asia": "🌏",
    "Europe": "🇪🇺",
    "North America": "🌎",
    "South America": "🌎",
    "Oceania": "🌊",
    "Other": "🗺️",
}



# ============================================================
# PROJECT LIFECYCLE / AI DAILY LOGS
# ============================================================

def normalize_ai_level(value):
    text = str(value or "").strip().upper()
    mapping = {
        "低": "LOW", "低风险": "LOW", "LOW": "LOW",
        "中": "MEDIUM", "中风险": "MEDIUM", "MEDIUM": "MEDIUM",
        "高": "HIGH", "高风险": "HIGH", "HIGH": "HIGH",
    }
    return mapping.get(text, "LOW")

def ai_baseline_assessment(
    country,
    city,
    address,
    project_type,
    project_scale,
    workers,
    start_date,
    end_date,
):
    """
    Build the project's initial environmental baseline.

    The assessment uses the existing RiskPilot AI risk agent.
    It returns the structure expected by New Project and
    Project Dashboard.
    """

    prompt = f"""
You are RiskPilot's pre-project environmental risk assessment agent.

Assess the construction project's baseline environmental risk
before construction begins.

PROJECT INFORMATION
Country: {country}
City: {city}
Project Address: {address}
Project Type: {project_type}
Project Scale: {project_scale}
Workers: {workers}
Planned Start Date: {start_date}
Planned End Date: {end_date}

Analyze the project location and construction context.

Assess:

1. Terrain
2. Drainage exposure
3. Heavy rainfall
4. Flooding
5. Landslide
6. Earthquake
7. Extreme heat
8. Strong wind
9. Drought
10. Wildfire

For each hazard, classify the risk as exactly:
LOW, MEDIUM, or HIGH.

Then identify realistic environmental risk chains,
potential construction impacts, and preventive actions.

Return ONLY valid JSON in this exact structure:

{{
    "level": "LOW",
    "score": 35,
    "terrain": "Urban",
    "drainage": "Good",
    "rainfall": "Moderate",
    "earthquake": "Low",

    "risks": {{
        "heavy_rainfall": "LOW",
        "flooding": "LOW",
        "landslide": "LOW",
        "earthquake": "LOW",
        "extreme_heat": "LOW",
        "strong_wind": "LOW",
        "drought": "LOW",
        "wildfire": "LOW"
    }},

    "selected_hazards": {{
        "heavy_rainfall": false,
        "flooding": false,
        "landslide": false,
        "earthquake": false,
        "extreme_heat": false,
        "strong_wind": false,
        "drought": false,
        "wildfire": false,
        "other": false
    }},

    "risk_chains": [],

    "impacts": [],

    "actions": []
}}

RULES:

- score must be an integer from 0 to 100.
- LOW = 0-44
- MEDIUM = 45-69
- HIGH = 70-100
- level must match score.
- Do not invent precise measurements that are unavailable.
- Use reasonable environmental evidence for the stated location.
- selected_hazards should be true only for meaningful hazards.
- risk_chains must contain concise cause → effect chains.
- impacts must describe realistic construction consequences.
- actions must be practical construction risk controls.
"""

    try:
        # ----------------------------------------------------
        # Use the same AI risk agent already used by Daily Logs.
        # ----------------------------------------------------

        from agents.risk_agent import RiskAgent

        agent = RiskAgent()

        result = agent.analyze(prompt)

        if not isinstance(result, dict):
            raise ValueError(
                "AI baseline returned an invalid response."
            )

        # ----------------------------------------------------
        # Normalize score
        # ----------------------------------------------------

        raw_score = result.get(
            "score",
            result.get("overall_score", 0),
        )

        try:
            score = int(float(raw_score))
        except (TypeError, ValueError):
            score = 0

        score = max(
            0,
            min(100, score),
        )

        # ----------------------------------------------------
        # Normalize level
        # ----------------------------------------------------

        raw_level = result.get(
            "level",
            result.get("overall_level"),
        )

        if raw_level:
            level = normalize_ai_level(
                raw_level
            )
        else:
            level = level_from_score(score)

        # Make sure score and level agree.
        if score >= 70:
            level = "HIGH"
        elif score >= 45:
            level = "MEDIUM"
        else:
            level = "LOW"

        # ----------------------------------------------------
        # Environmental fields
        # ----------------------------------------------------

        risks = result.get(
            "risks",
            {},
        )

        if not isinstance(risks, dict):
            risks = {}

        hazard_names = [
            "heavy_rainfall",
            "flooding",
            "landslide",
            "earthquake",
            "extreme_heat",
            "strong_wind",
            "drought",
            "wildfire",
        ]

        normalized_risks = {}

        for hazard in hazard_names:
            value = risks.get(
                hazard,
                "LOW",
            )

            normalized_risks[hazard] = normalize_ai_level(
                value
            )

        # ----------------------------------------------------
        # Selected hazards
        # ----------------------------------------------------

        selected_hazards = result.get(
            "selected_hazards",
            {},
        )

        if not isinstance(
            selected_hazards,
            dict,
        ):
            selected_hazards = {}

        normalized_selected_hazards = {}

        for hazard in hazard_names:
            normalized_selected_hazards[hazard] = bool(
                selected_hazards.get(
                    hazard,
                    normalized_risks[hazard] != "LOW",
                )
            )

        normalized_selected_hazards["other"] = bool(
            selected_hazards.get(
                "other",
                False,
            )
        )

        # ----------------------------------------------------
        # Lists
        # ----------------------------------------------------

        risk_chains = result.get(
            "risk_chains",
            [],
        )

        impacts = result.get(
            "impacts",
            [],
        )

        actions = result.get(
            "actions",
            [],
        )

        if not isinstance(risk_chains, list):
            risk_chains = []

        if not isinstance(impacts, list):
            impacts = []

        if not isinstance(actions, list):
            actions = []

        risk_chains = [
            str(item).strip()
            for item in risk_chains
            if str(item).strip()
        ]

        impacts = [
            str(item).strip()
            for item in impacts
            if str(item).strip()
        ]

        actions = [
            str(item).strip()
            for item in actions
            if str(item).strip()
        ]

        # ----------------------------------------------------
        # Return structure expected by the current app.
        # ----------------------------------------------------

        return {
            "success": True,

            "level": level,

            "score": score,

            "terrain": str(
                result.get(
                    "terrain",
                    "Unknown",
                )
            ),

            "drainage": str(
                result.get(
                    "drainage",
                    "Unknown",
                )
            ),

            "rainfall": str(
                result.get(
                    "rainfall",
                    "Unknown",
                )
            ),

            "earthquake": str(
                result.get(
                    "earthquake",
                    normalized_risks.get(
                        "earthquake",
                        "LOW",
                    ),
                )
            ),

            "risks": normalized_risks,

            "selected_hazards": normalized_selected_hazards,

            "risk_chains": risk_chains,

            "impacts": impacts,

            "actions": actions,

            "source": "AI",
        }

    except Exception as exc:

        # ----------------------------------------------------
        # Safe fallback
        #
        # If the AI agent/API is unavailable, the project can
        # still be created rather than crashing the application.
        # ----------------------------------------------------

        return {
            "success": True,

            "level": "LOW",

            "score": 25,

            "terrain": "Unknown",

            "drainage": "Unknown",

            "rainfall": "Unknown",

            "earthquake": "Unknown",

            "risks": {
                "heavy_rainfall": "LOW",
                "flooding": "LOW",
                "landslide": "LOW",
                "earthquake": "LOW",
                "extreme_heat": "LOW",
                "strong_wind": "LOW",
                "drought": "LOW",
                "wildfire": "LOW",
            },

            "selected_hazards": {
                "heavy_rainfall": False,
                "flooding": False,
                "landslide": False,
                "earthquake": False,
                "extreme_heat": False,
                "strong_wind": False,
                "drought": False,
                "wildfire": False,
                "other": False,
            },

            "risk_chains": [],

            "impacts": [
                "AI environmental assessment was unavailable."
            ],

            "actions": [
                "Verify environmental conditions manually "
                "before construction begins."
            ],

            "source": "Fallback",

            "error": str(exc),
        }

def ai_analyze_daily_log(title, description):
    """Analyze a site log with the project's AI risk agent.
    The user never chooses the severity; the AI does.
    """
    text = f"日志标题：{title}\n施工情况：{description}".strip()

    try:
        from agents.risk_agent import RiskAgent
        result = RiskAgent().analyze(text)

        level = normalize_ai_level(result.get("overall_level"))
        score = int(result.get("overall_score", 0) or 0)
        score = max(0, min(100, score))

        return {
            "level": level,
            "score": score,
            "summary": str(result.get("summary", "")).strip(),
            "risks": result.get("risks", []) if isinstance(result.get("risks", []), list) else [],
            "source": "AI",
        }
    except Exception as exc:
        # Demo-safe fallback. The app remains usable if the API is unavailable.
        p, reasons = log_signal({
            "title": title,
            "description": description,
            "severity": "LOW",
        })
        score = min(100, p * 4)
        return {
            "level": level_from_score(score),
            "score": score,
            "summary": "AI analysis unavailable; temporary rule-based assessment was used.",
            "risks": [],
            "reasons": reasons,
            "source": "Fallback",
            "error": str(exc),
        }

def ai_explain_current_risk(project, current, weather=None):
    """Use AI to explain why the project's current risk is at its current level."""

    baseline = project.get("baseline_risk", {})
    logs = project.get("daily_logs", [])

    # Keep the AI input focused on the information that actually
    # determines the current project risk.
    recent_logs = logs[-5:] if logs else []

    log_text = []

    for log in recent_logs:
        analysis = log.get("ai_analysis", {})

        log_text.append({
            "date": log.get("date", ""),
            "title": log.get("title", ""),
            "description": log.get("description", ""),
            "risk": analysis.get(
                "level",
                log.get("severity", "LOW")
            ),
            "score": analysis.get("score", 0),
        })

    weather_current = {}

    if weather:
        weather_current = weather.get(
            "current",
            {}
        )

    payload = {
        "project": {
            "name": project.get("name", ""),
            "country": project.get("country", ""),
            "city": project.get("city", ""),
            "type": project.get("type", ""),
            "project_scale": project.get("project_scale", ""),
            "workers": project.get("workers", 0),
        },

        "baseline": {
            "level": baseline.get("level", "LOW"),
            "score": baseline.get("score", 0),
            "terrain": baseline.get("terrain", "Unknown"),
            "drainage": baseline.get("drainage", "Unknown"),
            "rainfall": baseline.get("rainfall", "Unknown"),
            "earthquake": baseline.get("earthquake", "Unknown"),
            "risks": baseline.get("risks", {}),
        },

        "current_risk": {
            "level": current.get("level", "LOW"),
            "score": current.get("score", 0),
            "baseline_component": current.get(
                "baseline_component",
                0
            ),
            "weather_signal": current.get(
                "weather_signal",
                0
            ),
            "log_signal": current.get(
                "log_signal",
                0
            ),
            "reasons": current.get(
                "reasons",
                []
            ),
        },

        "weather": weather_current,

        "recent_logs": log_text,
    }

    prompt = f"""
You are RiskPilot's construction risk intelligence assistant.

Analyze why the project's CURRENT RISK is at its present level.

Do NOT calculate a new risk score.
Do NOT change the current risk level.
Your task is to explain the existing risk assessment clearly.

Project data:
{json.dumps(payload, ensure_ascii=False, indent=2)}

Return JSON with exactly these fields:

{{
    "summary": "A concise explanation of why the current risk is at this level.",
    "key_factors": [
        {{
            "factor": "Factor name",
            "impact": "HIGH/MEDIUM/LOW",
            "explanation": "Why this factor affects the current project risk."
        }}
    ],
    "weather_impact": "Explain whether current weather is affecting risk.",
    "log_impact": "Explain whether recent field logs are affecting risk.",
    "baseline_impact": "Explain how the original environmental baseline affects current risk.",
    "recommendation": "One concise recommendation for what the project team should focus on next."
}}

Rules:
- Base the explanation ONLY on the supplied project data.
- Do not invent incidents or weather conditions.
- Clearly distinguish baseline risks from newly observed risks.
- Keep the explanation practical for a construction project manager.
- Use English.
"""

    try:
        from agents.risk_agent import RiskAgent

        result = RiskAgent().explain_current_risk(payload)

        if not isinstance(result, dict):
            raise ValueError("AI returned an invalid response.")

        return {
            "success": True,
            "summary": str(
                result.get("summary", "")
            ).strip(),

            "key_factors": (
                result.get("key_factors", [])
                if isinstance(
                    result.get("key_factors", []),
                    list
                )
                else []
            ),

            "weather_impact": str(
                result.get("weather_impact", "")
            ).strip(),

            "log_impact": str(
                result.get("log_impact", "")
            ).strip(),

            "baseline_impact": str(
                result.get("baseline_impact", "")
            ).strip(),

            "recommendation": str(
                result.get("recommendation", "")
            ).strip(),

            "source": "AI",
        }

    except Exception as exc:

        return {
            "success": False,
            "summary": (
                "AI explanation is temporarily unavailable."
            ),
            "key_factors": [],
            "weather_impact": "",
            "log_impact": "",
            "baseline_impact": "",
            "recommendation": "",
            "source": "Fallback",
            "error": str(exc),
        }


def enrich_log(log):
    """Migrate old logs while keeping their original information."""
    changed = False
    if not log.get("log_id"):
        log["log_id"] = datetime.now().strftime("%Y%m%d%H%M%S%f")
        changed = True

    if "ai_analysis" not in log:
        old_level = normalize_ai_level(log.get("severity", "LOW"))
        log["ai_analysis"] = {
            "level": old_level,
            "score": {"LOW": 25, "MEDIUM": 55, "HIGH": 80}.get(old_level, 25),
            "summary": "Imported from an earlier RiskPilot log.",
            "risks": [],
            "source": "Migrated",
        }
        changed = True

    # Severity is now derived from AI, not selected by the user.
    ai_level = normalize_ai_level(
        log.get("ai_analysis", {}).get("level", log.get("severity", "LOW"))
    )
    if log.get("severity") != ai_level:
        log["severity"] = ai_level
        changed = True

    return changed


def ensure_project_flags(project):
    changed = False
    defaults = {
        "starred": False,
        "pinned": False,
        "archived": False,
        "ended_at": None,
    }

    for key, value in defaults.items():
        if key not in project:
            project[key] = value
            changed = True

    if "daily_logs" not in project:
        project["daily_logs"] = []
        changed = True

    for log in project.get("daily_logs", []):
        if enrich_log(log):
            changed = True

    return changed


def toggle_project_flag(project_name, flag):
    project = st.session_state.projects.get(project_name)
    if not project:
        return
    project[flag] = not bool(project.get(flag, False))
    persist()
    st.rerun()


def end_project(project_name):
    project = st.session_state.projects.get(project_name)
    if not project:
        return
    project["archived"] = True
    project["ended_at"] = str(date.today())
    project["pinned"] = False
    persist()
    st.session_state.selected_project = None
    st.session_state.dashboard_view = "overview"


def reopen_project(project_name):
    project = st.session_state.projects.get(project_name)
    if not project:
        return
    project["archived"] = False
    project["ended_at"] = None
    persist()
    st.rerun()


def project_sort_key(item):
    name, project = item
    return (
        -int(bool(project.get("starred", False))),
        name.lower(),
    )


def render_project_card(name, project, compact=False, historical=False):
    ensure_project_flags(project)

    risk = str(project.get("risk", "LOW")).upper()
    starred = bool(project.get("starred", False))
    pinned = bool(project.get("pinned", False))

    title_prefix = ""
    if pinned and not historical:
        title_prefix += "📌 "
    if starred:
        title_prefix += "⭐ "

    with st.container(border=True):
        left, mid, actions = st.columns([4, 3, 2])

        with left:
            st.markdown(f"### {title_prefix}{risk_icon(risk)} {name}")
            st.caption(
                f'📍 {project.get("city", "")}, '
                f'{project.get("country", "")} · '
                f'{project.get("type", "Construction")}'
            )
            if historical:
                st.caption(
                    f'🗃️ Ended {project.get("ended_at") or "—"} · '
                    f'{len(project.get("daily_logs", []))} historical logs'
                )

        with mid:
            st.write(f'**Risk:** {risk}')
            st.write(
                f'**Workers:** {int(project.get("workers", 0) or 0):,}'
            )
            st.write(
                f'**Daily logs:** {len(project.get("daily_logs", []))}'
            )

        with actions:
            if not historical:
                if st.button(
                    "⭐ Starred" if starred else "☆ Star",
                    key=f"star_{name}",
                    use_container_width=True,
                ):
                    toggle_project_flag(name, "starred")

                if st.button(
                    "📌 Pinned" if pinned else "📍 Pin",
                    key=f"pin_{name}",
                    use_container_width=True,
                ):
                    toggle_project_flag(name, "pinned")

            if st.button(
                "View History →" if historical else "Open →",
                key=f"open_{'history' if historical else 'active'}_{name}",
                use_container_width=True,
            ):
                open_project(name)


def historical_projects():
    return {
        name: project
        for name, project in st.session_state.projects.items()
        if bool(project.get("archived", False))
    }


def active_projects():
    return {
        name: project
        for name, project in st.session_state.projects.items()
        if not bool(project.get("archived", False))
    }


# ============================================================
# BASELINE
# ============================================================

def calculate_baseline(
    country, city, project_type, project_scale,
    start_date, end_date, terrain, drainage, rainfall,
    earthquake, heavy_rain, flooding, landslide,
    earthquake_hazard, extreme_heat, strong_wind,
    drought, wildfire, other_hazard
):
    score = 20

    score += {"Moderate": 5, "High": 12, "Extreme": 20}.get(rainfall, 0)
    score += {"Moderate": 5, "Poor": 15}.get(drainage, 0)
    score += {
        "Hilly": 8, "Mountainous": 12,
        "River Valley": 10, "Coastal": 6
    }.get(terrain, 0)
    score += {"Moderate": 8, "High": 15}.get(earthquake, 0)

    for enabled, points in [
        (heavy_rain, 8), (flooding, 12), (landslide, 12),
        (earthquake_hazard, 10), (extreme_heat, 5),
        (strong_wind, 5), (drought, 4), (wildfire, 5),
        (other_hazard, 5)
    ]:
        if enabled:
            score += points

    score = min(score, 100)

    rainfall_level = (
        "HIGH" if rainfall == "Extreme" or heavy_rain
        else "MEDIUM" if rainfall == "High"
        else "LOW"
    )
    flooding_level = (
        "HIGH" if flooding or drainage == "Poor"
        else "MEDIUM" if drainage == "Moderate"
        else "LOW"
    )
    landslide_level = (
        "HIGH"
        if landslide and terrain in ["Hilly", "Mountainous", "River Valley"]
        else "MEDIUM"
        if landslide or terrain in ["Hilly", "Mountainous"]
        else "LOW"
    )
    earthquake_level = (
        "HIGH" if earthquake == "High" or earthquake_hazard
        else "MEDIUM" if earthquake == "Moderate"
        else "LOW"
    )

    risks = {
        "heavy_rainfall": rainfall_level,
        "flooding": flooding_level,
        "landslide": landslide_level,
        "earthquake": earthquake_level,
        "extreme_heat": "MEDIUM" if extreme_heat else "LOW",
        "strong_wind": "MEDIUM" if strong_wind else "LOW",
    }

    chains, impacts, actions = [], [], []

    if heavy_rain or rainfall in ["High", "Extreme"]:
        chains.append(
            "Heavy Rainfall → Increased Surface Runoff → Drainage Pressure → "
            "Site Water Accumulation → Safety + Schedule + Quality Risks"
        )
        impacts.append("Weather-sensitive outdoor work may be interrupted.")
        actions.append("Monitor weather conditions and prepare temporary rain protection.")

    if flooding or drainage == "Poor":
        chains.append(
            "Flooding → Construction Area Inundation → Equipment / Material Damage → "
            "Work Interruption → Schedule Delay"
        )
        impacts.append("Excavation areas may accumulate water.")
        actions.append("Inspect drainage systems and prepare emergency pumping equipment.")

    if landslide:
        chains.append(
            "Heavy Rainfall → Soil Saturation → Slope Instability → Landslide → "
            "Worker + Equipment Safety Risk"
        )
        impacts.append("Excavation and slope stability may require additional monitoring.")
        actions.append("Inspect slopes and excavation edges after heavy rainfall.")

    if earthquake_hazard:
        chains.append(
            "Earthquake → Ground Movement → Structural / Equipment Damage → "
            "Work Interruption → Safety + Schedule Risk"
        )
        impacts.append("Structural and equipment safety may be affected by ground movement.")
        actions.append("Review seismic emergency procedures and structural requirements.")

    if extreme_heat:
        impacts.append("Extreme heat may increase worker fatigue and reduce productivity.")
        actions.append("Plan appropriate rest periods and monitor worker heat exposure.")

    if strong_wind:
        impacts.append("Strong winds may affect lifting operations and temporary structures.")
        actions.append("Establish wind-related suspension criteria for lifting operations.")

    if drought:
        impacts.append("Construction water availability may require additional planning.")
        actions.append("Review construction water availability and emergency supply plans.")

    if wildfire:
        impacts.append("Emergency evacuation and fire response planning may be required.")
        actions.append("Review emergency evacuation and fire response procedures.")

    if not impacts:
        impacts.append(
            "No major environmental construction impact has been identified "
            "from the selected conditions."
        )

    actions.append("Add identified environmental risks to the project risk register.")

    return {
        "score": score,
        "level": level_from_score(score),
        "country": country,
        "city": city.strip(),
        "project_type": project_type,
        "project_scale": project_scale,
        "start_date": str(start_date),
        "end_date": str(end_date),
        "terrain": terrain,
        "drainage": drainage,
        "rainfall": rainfall,
        "earthquake": earthquake,
        "risks": risks,
        "selected_hazards": {
            "heavy_rainfall": heavy_rain,
            "flooding": flooding,
            "landslide": landslide,
            "earthquake": earthquake_hazard,
            "extreme_heat": extreme_heat,
            "strong_wind": strong_wind,
            "drought": drought,
            "wildfire": wildfire,
            "other": other_hazard,
        },
        "risk_chains": chains,
        "impacts": impacts,
        "actions": actions,
    }


# ============================================================
# LOCATION / WEATHER / TERRAIN
# ============================================================

@st.cache_data(ttl=86400, show_spinner=False)
def geocode_location(address, city, country):
    query = (address or "").strip() or f"{city}, {country}"

    try:
        r = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={
                "q": query,
                "format": "json",
                "limit": 1,
                "addressdetails": 1,
            },
            headers={"User-Agent": "RiskPilot Construction Risk Manager/1.0"},
            timeout=15,
        )
        r.raise_for_status()
        results = r.json()

        if not results:
            r = requests.get(
                "https://nominatim.openstreetmap.org/search",
                params={
                    "q": f"{city}, {country}",
                    "format": "json",
                    "limit": 1,
                },
                headers={"User-Agent": "RiskPilot Construction Risk Manager/1.0"},
                timeout=15,
            )
            r.raise_for_status()
            results = r.json()

        if not results:
            return None

        result = results[0]
        return {
            "latitude": float(result["lat"]),
            "longitude": float(result["lon"]),
            "display_name": result.get("display_name", query),
        }

    except Exception:
        return None


@st.cache_data(ttl=1800, show_spinner=False)
def get_weather(latitude, longitude):
    try:
        r = requests.get(
            "https://api.open-meteo.com/v1/forecast",
            params={
                "latitude": latitude,
                "longitude": longitude,
                "current": (
                    "temperature_2m,relative_humidity_2m,precipitation,"
                    "weather_code,wind_speed_10m"
                ),
                "daily": (
                    "temperature_2m_max,temperature_2m_min,"
                    "precipitation_sum,weather_code,wind_speed_10m_max"
                ),
                "forecast_days": 7,
                "timezone": "auto",
            },
            timeout=20,
        )
        r.raise_for_status()
        return r.json()
    except Exception:
        return None



@st.cache_data(ttl=1800, show_spinner=False)
def get_historical_weather(latitude, longitude, start_day, end_day):
    """Fetch past weather so logs dated before project creation still get a risk."""
    try:
        r = requests.get(
            "https://archive-api.open-meteo.com/v1/archive",
            params={
                "latitude": latitude,
                "longitude": longitude,
                "start_date": str(start_day),
                "end_date": str(end_day),
                "daily": (
                    "temperature_2m_max,temperature_2m_min,"
                    "precipitation_sum,wind_speed_10m_max"
                ),
                "timezone": "auto",
            },
            timeout=25,
        )
        r.raise_for_status()
        return r.json()
    except Exception:
        return None


def weather_range_dataframe(latitude, longitude, log_dates=None):
    """Combine historical observations and the current/future forecast."""
    frames = []
    dates = sorted([str(x) for x in (log_dates or []) if x])

    if dates and min(dates) <= str(date.today()):
        historical_end = min(max(dates), str(date.today()))
        if min(dates) <= historical_end:
            historical = get_historical_weather(
                latitude, longitude, min(dates), historical_end
            )
            if historical:
                frames.append(weather_dataframe(historical))

    forecast = get_weather(latitude, longitude)
    if forecast:
        frames.append(weather_dataframe(forecast))

    if not frames:
        return pd.DataFrame(
            columns=[
                "date",
                "Temperature Max (°C)",
                "Temperature Min (°C)",
                "Precipitation (mm)",
                "Wind Max (km/h)",
            ]
        )

    df = pd.concat(frames, ignore_index=True)
    df["date"] = pd.to_datetime(df["date"])
    return (
        df.drop_duplicates(subset=["date"])
        .sort_values("date")
        .reset_index(drop=True)
    )


@st.cache_data(ttl=86400, show_spinner=False)
def get_elevation_grid(latitude, longitude, span=0.04, grid=9):
    try:
        offsets = [
            -span + 2 * span * i / (grid - 1)
            for i in range(grid)
        ]

        lats = [latitude + x for x in offsets]
        lons = [longitude + x for x in offsets]

        lat_list = []
        lon_list = []

        for lat in lats:
            for lon in lons:
                lat_list.append(lat)
                lon_list.append(lon)

        r = requests.get(
            "https://api.open-meteo.com/v1/elevation",
            params={
                "latitude": ",".join(map(str, lat_list)),
                "longitude": ",".join(map(str, lon_list)),
            },
            timeout=20,
        )
        r.raise_for_status()

        elevations = r.json().get("elevation", [])

        if len(elevations) != len(lat_list):
            return None

        rows = []

        for i, lat in enumerate(lats):
            for j, lon in enumerate(lons):
                rows.append({
                    "latitude": lat,
                    "longitude": lon,
                    "elevation": float(elevations[i * grid + j]),
                })

        return pd.DataFrame(rows)

    except Exception:
        return None


def weather_dataframe(weather):
    daily = weather.get("daily", {})

    return pd.DataFrame({
        "date": pd.to_datetime(daily.get("time", [])),
        "Temperature Max (°C)": daily.get("temperature_2m_max", []),
        "Temperature Min (°C)": daily.get("temperature_2m_min", []),
        "Precipitation (mm)": daily.get("precipitation_sum", []),
        "Wind Max (km/h)": daily.get("wind_speed_10m_max", []),
    })


def weather_signal(weather):
    if not weather:
        return 0, "LOW", []

    current = weather.get("current", {})
    daily = weather.get("daily", {})

    current_precip = float(current.get("precipitation") or 0)

    max_precip = max(
        [float(x or 0) for x in daily.get("precipitation_sum", [])] or [0]
    )

    max_wind = max(
        [float(x or 0) for x in daily.get("wind_speed_10m_max", [])] or [0]
    )

    max_temp = max(
        [float(x or 0) for x in daily.get("temperature_2m_max", [])] or [0]
    )

    points = 0
    reasons = []

    if current_precip >= 10 or max_precip >= 20:
        points += 10
        reasons.append("Heavy precipitation")
    elif current_precip >= 2 or max_precip >= 8:
        points += 5
        reasons.append("Elevated precipitation")

    if max_wind >= 50:
        points += 8
        reasons.append("Strong wind")
    elif max_wind >= 30:
        points += 4
        reasons.append("Elevated wind")

    if max_temp >= 35:
        points += 6
        reasons.append("Extreme heat")
    elif max_temp >= 30:
        points += 2
        reasons.append("High temperature")

    level = (
        "HIGH" if points >= 12
        else "MEDIUM" if points >= 5
        else "LOW"
    )

    return points, level, reasons


# ============================================================
# CURRENT RISK + DAILY RISK
# ============================================================

def log_signal(log):
    text = (
        f'{log.get("title", "")} {log.get("description", "")}'
    ).lower()

    points = 0
    reasons = []

    groups = [
        (
            ["accident", "injury", "unsafe", "collapse", "failure", "leak", "fire"],
            12,
            "Safety / incident signal",
        ),
        (
            ["delay", "late", "shortage", "missing", "supply", "delivery"],
            7,
            "Schedule / supply signal",
        ),
        (
            ["rain", "flood", "water", "mud", "storm"],
            6,
            "Weather / water signal",
        ),
        (
            ["crane", "equipment", "machine", "malfunction"],
            8,
            "Equipment signal",
        ),
    ]

    for words, value, label in groups:
        if any(word in text for word in words):
            points += value
            reasons.append(label)

    severity = str(log.get("severity", "LOW")).upper()
    points += {"MEDIUM": 3, "HIGH": 8}.get(severity, 0)

    return points, reasons


def compute_current_risk(project, weather):
    baseline = float(project.get("baseline_score", 0))

    weather_points, weather_level, weather_reasons = weather_signal(weather)

    recent_logs = sorted(
        project.get("daily_logs", []),
        key=lambda x: str(x.get("date", "")),
    )[-7:]

    log_points = 0
    log_reasons = []

    for log in recent_logs:
        analysis = log.get("ai_analysis", {})
        if analysis.get("score") is not None:
            # Recent AI assessment contributes to the current picture.
            log_points += min(8, round(float(analysis.get("score", 0)) * 0.10))
            if normalize_ai_level(analysis.get("level")) != "LOW":
                log_reasons.append(
                    f'AI site-log risk: {normalize_ai_level(analysis.get("level"))}'
                )
        else:
            p, reasons = log_signal(log)
            log_points += p
            log_reasons.extend(reasons)

    score = min(
        100,
        round(baseline + weather_points + min(log_points, 25))
    )

    reasons = list(dict.fromkeys(weather_reasons + log_reasons))
    if not reasons:
        reasons = ["No significant recent signal detected."]

    return {
        "score": score,
        "level": level_from_score(score),
        "baseline_component": round(baseline),
        "weather_signal": weather_points,
        "log_signal": min(log_points, 25),
        "reasons": reasons,
        "updated_at": datetime.now().isoformat(timespec="minutes"),
    }


def build_daily_risk(project, weather_df):
    """Build a risk timeline from BOTH weather dates and every log date."""
    logs = project.get("daily_logs", [])
    logs_by_date = {}

    for log in logs:
        day = str(log.get("date", ""))
        if day:
            logs_by_date.setdefault(day, []).append(log)

    weather_by_date = {}
    if weather_df is not None and not weather_df.empty:
        for _, row in weather_df.iterrows():
            day = pd.to_datetime(row["date"]).strftime("%Y-%m-%d")
            weather_by_date[day] = row

    all_dates = sorted(set(weather_by_date) | set(logs_by_date))
    baseline = float(project.get("baseline_score", 0))
    rows = []

    for day in all_dates:
        row = weather_by_date.get(day)

        precipitation = (
            float(row.get("Precipitation (mm)", 0) or 0)
            if row is not None else 0
        )
        temperature = (
            float(row.get("Temperature Max (°C)", 0) or 0)
            if row is not None else 0
        )
        wind = (
            float(row.get("Wind Max (km/h)", 0) or 0)
            if row is not None else 0
        )

        signal = 0
        reasons = []

        if precipitation >= 20:
            signal += 10
            reasons.append("Heavy rain")
        elif precipitation >= 8:
            signal += 5
            reasons.append("Rain")

        if wind >= 50:
            signal += 8
            reasons.append("Strong wind")
        elif wind >= 30:
            signal += 4
            reasons.append("Elevated wind")

        if temperature >= 35:
            signal += 6
            reasons.append("Extreme heat")
        elif temperature >= 30:
            signal += 2
            reasons.append("High temperature")

        for log in logs_by_date.get(day, []):
            analysis = log.get("ai_analysis", {})
            ai_score = analysis.get("score")
            ai_level = normalize_ai_level(
                analysis.get("level", log.get("severity", "LOW"))
            )

            if ai_score is not None:
                # AI score is converted into a daily contribution without
                # replacing the project's baseline.
                signal += round(float(ai_score) * 0.22)
            else:
                p, log_reasons = log_signal(log)
                signal += p
                reasons.extend(log_reasons)

            if ai_level != "LOW":
                reasons.append(
                    f'AI log risk: {ai_level}'
                )

            summary = str(analysis.get("summary", "")).strip()
            if summary:
                reasons.append(summary[:120])

        score = min(100, round(baseline + min(signal, 40)))

        rows.append({
            "date": pd.to_datetime(day),
            "risk": level_from_score(score),
            "risk_score": score,
            "reasons": " · ".join(dict.fromkeys(reasons)) or "Baseline only",
        })

    return pd.DataFrame(rows)



def render_contour_map(elevation_df, location):
    """Render an elevation heat/contour map without matplotlib or numpy."""
    if elevation_df is None or elevation_df.empty:
        return

    pivot = elevation_df.pivot(
        index="latitude",
        columns="longitude",
        values="elevation",
    ).sort_index()

    lats = [float(x) for x in pivot.index.tolist()]
    lons = [float(x) for x in pivot.columns.tolist()]
    grid = [
        [float(v) for v in row]
        for row in pivot.values.tolist()
    ]

    if len(grid) < 2 or len(grid[0]) < 2:
        st.warning("Not enough elevation points to build a terrain map.")
        return

    width = 900
    height = 480
    pad = 48
    plot_w = width - 2 * pad
    plot_h = height - 2 * pad

    zmin = min(min(row) for row in grid)
    zmax = max(max(row) for row in grid)
    zrange = max(zmax - zmin, 1.0)

    def sx(j):
        return pad + j * plot_w / (len(lons) - 1)

    def sy(i):
        return pad + (len(grid) - 1 - i) * plot_h / (len(grid) - 1)

    def hex_color(value):
        # Neutral professional elevation ramp: low -> high.
        t = max(0.0, min(1.0, (value - zmin) / zrange))
        r = int(236 - 120 * t)
        g = int(244 - 75 * t)
        b = int(238 - 20 * t)
        return f"#{r:02x}{g:02x}{b:02x}"

    svg = [
        f'<svg viewBox="0 0 {width} {height}" '
        'xmlns="http://www.w3.org/2000/svg" '
        'style="width:100%;height:auto;border-radius:12px;'
        'background:#f8fafc;">'
    ]

    # Background elevation cells.
    for i in range(len(grid) - 1):
        for j in range(len(grid[0]) - 1):
            x1, x2 = sx(j), sx(j + 1)
            y1, y2 = sy(i + 1), sy(i)
            avg = (
                grid[i][j]
                + grid[i + 1][j]
                + grid[i][j + 1]
                + grid[i + 1][j + 1]
            ) / 4
            svg.append(
                f'<rect x="{x1:.2f}" y="{y1:.2f}" '
                f'width="{x2-x1:.2f}" height="{y2-y1:.2f}" '
                f'fill="{hex_color(avg)}"/>'
            )

    # Marching-squares style contour segments.
    contour_count = 8
    for level_index in range(1, contour_count + 1):
        level = zmin + zrange * level_index / (contour_count + 1)

        for i in range(len(grid) - 1):
            for j in range(len(grid[0]) - 1):
                a = grid[i][j]
                b = grid[i][j + 1]
                c = grid[i + 1][j + 1]
                d = grid[i + 1][j]

                edges = []

                def interp(v1, v2, x1, y1, x2, y2):
                    if v1 == v2:
                        t = 0.5
                    else:
                        t = (level - v1) / (v2 - v1)
                    t = max(0.0, min(1.0, t))
                    return (
                        x1 + (x2 - x1) * t,
                        y1 + (y2 - y1) * t,
                    )

                # Top
                if (a < level) != (b < level):
                    edges.append(
                        interp(
                            a, b,
                            sx(j), sy(i),
                            sx(j + 1), sy(i),
                        )
                    )

                # Right
                if (b < level) != (c < level):
                    edges.append(
                        interp(
                            b, c,
                            sx(j + 1), sy(i),
                            sx(j + 1), sy(i + 1),
                        )
                    )

                # Bottom
                if (c < level) != (d < level):
                    edges.append(
                        interp(
                            c, d,
                            sx(j + 1), sy(i + 1),
                            sx(j), sy(i + 1),
                        )
                    )

                # Left
                if (d < level) != (a < level):
                    edges.append(
                        interp(
                            d, a,
                            sx(j), sy(i + 1),
                            sx(j), sy(i),
                        )
                    )

                for k in range(0, len(edges) - 1, 2):
                    x1, y1 = edges[k]
                    x2, y2 = edges[k + 1]
                    svg.append(
                        f'<line x1="{x1:.2f}" y1="{y1:.2f}" '
                        f'x2="{x2:.2f}" y2="{y2:.2f}" '
                        'stroke="#64748b" stroke-width="1.4" '
                        'stroke-opacity="0.72"/>'
                    )

    # Project location marker.
    lon = float(location["longitude"])
    lat = float(location["latitude"])

    lon_min, lon_max = min(lons), max(lons)
    lat_min, lat_max = min(lats), max(lats)

    if lon_max != lon_min:
        marker_x = pad + (lon - lon_min) / (lon_max - lon_min) * plot_w
    else:
        marker_x = width / 2

    if lat_max != lat_min:
        marker_y = pad + (lat_max - lat) / (lat_max - lat_min) * plot_h
    else:
        marker_y = height / 2

    svg.append(
        f'<circle cx="{marker_x:.2f}" cy="{marker_y:.2f}" r="7" '
        'fill="#dc2626" stroke="white" stroke-width="3"/>'
    )

    svg.append(
        f'<text x="{pad}" y="24" font-size="16" '
        'font-family="Arial, sans-serif" font-weight="600" '
        'fill="#334155">Elevation contour · '
        f'{zmin:.0f}–{zmax:.0f} m</text>'
    )

    svg.append(
        f'<text x="{pad}" y="{height-12}" font-size="12" '
        'font-family="Arial, sans-serif" fill="#64748b">'
        'Low elevation</text>'
    )
    svg.append(
        f'<text x="{width-pad-95}" y="{height-12}" font-size="12" '
        'font-family="Arial, sans-serif" fill="#64748b">'
        'High elevation</text>'
    )

    svg.append("</svg>")

    components.html(
        "".join(svg),
        height=height + 8,
        scrolling=False,
    )

    st.caption(
        f'Located at: {location["display_name"]} · '
        f'Approx. elevation range: {zmin:.0f}–{zmax:.0f} m'
    )


# ============================================================
# COMMON UI
# ============================================================

def open_project(project_name):
    st.session_state.selected_project = project_name
    st.session_state.dashboard_view = "overview"
    st.switch_page(DASHBOARD_PAGE)


def module_card(icon, title, description, key, caption=""):
    with st.container(border=True):
        st.markdown(f"### {icon} {title}")
        st.write(description)

        if caption:
            st.caption(caption)

        if st.button(
            f"Open {title} →",
            key=f"module_{key}",
            use_container_width=True,
        ):
            st.session_state.dashboard_view = key
            st.rerun()

# ============================================================
# RISK REPORT CENTER
# ============================================================

LOCAL_LANGUAGE_MAP = {
    "Kenya": {
        "name": "Swahili",
        "code": "Swahili",
    },
    "Tanzania": {
        "name": "Swahili",
        "code": "Swahili",
    },
    "Uganda": {
        "name": "Swahili",
        "code": "Swahili",
    },
    "Brazil": {
        "name": "Português",
        "code": "Portuguese",
    },
    "Portugal": {
        "name": "Português",
        "code": "Portuguese",
    },
    "France": {
        "name": "Français",
        "code": "French",
    },
    "Germany": {
        "name": "Deutsch",
        "code": "German",
    },
    "Spain": {
        "name": "Español",
        "code": "Spanish",
    },
    "Mexico": {
        "name": "Español",
        "code": "Spanish",
    },
    "Italy": {
        "name": "Italiano",
        "code": "Italian",
    },
    "Japan": {
        "name": "日本語",
        "code": "Japanese",
    },
    "South Korea": {
        "name": "한국어",
        "code": "Korean",
    },
    "China": {
        "name": "中文",
        "code": "Chinese",
    },
    "Taiwan": {
        "name": "中文",
        "code": "Chinese",
    },
    "Malaysia": {
        "name": "Bahasa Melayu",
        "code": "Malay",
    },
    "Indonesia": {
        "name": "Bahasa Indonesia",
        "code": "Indonesian",
    },
    "India": {
        "name": "Hindi",
        "code": "Hindi",
    },
}


def get_local_language(country):
    """Return the recommended local language for a project country."""

    country = str(country or "").strip()

    data = LOCAL_LANGUAGE_MAP.get(country)

    if data:
        return data["name"]

    return "Local Language"


def risk_report_language_options(country):
    """Build recommended report language choices."""

    local_language = get_local_language(country)

    options = [
        "中文",
        "English",
    ]

    if local_language not in options:
        options.append(local_language)

    options.extend([
        "Español",
        "Português",
        "Français",
        "Deutsch",
        "日本語",
        "한국어",
    ])

    # Remove duplicates while preserving order.
    return list(dict.fromkeys(options))


def get_report_risk_level(current):
    """Normalize current risk level."""

    level = str(
        current.get("level", "LOW")
    ).upper()

    if level not in ["LOW", "MEDIUM", "HIGH"]:
        level = "LOW"

    return level


def get_report_risk_focus(current):
    """Generate a concise practical risk focus."""

    reasons = current.get("reasons", [])

    if not reasons:
        return "Continue routine site monitoring and follow standard safety procedures."

    cleaned = []

    for reason in reasons:
        text = str(reason).strip()

        if text and text not in cleaned:
            cleaned.append(text)

    return " ".join(cleaned[:3])


def build_risk_report_prompt(
    project,
    current,
    weather,
    audience,
    report_type,
    language,
):
    """
    Build the AI prompt for the Risk Report Center.

    The AI does not recalculate risk.
    It explains the risk already determined by RiskPilot.
    """

    baseline = project.get(
        "baseline_risk",
        {},
    )

    recent_logs = project.get(
        "daily_logs",
        []
    )[-5:]

    logs_for_ai = []

    for log in recent_logs:

        analysis = log.get(
            "ai_analysis",
            {}
        )

        logs_for_ai.append({
            "date": log.get(
                "date",
                ""
            ),
            "title": log.get(
                "title",
                ""
            ),
            "description": log.get(
                "description",
                ""
            ),
            "risk": analysis.get(
                "level",
                log.get(
                    "severity",
                    "LOW"
                )
            ),
            "score": analysis.get(
                "score",
                0
            ),
        })

    weather_current = {}

    if weather:
        weather_current = weather.get(
            "current",
            {}
        )

    payload = {
        "project": {
            "name": project.get(
                "name",
                ""
            ),
            "country": project.get(
                "country",
                ""
            ),
            "city": project.get(
                "city",
                ""
            ),
            "type": project.get(
                "type",
                ""
            ),
            "scale": project.get(
                "project_scale",
                ""
            ),
            "workers": project.get(
                "workers",
                0
            ),
        },

        "current_risk": {
            "level": current.get(
                "level",
                "LOW"
            ),
            "score": current.get(
                "score",
                0
            ),
            "baseline_component": current.get(
                "baseline_component",
                0
            ),
            "weather_signal": current.get(
                "weather_signal",
                0
            ),
            "log_signal": current.get(
                "log_signal",
                0
            ),
            "reasons": current.get(
                "reasons",
                []
            ),
        },

        "baseline": {
            "level": baseline.get(
                "level",
                "LOW"
            ),
            "score": baseline.get(
                "score",
                0
            ),
            "terrain": baseline.get(
                "terrain",
                "Unknown"
            ),
            "drainage": baseline.get(
                "drainage",
                "Unknown"
            ),
            "rainfall": baseline.get(
                "rainfall",
                "Unknown"
            ),
            "risks": baseline.get(
                "risks",
                {}
            ),
        },

        "weather": weather_current,

        "recent_logs": logs_for_ai,

        "audience": audience,
        "report_type": report_type,
        "language": language,
    }

    # --------------------------------------------------------
    # Audience-specific instructions
    # --------------------------------------------------------

    if audience == "Worker":

        audience_instruction = """
The report is for construction workers.

Be extremely concise and practical.

The FIRST LINE must clearly state:

HIGH RISK
or
MEDIUM RISK
or
LOW RISK

Immediately after that, state what workers should pay attention to.

Do not discuss technical risk scoring.
Do not write long explanations.
Use short sentences and direct instructions.

The worker should understand the message in a few seconds.
"""

    elif audience == "Manager":

        audience_instruction = """
The report is for a construction project manager.

Explain the current project risk honestly and practically.

Focus on:
1. What is happening.
2. Why the current risk exists.
3. Which factors are contributing.
4. What should be addressed first.
5. What should be monitored next.

Do not exaggerate risks.
Do not hide active problems.
Do not invent information.
"""

    else:

        audience_instruction = """
The report is for the project client.

Write in a sincere, professional and transparent tone.

Clearly explain:
1. The current project risk.
2. What is causing the risk.
3. What the project team is doing about it.
4. What the client should understand about the current situation.

Do not pretend everything is perfect.

The report should end by communicating that:
- the project team will address the identified issues as quickly as possible;
- project progress will continue to be communicated truthfully;
- RiskPilot will continue monitoring the project.

Do not promise that there will be no delays or problems.
"""

    # --------------------------------------------------------
    # Report type
    # --------------------------------------------------------

    if report_type == "Today's Risk Alert":

        report_instruction = """
Generate a short daily risk alert.

Focus only on the most important risks that matter TODAY.

Avoid unnecessary historical information.
"""

    else:

        report_instruction = """
Generate a structured project risk report.

Include the project's current situation, major contributing factors,
recommended actions and the expected focus for the next stage.
"""

    prompt = f"""
You are RiskPilot, an AI construction risk intelligence assistant.

Your job is to generate a risk communication report.

IMPORTANT:

You MUST NOT calculate a new risk score.

You MUST NOT change the current risk level.

The current risk level and score supplied below were already calculated
by RiskPilot's risk engine.

Your job is to explain and communicate that existing assessment.

{audience_instruction}

{report_instruction}

The report MUST be written in:
{language}

Only use information contained in the supplied project data.

Do not invent:
- incidents
- weather conditions
- injuries
- delays
- equipment failures
- financial losses
- project outcomes

If the data does not support a statement, do not make that statement.

Project data:

{json.dumps(
    payload,
    ensure_ascii=False,
    indent=2
)}

Return JSON only.

Use exactly this structure:

{{
    "title": "Report title",
    "risk_level": "HIGH/MEDIUM/LOW",
    "opening": "Opening statement",
    "risk_summary": "Main explanation of current risk",
    "key_points": [
        "Key point 1",
        "Key point 2",
        "Key point 3"
    ],
    "actions": [
        "Recommended action 1",
        "Recommended action 2"
    ],
    "closing": "Closing statement"
}}

For Worker reports:
- Keep every field extremely concise.
- The opening MUST start with HIGH RISK, MEDIUM RISK or LOW RISK.
- The opening must immediately tell workers what to watch for.

For Manager reports:
- Be analytical and operational.

For Client reports:
- Be transparent and sincere.
- Explain the situation without alarming language.
- End with a reassuring but truthful statement about resolving issues
  and reporting project progress honestly.
"""

    return prompt


def ai_generate_risk_report(
    project,
    current,
    weather,
    audience,
    report_type,
    language,
):
    """Generate a RiskPilot AI risk report."""

    prompt = build_risk_report_prompt(
        project=project,
        current=current,
        weather=weather,
        audience=audience,
        report_type=report_type,
        language=language,
    )

    try:

        from agents.risk_agent import RiskAgent

        result = RiskAgent().analyze(prompt)

        if not isinstance(result, dict):
            raise ValueError(
                "AI returned an invalid response."
            )

        return {
            "success": True,
            "title": str(
                result.get(
                    "title",
                    "RiskPilot Risk Report"
                )
            ).strip(),

            "risk_level": get_report_risk_level(
                current
            ),

            "opening": str(
                result.get(
                    "opening",
                    ""
                )
            ).strip(),

            "risk_summary": str(
                result.get(
                    "risk_summary",
                    ""
                )
            ).strip(),

            "key_points": (
                result.get(
                    "key_points",
                    []
                )
                if isinstance(
                    result.get(
                        "key_points",
                        []
                    ),
                    list
                )
                else []
            ),

            "actions": (
                result.get(
                    "actions",
                    []
                )
                if isinstance(
                    result.get(
                        "actions",
                        []
                    ),
                    list
                )
                else []
            ),

            "closing": str(
                result.get(
                    "closing",
                    ""
                )
            ).strip(),

            "audience": audience,
            "report_type": report_type,
            "language": language,
        }

    except Exception as exc:

        return {
            "success": False,
            "error": str(exc),
            "title": "RiskPilot Risk Report",
            "risk_level": get_report_risk_level(
                current
            ),
            "opening": "",
            "risk_summary": "",
            "key_points": [],
            "actions": [],
            "closing": "",
            "audience": audience,
            "report_type": report_type,
            "language": language,
        }


def risk_report_to_text(report):
    """Convert report JSON into editable plain text."""

    sections = []

    title = report.get(
        "title",
        "RiskPilot Risk Report"
    )

    sections.append(title)

    sections.append("")

    opening = report.get(
        "opening",
        ""
    )

    if opening:
        sections.append(
            opening
        )
        sections.append("")

    risk_summary = report.get(
        "risk_summary",
        ""
    )

    if risk_summary:

        sections.append(
            "Risk Summary"
        )

        sections.append(
            risk_summary
        )

        sections.append("")

    key_points = report.get(
        "key_points",
        []
    )

    if key_points:

        sections.append(
            "Key Risk Factors"
        )

        for point in key_points:

            text = str(
                point
            ).strip()

            if text:
                sections.append(
                    f"• {text}"
                )

        sections.append("")

    actions = report.get(
        "actions",
        []
    )

    if actions:

        sections.append(
            "Recommended Actions"
        )

        for action in actions:

            text = str(
                action
            ).strip()

            if text:
                sections.append(
                    f"• {text}"
                )

        sections.append("")

    closing = report.get(
        "closing",
        ""
    )

    if closing:

        sections.append(
            closing
        )

    return "\n".join(
        sections
    ).strip()


def export_report_to_word(
    report_text,
    project,
    current,
    audience,
    report_type,
    language,
):
    """Create an editable .docx risk report."""

    document = Document()

    # --------------------------------------------------------
    # Title
    # --------------------------------------------------------

    title = document.add_paragraph()

    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    run = title.add_run(
        "RiskPilot Risk Report"
    )

    run.bold = True
    run.font.size = Pt(20)

    # --------------------------------------------------------
    # Metadata
    # --------------------------------------------------------

    metadata = document.add_paragraph()

    metadata.add_run(
        f"Project: "
    ).bold = True

    metadata.add_run(
        str(
            project.get(
                "name",
                ""
            )
        )
    )

    metadata.add_run(
        "\nAudience: "
    ).bold = True

    metadata.add_run(
        str(audience)
    )

    metadata.add_run(
        "\nReport Type: "
    ).bold = True

    metadata.add_run(
        str(report_type)
    )

    metadata.add_run(
        "\nLanguage: "
    ).bold = True

    metadata.add_run(
        str(language)
    )

    metadata.add_run(
        "\nCurrent Risk: "
    ).bold = True

    metadata.add_run(
        f'{risk_icon(current.get("level", "LOW"))} '
        f'{current.get("level", "LOW")} · '
        f'{current.get("score", 0)}/100'
    )

    metadata.add_run(
        f'\nGenerated: '
    ).bold = True

    metadata.add_run(
        datetime.now().strftime(
            "%Y-%m-%d %H:%M"
        )
    )

    document.add_paragraph()

    # --------------------------------------------------------
    # Editable report content
    # --------------------------------------------------------

    for line in str(
        report_text
    ).splitlines():

        stripped = line.strip()

        if not stripped:
            document.add_paragraph()
            continue

        if stripped.startswith("• "):

            paragraph = document.add_paragraph(
                style="List Bullet"
            )

            paragraph.add_run(
                stripped[2:]
            )

        elif stripped in [
            "Risk Summary",
            "Key Risk Factors",
            "Recommended Actions",
        ]:

            heading = document.add_paragraph()

            run = heading.add_run(
                stripped
            )

            run.bold = True
            run.font.size = Pt(14)

        else:

            paragraph = document.add_paragraph()

            paragraph.add_run(
                stripped
            )

    output = BytesIO()

    document.save(
        output
    )

    output.seek(0)

    return output.getvalue()


def render_risk_report_center(
    project,
    current,
    weather,
):
    """
    Risk Report Center UI.

    Replaces the old Risk Logic card.
    """

    st.markdown("---")

    st.subheader(
        "📨 Risk Report Center"
    )

    st.caption(
        "Generate, edit and export risk communication for workers, "
        "project managers or clients."
    )

    # ========================================================
    # REPORT CONTROLS
    # ========================================================

    c1, c2 = st.columns(2)

    with c1:

        audience = st.selectbox(
            "👤 Who is this report for?",
            [
                "Worker",
                "Manager",
                "Client",
            ],
            key="risk_report_audience",
        )

    with c2:

        report_type = st.selectbox(
            "📋 Report Type",
            [
                "Today's Risk Alert",
                "Risk Report",
            ],
            key="risk_report_type",
        )

    # --------------------------------------------------------
    # Language
    # --------------------------------------------------------

    country = project.get(
        "country",
        ""
    )

    language_options = risk_report_language_options(
        country
    )

    recommended_language = get_local_language(
        country
    )

    if recommended_language in language_options:

        default_language_index = (
            language_options.index(
                recommended_language
            )
        )

    else:

        default_language_index = 0

    language = st.selectbox(
        "🌍 Report Language",
        language_options,
        index=default_language_index,
        key="risk_report_language",
        help=(
            "Chinese, English and the project's local language "
            "are recommended. You may also choose another language."
        ),
    )

    st.caption(
        f"Recommended languages for this project: "
        f"中文 · English · {recommended_language}"
    )

    # ========================================================
    # GENERATE
    # ========================================================

    if st.button(
        "🤖 Generate Risk Report",
        type="primary",
        use_container_width=True,
    ):

        with st.spinner(
            "RiskPilot AI is preparing the report..."
        ):

            report = ai_generate_risk_report(
                project=project,
                current=current,
                weather=weather,
                audience=audience,
                report_type=report_type,
                language=language,
            )

        st.session_state[
            "risk_report_result"
        ] = report

        st.session_state[
            "risk_report_editor"
        ] = risk_report_to_text(
            report
        )

    # ========================================================
    # REPORT EDITOR
    # ========================================================

    report = st.session_state.get(
        "risk_report_result"
    )

    if report:

        if not report.get(
            "success",
            False,
        ):

            st.error(
                "🤖 Risk report generation failed."
            )

            st.code(
                report.get(
                    "error",
                    "Unknown error"
                ),
                language="text",
            )

            return

        st.markdown("---")

        st.markdown(
            "### ✏️ Edit Report"
        )

        st.caption(
            "AI-generated content can be edited before export."
        )

        edited_report = st.text_area(
            "Report Content",
            value=st.session_state.get(
                "risk_report_editor",
                risk_report_to_text(
                    report
                ),
            ),
            height=500,
            key="risk_report_editor_box",
            label_visibility="collapsed",
        )

        st.session_state[
            "risk_report_editor"
        ] = edited_report

        # ====================================================
        # EXPORT
        # ====================================================

        st.markdown("---")

        st.markdown(
            "### 📄 Export"
        )

        word_bytes = export_report_to_word(
            report_text=edited_report,
            project=project,
            current=current,
            audience=audience,
            report_type=report_type,
            language=language,
        )

        safe_project_name = (
            str(
                project.get(
                    "name",
                    "RiskPilot_Project"
                )
            )
            .replace(
                "/",
                "-"
            )
            .replace(
                "\\",
                "-"
            )
        )

        filename = (
            f"RiskPilot_{safe_project_name}_"
            f"{report_type.replace(' ', '_')}.docx"
        )

        st.download_button(
            "📥 Export as Word Document",
            data=word_bytes,
            file_name=filename,
            mime=(
                "application/vnd.openxmlformats-"
                "officedocument.wordprocessingml.document"
            ),
            use_container_width=True,
        )

# ============================================================
# APP PAGE
# ============================================================

def app_page():
    """Global portfolio homepage. Only active projects live here."""

    projects = active_projects()

    changed = False

    for project in st.session_state.projects.values():
        if ensure_project_flags(project):
            changed = True

    if changed:
        persist()

    # ========================================================
    # PAGE HEADER
    # ========================================================

    st.title("🌍 RiskPilot")
    st.caption("Global Construction Risk Intelligence")

    if st.button(
        "➕ New Project",
        type="primary",
        use_container_width=True,
    ):
        st.switch_page(NEW_PROJECT_PAGE)

    # ========================================================
    # PORTFOLIO METRICS
    # ========================================================

    countries_count = len({
        p.get("country", "Unknown")
        for p in projects.values()
    })

    projects_at_risk = sum(
        str(p.get("risk", "LOW")).upper()
        in ["MEDIUM", "HIGH"]
        for p in projects.values()
    )

    total_workers = sum(
        int(p.get("workers", 0) or 0)
        for p in projects.values()
    )

    c1, c2, c3, c4 = st.columns(4)

    c1.metric(
        "🌍 Countries",
        countries_count,
    )

    c2.metric(
        "🏗️ Active Projects",
        len(projects),
    )

    c3.metric(
        "⚠️ Projects to Monitor",
        projects_at_risk,
    )

    c4.metric(
        "👷 Workers",
        f"{total_workers:,}",
    )

    # ========================================================
    # GLOBAL PROJECT MAP
    # ========================================================
        # ========================================================
    # GLOBAL PROJECT MAP
    # One marker per location.
    # Marker color = highest risk at that location.
    # Hover = all projects at that location.
    # ========================================================

    st.markdown("---")
    st.header("🗺️ Global Project Map")
    st.caption(
        "Each location shows only its highest project risk. "
        "Hover over a marker to see all projects at that location."
    )

    # --------------------------------------------------------
    # Risk ranking
    # --------------------------------------------------------

    risk_priority = {
        "LOW": 1,
        "MEDIUM": 2,
        "HIGH": 3,
    }

    risk_colors = {
        "HIGH": [220, 50, 47, 235],
        "MEDIUM": [245, 158, 11, 235],
        "LOW": [34, 197, 94, 235],
    }

    risk_radii = {
        "HIGH": 26000,
        "MEDIUM": 22000,
        "LOW": 18000,
    }

    # --------------------------------------------------------
    # First collect all projects by city + country
    # --------------------------------------------------------

    location_groups = {}

    for project_name, project in projects.items():

        location = geocode_location(
            project.get("address", ""),
            project.get("city", ""),
            project.get("country", ""),
        )

        if not location:
            continue

        # Calculate live risk
        live_weather = get_weather(
            location["latitude"],
            location["longitude"],
        )

        live_current = compute_current_risk(
            project,
            live_weather,
        )

        live_risk = str(
            live_current.get("level", "LOW")
        ).upper()

        # Keep project risk synchronized
        if project.get("risk") != live_risk.title():

            project["risk"] = live_risk.title()
            project["current_risk_score"] = (
                live_current.get("score", 0)
            )
            project["current_risk_updated_at"] = (
                live_current.get("updated_at", "")
            )

        city = str(
            project.get("city", "")
        ).strip()

        country = str(
            project.get("country", "")
        ).strip()

        # Same city + same country = same map location
        location_key = (
            city.lower(),
            country.lower(),
        )

        if location_key not in location_groups:

            location_groups[location_key] = {
                "city": city,
                "country": country,
                "latitude": float(
                    location["latitude"]
                ),
                "longitude": float(
                    location["longitude"]
                ),
                "projects": [],
            }

        location_groups[location_key]["projects"].append({
            "name": project_name,
            "risk": live_risk,
            "score": live_current.get(
                "score",
                project.get(
                    "baseline_score",
                    0,
                ),
            ),
            "workers": int(
                project.get(
                    "workers",
                    0,
                ) or 0
            ),
            "logs": len(
                project.get(
                    "daily_logs",
                    [],
                )
            ),
        })

    # --------------------------------------------------------
    # Build ONE marker per location
    # --------------------------------------------------------

    map_rows = []

    for location_data in location_groups.values():

        location_projects = location_data["projects"]

        if not location_projects:
            continue

        # Highest risk determines marker
        highest_project = max(
            location_projects,
            key=lambda item: risk_priority.get(
                item["risk"],
                1,
            ),
        )

        highest_risk = highest_project["risk"]

        # Sort projects so HIGH appears first,
        # then MEDIUM, then LOW.
        sorted_projects = sorted(
            location_projects,
            key=lambda item: (
                -risk_priority.get(
                    item["risk"],
                    1,
                ),
                item["name"].lower(),
            ),
        )

        # ----------------------------------------------------
        # Build hover content
        # ----------------------------------------------------

        project_lines = []

        for item in sorted_projects:

            project_lines.append(
                f'<div style="margin-bottom:4px;">'
                f'<b>{item["name"]}</b>'
                f'<br/>'
                f'Risk: '
                f'<span style="font-weight:600;">'
                f'{item["risk"]}'
                f'</span>'
                f'</div>'
            )

        project_summary = "".join(
            project_lines
        )

        map_rows.append({
            "city": location_data["city"],
            "country": location_data["country"],
            "latitude": location_data["latitude"],
            "longitude": location_data["longitude"],
            "risk": highest_risk,
            "project_count": len(location_projects),
            "project_summary": project_summary,
            "radius": risk_radii.get(
                highest_risk,
                18000,
            ),
            "color": risk_colors.get(
                highest_risk,
                [100, 116, 139, 220],
            ),
        })

    # --------------------------------------------------------
    # Draw map
    # --------------------------------------------------------

    if map_rows:

        map_df = pd.DataFrame(
            map_rows
        )

        scatter = pdk.Layer(
            "ScatterplotLayer",
            data=map_df,
            get_position=[
                "longitude",
                "latitude",
            ],
            get_radius="radius",
            radius_min_pixels=8,
            radius_max_pixels=30,
            get_fill_color="color",
            get_line_color=[
                255,
                255,
                255,
                255,
            ],
            line_width_min_pixels=2,
            opacity=0.90,
            stroked=True,
            filled=True,
            pickable=True,
            auto_highlight=True,
        )

        labels = pdk.Layer(
            "TextLayer",
            data=map_df,
            get_position=[
                "longitude",
                "latitude",
            ],
            get_text="city",
            get_size=13,
            get_color=[
                30,
                30,
                30,
                255,
            ],
            get_text_anchor="middle",
            get_alignment_baseline="bottom",
            get_pixel_offset=[
                0,
                -18,
            ],
            pickable=False,
        )

        deck = pdk.Deck(
            layers=[
                scatter,
                labels,
            ],
            initial_view_state=pdk.ViewState(
                latitude=20,
                longitude=0,
                zoom=1.1,
            ),
            tooltip={
                "html": (
                    "<div style='"
                    "font-family:Arial,sans-serif;"
                    "padding:4px;"
                    "min-width:240px;"
                    "'>"
                    
                    "<div style='"
                    "font-size:17px;"
                    "font-weight:700;"
                    "margin-bottom:3px;"
                    "'>"
                    "{city}, {country}"
                    "</div>"

                    "<div style='"
                    "font-size:14px;"
                    "margin-bottom:8px;"
                    "'>"
                    "<b>Highest Risk:</b> "
                    "{risk}"
                    "</div>"

                    "<div style='"
                    "font-size:14px;"
                    "font-weight:600;"
                    "margin-bottom:6px;"
                    "'>"
                    "{project_count} Project(s)"
                    "</div>"

                    "{project_summary}"

                    "</div>"
                ),
                "style": {
                    "backgroundColor": "white",
                    "color": "#111827",
                    "fontSize": "13px",
                },
            },
        )

        st.pydeck_chart(
            deck,
            use_container_width=True,
        )

        l1, l2, l3 = st.columns(3)

        l1.markdown(
            "🔴 **HIGH RISK**"
        )

        l2.markdown(
            "🟠 **MEDIUM RISK**"
        )

        l3.markdown(
            "🟢 **LOW RISK**"
        )

    else:

        st.info(
            "No active project location could currently be located."
        )


    # ========================================================
    # PORTFOLIO
    # ========================================================
    st.markdown("---")
    st.header("🏗️ Active Projects")
    st.caption(
        "📌 Pinned projects stay at the top. ⭐ Starred projects remain "
        "highlighted within their continent."
    )

    pinned = [
        item for item in projects.items()
        if bool(item[1].get("pinned", False))
    ]
    pinned.sort(key=project_sort_key)

    if pinned:
        st.subheader("📌 Pinned Projects")
        for i in range(0, len(pinned), 2):
            cols = st.columns(min(2, len(pinned[i:i+2])))
            for col, item in zip(cols, pinned[i:i+2]):
                with col:
                    render_project_card(item[0], item[1], compact=True)

    grouped = {continent: [] for continent in CONTINENT_ORDER}
    for item in projects.items():
        if bool(item[1].get("pinned", False)):
            continue
        grouped.setdefault(
            get_continent(item[1].get("country", "")), []
        ).append(item)

    for continent in CONTINENT_ORDER:
        items = grouped.get(continent, [])
        if not items:
            continue

        items.sort(key=project_sort_key)
        st.subheader(
            f'{CONTINENT_ICONS.get(continent, "🗺️")} {continent}'
        )

        for i in range(0, len(items), 2):
            row = items[i:i+2]
            cols = st.columns(len(row))
            for col, item in zip(cols, row):
                with col:
                    render_project_card(item[0], item[1])

    if not projects:
        st.info("No active projects. Create your first project above.")
# ============================================================
# HISTORY PROJECTS PAGE
# ============================================================

def history_page():
    projects = historical_projects()

    st.title("🗃️ History Projects")
    st.caption(
        "Completed projects remain available for audit, daily logs, "
        "risk history, baseline analysis and lessons learned."
    )

    if not projects:
        st.info("No completed projects yet.")
        return

    grouped = {continent: [] for continent in CONTINENT_ORDER}
    for item in projects.items():
        grouped.setdefault(
            get_continent(item[1].get("country", "")), []
        ).append(item)

    st.metric("Completed Projects", len(projects))
    st.markdown("---")

    for continent in CONTINENT_ORDER:
        items = grouped.get(continent, [])
        if not items:
            continue

        items.sort(key=lambda x: (
            str(x[1].get("ended_at", "")),
            x[0].lower()
        ), reverse=True)

        st.subheader(
            f'{CONTINENT_ICONS.get(continent, "🗺️")} {continent}'
        )

        for i in range(0, len(items), 2):
            row = items[i:i+2]
            cols = st.columns(len(row))
            for col, item in zip(cols, row):
                with col:
                    render_project_card(
                        item[0], item[1], historical=True
                    )


# ============================================================
# NEW PROJECT PAGE
# ============================================================

def new_project_page():

    projects = st.session_state.projects

    st.title("➕ New Project")

    st.caption(
        "Enter the project information. "
        "RiskPilot automatically builds the environmental "
        "baseline using geographic and environmental data."
    )

    with st.container(border=True):

        st.subheader("📋 Project Information")

        c1, c2 = st.columns(2)

        with c1:

            country = st.selectbox(
                "🌍 Country",
                COUNTRIES,
                index=None,
                placeholder="Search or select a country...",
            )

            city = st.text_input(
                "📍 City",
                placeholder="e.g. Bucharest",
            )

            address = st.text_input(
                "📌 Project Address",
                placeholder=(
                    "Street + district + city + country"
                ),
                help=(
                    "RiskPilot uses this address to locate the "
                    "project and automatically assess its environment."
                ),
            )

            project_type = st.selectbox(
                "🏗️ Project Type",
                [
                    "Residential",
                    "Infrastructure",
                    "Commercial",
                    "Hospital",
                    "School",
                    "Industrial",
                    "Transportation",
                    "Energy",
                    "Other",
                ],
            )

            project_scale = st.selectbox(
                "📐 Project Scale",
                [
                    "Small",
                    "Medium",
                    "Large",
                    "Mega Project",
                ],
            )

        with c2:

            project_name = st.text_input(
                "📋 Project Name",
                placeholder=(
                    "e.g. Bucharest Residential Development"
                ),
            )

            workers = st.number_input(
                "👷 Number of Workers",
                min_value=0,
                max_value=100000,
                value=100,
                step=10,
            )

            start_date = st.date_input(
                "📅 Planned Start Date",
                value=date.today(),
            )

            end_date = st.date_input(
                "📅 Planned End Date",
                value=date.today(),
            )

    # --------------------------------------------------------
    # AI ENVIRONMENTAL BASELINE
    # --------------------------------------------------------

    st.markdown("---")

    with st.container(border=True):

        st.subheader(
            "🤖 AI Environmental Baseline"
        )

        st.write(
            "You do not need to manually select terrain, "
            "weather conditions or natural hazards."
        )

        st.caption(
            "RiskPilot automatically analyzes the project's "
            "location, terrain, weather and environmental exposure."
        )

        st.markdown(
            """
**RiskPilot automatically evaluates:**

- ⛰️ Terrain
- 💧 Drainage exposure
- 🌧️ Heavy Rainfall
- 🌊 Flooding
- ⛰️ Landslide
- 🌎 Earthquake
- 🌡️ Extreme Heat
- 💨 Strong Wind
- ☀️ Drought
- 🔥 Wildfire

**AI considers the actual project location, project type,
project scale and available environmental evidence.**

The results become the project's **Baseline Risk Profile**.
"""
        )

    st.markdown("---")

    if st.button(
        "🚀 Create Project & Run AI Baseline Assessment",
        type="primary",
        use_container_width=True,
    ):

        errors = []

        if not country:
            errors.append(
                "Please select a country."
            )

        if not city.strip():
            errors.append(
                "Please enter a city."
            )

        if not project_name.strip():
            errors.append(
                "Please enter a project name."
            )

        if project_name.strip() in projects:
            errors.append(
                "A project with this name already exists."
            )

        if end_date < start_date:
            errors.append(
                "Planned End Date cannot be earlier than Start Date."
            )

        if errors:

            for error in errors:
                st.error(error)

            return

        # ----------------------------------------------------
        # AI BASELINE ASSESSMENT
        # ----------------------------------------------------

        with st.spinner(
            "🤖 RiskPilot is analyzing the project environment..."
        ):

            baseline = ai_baseline_assessment(
                country=country,
                city=city,
                address=address.strip(),
                project_type=project_type,
                project_scale=project_scale,
                workers=int(workers),
                start_date=start_date,
                end_date=end_date,
            )

        if not baseline.get("success"):

            st.error(
                baseline.get(
                    "error",
                    "AI baseline assessment failed.",
                )
            )

            return

        name = project_name.strip()

        # ----------------------------------------------------
        # SAVE PROJECT
        # ----------------------------------------------------

        projects[name] = {

            "country": country,

            "city": city.strip(),

            "address": (
                address.strip()
                or f"{city.strip()}, {country}"
            ),

            "type": project_type,

            "workers": int(workers),

            "project_scale": project_scale,

            "start_date": str(start_date),

            "end_date": str(end_date),

            # -----------------------------------------------
            # AI BASELINE
            # -----------------------------------------------

            "baseline_score": baseline["score"],

            "baseline_risk": baseline,

            "risk": baseline["level"].title(),

            # -----------------------------------------------
            # DAILY HISTORY
            # -----------------------------------------------

            "daily_logs": [],

            # -----------------------------------------------
            # PROJECT ORGANIZATION
            # -----------------------------------------------

            "starred": False,

            "pinned": False,

            "archived": False,

            "ended_at": None,
        }

        persist()

        st.session_state.selected_project = name

        st.session_state.dashboard_view = "overview"

        st.success(
            f"✅ {name} created successfully."
        )

        st.info(
            f'🤖 AI Baseline Risk: '
            f'{risk_icon(baseline["level"])} '
            f'{baseline["level"]} · '
            f'{baseline["score"]}/100'
        )

        st.switch_page(
            DASHBOARD_PAGE
        )

    if st.button(
        "← Back to App",
        use_container_width=True,
    ):
        st.switch_page(
            APP_PAGE
        )


# ============================================================
# PROJECT DASHBOARD
# ============================================================

def project_dashboard_page():
    projects = st.session_state.projects

    if not projects:
        st.info("No projects have been created yet.")

        if st.button(
            "➕ Create New Project",
            type="primary",
        ):
            st.switch_page(NEW_PROJECT_PAGE)

        return

    selected = st.session_state.get(
        "selected_project"
    )

    if selected not in projects:
        selected = st.selectbox(
            "Select Project",
            list(projects.keys()),
        )
        st.session_state.selected_project = selected

    project = projects[selected]

    baseline = project.get(
        "baseline_risk",
        {}
    )

    location = geocode_location(
        project.get("address", ""),
        project.get("city", ""),
        project.get("country", ""),
    )

    weather = (
        get_weather(
            location["latitude"],
            location["longitude"],
        )
        if location
        else None
    )

    log_dates = [
        log.get("date")
        for log in project.get("daily_logs", [])
        if log.get("date")
    ]

    weather_range_df = (
        weather_range_dataframe(
            location["latitude"],
            location["longitude"],
            log_dates,
        )
        if location
        else pd.DataFrame()
    )

    current = compute_current_risk(
        project,
        weather,
    )

    # Keep the portfolio's live risk state synced without rewriting the file
    # on every page render.
    new_risk = current["level"].title()
    if project.get("risk") != new_risk:
        project["risk"] = new_risk
        persist()

    view = st.session_state.get(
        "dashboard_view",
        "overview",
    )

    # ========================================================
    # MODULE VIEW: BASELINE
    # ========================================================

    if view == "baseline":
        if st.button("← Back to Project Dashboard"):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        st.title("🧱 Baseline Risk")
        st.caption(
            "The project's original environmental risk profile."
        )

        a, b, c = st.columns(3)

        a.metric(
            "Baseline Score",
            f'{project.get("baseline_score", 0)}/100',
        )

        b.metric(
            "Baseline Level",
            f'{risk_icon(baseline.get("level", "LOW"))} '
            f'{baseline.get("level", "LOW")}',
        )

        c.metric(
            "Project Scale",
            project.get("project_scale", "—"),
        )

        st.markdown("---")

        x, y = st.columns(2)

        with x:
            st.subheader("Environmental Conditions")
            st.write(
                f'⛰️ Terrain: **{baseline.get("terrain", "Unknown")}**'
            )
            st.write(
                f'💧 Drainage: **{baseline.get("drainage", "Unknown")}**'
            )
            st.write(
                f'🌧️ Rainfall: **{baseline.get("rainfall", "Unknown")}**'
            )
            st.write(
                f'🌎 Earthquake: **{baseline.get("earthquake", "Unknown")}**'
            )

        with y:
            st.subheader("Hazard Profile")

            for name, value in baseline.get(
                "risks",
                {}
            ).items():
                st.write(
                    f'**{name.replace("_", " ").title()}** · '
                    f'{risk_icon(value)} {value}'
                )

        st.markdown("---")
        st.subheader("Risk Chains")

        chains = baseline.get(
            "risk_chains",
            [],
        )

        if chains:
            for chain in chains:
                st.info(chain)
        else:
            st.success(
                "No major baseline risk chain identified."
            )

        st.subheader("Preventive Actions")

        for action in baseline.get(
            "actions",
            [],
        ):
            st.write(f"• {action}")

            return

    # ========================================================
    # MODULE VIEW: RISK REPORTS
    # ========================================================

    if view == "risk_reports":

        if st.button(
            "← Back to Project Dashboard",
            use_container_width=True,
        ):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        render_risk_report_center(
            project=project,
            current=current,
            weather=weather,
        )

        return

    # ========================================================
    # MODULE VIEW: CURRENT RISK
    # ========================================================

    if view == "current":

        if st.button(
            "← Back to Project Dashboard",
            use_container_width=True,
        ):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        st.title("⚠️ Current Risk")

        st.caption(
            "Baseline + recent weather + recent field logs."
        )

        # ----------------------------------------------------
        # CURRENT RISK METRICS
        # ----------------------------------------------------

        a, b, c, d = st.columns(4)

        a.metric(
            "Current Risk",
            f'{risk_icon(current["level"])} '
            f'{current["level"]}',
        )

        b.metric(
            "Score",
            f'{current["score"]}/100',
        )

        c.metric(
            "Weather Signal",
            f'+{current["weather_signal"]}',
        )

        d.metric(
            "Log Signal",
            f'+{current["log_signal"]}',
        )

        st.markdown("---")

        # ----------------------------------------------------
        # WHY CURRENT RISK LOOKS LIKE THIS
        # ----------------------------------------------------

        st.subheader(
            "🔎 Why the current risk looks like this"
        )

        for reason in current.get("reasons", []):
            st.write(
                f"• {reason}"
            )

        st.caption(
            f'Baseline component: '
            f'{current.get("baseline_component", 0)}/100 · '
            f'Updated {current.get("updated_at", "—")}'
        )

        # ----------------------------------------------------
        # AI EXPLANATION
        # ----------------------------------------------------

        st.markdown("---")

        st.subheader(
            "🤖 AI Risk Analysis"
        )

        st.caption(
            "RiskPilot AI explains the factors behind the current "
            "risk assessment using the project's baseline, weather "
            "signals and recent field observations."
        )

        if st.button(
            "🤖 Analyze Why This Is the Current Risk",
            type="primary",
            use_container_width=True,
            key="analyze_current_risk_ai",
        ):

            with st.spinner(
                "🤖 RiskPilot AI is analyzing the current risk..."
            ):

                ai_explanation = ai_explain_current_risk(
                    project=project,
                    current=current,
                    weather=weather,
                )

            st.session_state[
                "current_risk_ai_analysis"
            ] = ai_explanation

        # ----------------------------------------------------
        # DISPLAY SAVED AI ANALYSIS
        # ----------------------------------------------------

        ai_explanation = st.session_state.get(
            "current_risk_ai_analysis"
        )

        if ai_explanation is None:

            st.info(
                "Click **Analyze Why This Is the Current Risk** "
                "to let RiskPilot AI explain the current assessment."
            )

        elif not ai_explanation.get(
            "success",
            False,
        ):

            st.error(
                "🤖 AI Risk Analysis failed."
            )

            st.code(
                ai_explanation.get(
                    "error",
                    "Unknown error",
                ),
                language="text",
            )

        else:

            with st.container(border=True):

                st.markdown(
                    "### 🧠 AI Explanation"
                )

                summary = ai_explanation.get(
                    "summary",
                    "",
                )

                if summary:
                    st.write(summary)

                # ------------------------------------------------
                # KEY RISK FACTORS
                # ------------------------------------------------

                factors = ai_explanation.get(
                    "key_factors",
                    [],
                )

                if factors:

                    st.markdown(
                        "#### Key Risk Factors"
                    )

                    for factor in factors:

                        if not isinstance(
                            factor,
                            dict,
                        ):
                            continue

                        factor_name = factor.get(
                            "factor",
                            "Risk Factor",
                        )

                        impact = str(
                            factor.get(
                                "impact",
                                "LOW",
                            )
                        ).upper()

                        explanation = factor.get(
                            "explanation",
                            "",
                        )

                        st.write(
                            f'{risk_icon(impact)} '
                            f'**{factor_name}** · '
                            f'{impact}'
                        )

                        if explanation:

                            st.caption(
                                explanation
                            )

                # ------------------------------------------------
                # BASELINE IMPACT
                # ------------------------------------------------

                baseline_impact = ai_explanation.get(
                    "baseline_impact",
                    "",
                )

                if baseline_impact:

                    st.markdown(
                        "#### 🧱 Baseline Impact"
                    )

                    st.write(
                        baseline_impact
                    )

                # ------------------------------------------------
                # WEATHER IMPACT
                # ------------------------------------------------

                weather_impact = ai_explanation.get(
                    "weather_impact",
                    "",
                )

                if weather_impact:

                    st.markdown(
                        "#### 🌦️ Weather Impact"
                    )

                    st.write(
                        weather_impact
                    )

                # ------------------------------------------------
                # DAILY LOG IMPACT
                # ------------------------------------------------

                log_impact = ai_explanation.get(
                    "log_impact",
                    "",
                )

                if log_impact:

                    st.markdown(
                        "#### 📝 Daily Log Impact"
                    )

                    st.write(
                        log_impact
                    )

                # ------------------------------------------------
                # RECOMMENDATION
                # ------------------------------------------------

                recommendation = ai_explanation.get(
                    "recommendation",
                    "",
                )

                if recommendation:

                    st.markdown(
                        "#### 🎯 Recommended Focus"
                    )

                    st.info(
                        recommendation
                    )

        # ----------------------------------------------------
        # RISK STATUS
        # ----------------------------------------------------

        st.markdown("---")

        if current["level"] == "HIGH":

            st.error(
                "Immediate attention is recommended. "
                "Review the latest weather and field logs first."
            )

        elif current["level"] == "MEDIUM":

            st.warning(
                "Meaningful active signals are present. "
                "Review the latest daily log and forecast."
            )

        else:

            st.success(
                "No significant active signal is currently "
                "pushing the project above its baseline."
            )

        # ----------------------------------------------------
        # IMPORTANT:
        # STOP HERE. DO NOT RENDER THE MAIN DASHBOARD BELOW.
        # ----------------------------------------------------

        return
    # ========================================================
    # MODULE VIEW: WEATHER + TERRAIN
    # ========================================================

    if view == "weather":
        if st.button("← Back to Project Dashboard"):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        st.title("🌦️ Weather & Terrain")

        if not location or not weather:
            st.error(
                "Weather data could not be loaded. "
                "Check the project address/city."
            )
            return

        weather_df = weather_range_df

        current_weather = weather.get(
            "current",
            {}
        )

        weather_points, weather_level, _ = weather_signal(
            weather
        )

        a, b, c = st.columns(3)

        a.metric(
            "Temperature",
            f'{float(current_weather.get("temperature_2m", 0)):.1f} °C',
        )

        b.metric(
            "Precipitation",
            f'{float(current_weather.get("precipitation", 0)):.1f} mm',
        )

        c.metric(
            "Weather Signal",
            f'+{weather_points} · {weather_level}',
        )

        st.markdown("---")

        w1, w2 = st.columns(2)

        with w1:
            st.subheader("🌡️ Temperature Forecast")

            st.line_chart(
                weather_df.set_index("date")[
                    [
                        "Temperature Max (°C)",
                        "Temperature Min (°C)",
                    ]
                ],
                height=300,
            )

        with w2:
            st.subheader("🌧️ Precipitation Forecast")

            st.line_chart(
                weather_df.set_index("date")[
                    ["Precipitation (mm)"]
                ],
                height=300,
            )

        st.markdown("---")
        st.subheader("⛰️ Local Elevation / Contour")

        elevation = get_elevation_grid(
            location["latitude"],
            location["longitude"],
        )

        if elevation is None:
            st.warning(
                "Elevation data is temporarily unavailable."
            )
        else:
            render_contour_map(
                elevation,
                location,
            )

        return

    # ========================================================
    # MODULE VIEW: DAILY LOGS
    # ========================================================

    if view == "logs":
        if st.button("← Back to Project Dashboard"):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        st.title("📝 Daily Logs")
        st.caption(
            "Record what happened. RiskPilot's AI determines the risk level "
            "after the log is submitted."
        )

        logs = project.setdefault("daily_logs", [])

        editing_id = st.session_state.get("editing_log_id")

        if editing_id:
            editing = next(
                (x for x in logs if x.get("log_id") == editing_id),
                None,
            )
        else:
            editing = None

        with st.container(border=True):
            st.subheader(
                "✏️ Edit Daily Log" if editing else "➕ New Daily Log"
            )

            default_date = (
                pd.to_datetime(editing.get("date")).date()
                if editing and editing.get("date")
                else date.today()
            )

            work_date = st.date_input(
                "Work Date",
                value=default_date,
                key="log_work_date",
            )

            title = st.text_input(
                "Log Title",
                value=editing.get("title", "") if editing else "",
                placeholder="e.g. Heavy rain stopped excavation",
                key="log_title",
            )

            description = st.text_area(
                "What happened?",
                value=editing.get("description", "") if editing else "",
                placeholder=(
                    "Describe site conditions, incidents, equipment, "
                    "delays, quality issues, deliveries, etc."
                ),
                height=150,
                key="log_description",
            )

            st.info(
                "🤖 You do not need to choose LOW / MEDIUM / HIGH. "
                "The AI will assess the submitted observation."
            )

            c1, c2 = st.columns(2)

            with c1:
                save_label = (
                    "💾 Update & Re-analyze" if editing
                    else "💾 Submit Log & Analyze Risk"
                )
                save_clicked = st.button(
                    save_label,
                    type="primary",
                    use_container_width=True,
                )

            with c2:
                cancel_clicked = (
                    st.button(
                        "Cancel Edit",
                        use_container_width=True,
                    )
                    if editing
                    else False
                )

            if cancel_clicked:
                st.session_state.editing_log_id = None
                for key in [
                    "log_work_date", "log_title", "log_description"
                ]:
                    st.session_state.pop(key, None)
                st.rerun()

            if save_clicked:
                if not title.strip() and not description.strip():
                    st.error(
                        "Please enter at least a title or description."
                    )
                else:
                    with st.spinner("AI is analyzing the site risk..."):
                        analysis = ai_analyze_daily_log(
                            title.strip(),
                            description.strip(),
                        )

                    if editing:
                        target = editing
                        target.update({
                            "date": str(work_date),
                            "title": title.strip(),
                            "description": description.strip(),
                            "severity": analysis["level"],
                            "ai_analysis": analysis,
                            "updated_at": datetime.now().isoformat(
                                timespec="minutes"
                            ),
                        })
                        message = (
                            f'Log updated · AI risk: '
                            f'{risk_icon(analysis["level"])} '
                            f'{analysis["level"]}'
                        )
                    else:
                        target = {
                            "log_id": datetime.now().strftime(
                                "%Y%m%d%H%M%S%f"
                            ),
                            "date": str(work_date),
                            "title": title.strip(),
                            "description": description.strip(),
                            "severity": analysis["level"],
                            "ai_analysis": analysis,
                            "created_at": datetime.now().isoformat(
                                timespec="minutes"
                            ),
                        }
                        logs.append(target)
                        message = (
                            f'Log saved · AI risk: '
                            f'{risk_icon(analysis["level"])} '
                            f'{analysis["level"]}'
                        )

                    logs.sort(key=lambda x: str(x.get("date", "")))
                    st.session_state.editing_log_id = None

                    # Clear the form state after successful save.
                    for key in [
                        "log_work_date", "log_title", "log_description"
                    ]:
                        st.session_state.pop(key, None)

                    persist()
                    st.success(message)
                    st.rerun()

        st.markdown("---")

        if not logs:
            st.info("No daily logs recorded yet.")
        else:
            for log in reversed(logs):
                analysis = log.get("ai_analysis", {})
                level = normalize_ai_level(
                    analysis.get(
                        "level",
                        log.get("severity", "LOW"),
                    )
                )

                with st.container(border=True):
                    top1, top2 = st.columns([5, 1])

                    with top1:
                        st.markdown(
                            f'### {log.get("date", "")} · '
                            f'{risk_icon(level)} {level}'
                        )
                        st.write(
                            f'**{log.get("title", "Untitled")}**'
                        )
                        st.write(
                            log.get("description", "")
                        )

                    with top2:
                        if st.button(
                            "✏️ Edit",
                            key=f'edit_log_{log.get("log_id")}',
                            use_container_width=True,
                        ):
                            st.session_state.editing_log_id = log.get(
                                "log_id"
                            )
                            for key in [
                                "log_work_date",
                                "log_title",
                                "log_description",
                            ]:
                                st.session_state.pop(key, None)
                            st.rerun()

                    score = analysis.get("score")
                    if score is not None:
                        st.metric(
                            "AI Risk Score",
                            f"{int(score)}/100",
                        )

                    summary = analysis.get("summary", "")
                    if summary:
                        st.caption(f"AI assessment: {summary}")

                    risks = analysis.get("risks", [])
                    if risks:
                        for item in risks[:4]:
                            if isinstance(item, dict):
                                st.write(
                                    f'• **{item.get("title", "Risk")}** — '
                                    f'{item.get("reason", "")}'
                                )

        return

    # MODULE VIEW: DAILY RISK
    # ========================================================

    if view == "daily":
        if st.button("← Back to Project Dashboard"):
            st.session_state.dashboard_view = "overview"
            st.rerun()

        st.title("📅 Daily Risk")
        st.caption(
            "Risk changes day by day as weather and field observations change."
        )

        if not weather:
            st.warning(
                "Weather data is unavailable, so the daily timeline "
                "cannot currently be generated."
            )
            return

        weather_df = weather_range_df
        daily_df = build_daily_risk(
            project,
            weather_df,
        )

        if daily_df.empty:
            st.info("No daily risk data available.")
            return

        display_df = daily_df[
            [
                "date",
                "risk",
                "risk_score",
                "reasons",
            ]
        ].copy()

        display_df["status"] = display_df[
            "risk"
        ].map({
            "HIGH": "🔴",
            "MEDIUM": "🟠",
            "LOW": "🟢",
        })

        st.dataframe(
            display_df[
                [
                    "date",
                    "status",
                    "risk_score",
                    "reasons",
                ]
            ],
            use_container_width=True,
            hide_index=True,
        )

        st.markdown("---")
        st.subheader("Risk Score Trend")

        st.line_chart(
            daily_df.set_index("date")[
                ["risk_score"]
            ],
            height=300,
        )

        return

    # ========================================================
    # MAIN DASHBOARD
    # ========================================================

    st.title(
        f'🏗️ {selected}'
    )

    st.caption(
        f'📍 {project.get("city","")}, '
        f'{project.get("country","")} · '
        f'{project.get("type","Construction")}'
    )

    st.markdown("---")

    st.header("📊 Project Overview")

    a, b, c = st.columns(3)

    a.metric(
        "Overall Risk",
        f'{risk_icon(current["level"])} '
        f'{current["level"]}',
    )

    b.metric(
        "Workers",
        f'{int(project.get("workers", 0) or 0):,}',
    )

    c.metric(
        "Daily Logs",
        len(project.get("daily_logs", [])),
    )

    st.caption(
        f'Current risk score: {current["score"]}/100 · '
        f'Baseline: {project.get("baseline_score", 0)}/100'
    )

    st.markdown("---")

    st.header("What needs your attention?")
    st.caption(
        "Open a module only when you need its detail. "
        "The sidebar stays intentionally simple."
    )

    row1 = st.columns(2)

    with row1[0]:
        module_card(
            "🧱",
            "Baseline",
            "Original environmental risk profile",
            "baseline",
            f'{risk_icon(baseline.get("level", "LOW"))} '
            f'{baseline.get("level", "LOW")} · '
            f'{project.get("baseline_score", 0)}/100',
        )

    with row1[1]:
        weather_points, weather_level, _ = weather_signal(
            weather
        )

        module_card(
            "🌦️",
            "Weather & Terrain",
            "Forecast, rainfall, temperature and local elevation",
            "weather",
            f'{risk_icon(weather_level)} '
            f'Weather signal +{weather_points}',
        )

    row2 = st.columns(2)

    with row2[0]:
        module_card(
            "⚠️",
            "Current Risk",
            "Baseline + weather + recent field signals",
            "current",
            f'{risk_icon(current["level"])} '
            f'{current["level"]} · '
            f'{current["score"]}/100',
        )

    with row2[1]:
        module_card(
            "📝",
            "Daily Logs",
            "Recorded site observations and workdays",
            "logs",
            f'{len(project.get("daily_logs", []))} logs',
        )

    row3 = st.columns(2)

    with row3[0]:
        module_card(
            "📅",
            "Daily Risk",
            "Risk trajectory across individual days",
            "daily",
            "Open the daily timeline",
        )

    with row3[1]:
        module_card(
            "📨",
            "Risk Reports",
            "Generate risk reports and today's risk alerts "
            "for workers, managers or clients.",
            "risk_reports",
            "Generate · Edit · Export",
        )

    # --------------------------------------------------------
    # RISK TIMELINE
    # --------------------------------------------------------

    st.markdown("---")
    st.header("📅 Risk Timeline")

    if weather:
        weather_df = weather_range_df

        daily_df = build_daily_risk(
            project,
            weather_df,
        )

        if not daily_df.empty:
            timeline = daily_df[
                [
                    "date",
                    "risk",
                    "risk_score",
                ]
            ].copy()

            timeline["status"] = timeline[
                "risk"
            ].map({
                "HIGH": "🔴",
                "MEDIUM": "🟠",
                "LOW": "🟢",
            })

            st.dataframe(
                timeline[
                    [
                        "date",
                        "status",
                        "risk_score",
                    ]
                ],
                use_container_width=True,
                hide_index=True,
            )

    else:
        st.info(
            "Risk timeline will appear when weather data is available."
        )

    # --------------------------------------------------------
    # PROJECT ACTIONS
    # --------------------------------------------------------

    st.markdown("---")

    if not bool(project.get("archived", False)):

        x, y = st.columns(2)

        with x:
            if st.button(
                "➕ Add Daily Log",
                use_container_width=True,
            ):
                st.session_state.dashboard_view = "logs"
                st.rerun()

        with y:
            if st.button(
                "🏁 End Project",
                use_container_width=True,
                type="secondary",
            ):
                st.session_state.confirm_end_project = True
                st.rerun()

        if st.session_state.get(
            "confirm_end_project",
            False,
        ):

            st.warning(
                "Ending this project moves it to History Projects. "
                "All logs, AI risk assessments, baseline data and timeline "
                "will be preserved."
            )

            e1, e2 = st.columns(2)

            with e1:
                if st.button(
                    "Yes, End Project",
                    type="primary",
                    use_container_width=True,
                ):
                    end_project(selected)
                    st.session_state.confirm_end_project = False
                    st.switch_page(APP_PAGE)

            with e2:
                if st.button(
                    "Cancel",
                    use_container_width=True,
                ):
                    st.session_state.confirm_end_project = False
                    st.rerun()

    else:

        st.info(
            f'🗃️ Historical project · ended '
            f'{project.get("ended_at") or "—"}'
        )

        x, y = st.columns(2)

        with x:
            if st.button(
                "← Back to History",
                use_container_width=True,
            ):
                st.session_state.selected_project = None
                st.switch_page(HISTORY_PAGE)

        with y:
            if st.button(
                "↩ Reopen Project",
                use_container_width=True,
            ):
                reopen_project(selected)



# ============================================================
# NAVIGATION
# ============================================================

HISTORY_PAGE = st.Page(
    history_page,
    title="History Projects",
    icon="🗃️",
    url_path="history",
)

NEW_PROJECT_PAGE = st.Page(
    new_project_page,
    title="New Project",
    icon="➕",
    url_path="new-project",
)

APP_PAGE = st.Page(
    app_page,
    title="App",
    icon="🌍",
    url_path="app",
    default=True,
)

DASHBOARD_PAGE = st.Page(
    project_dashboard_page,
    title="Project Dashboard",
    icon="🏗️",
    url_path="dashboard",
)

current_page = st.navigation(
    [NEW_PROJECT_PAGE, APP_PAGE, DASHBOARD_PAGE, HISTORY_PAGE],
    position="sidebar",
    expanded=True,
)

current_page.run()
