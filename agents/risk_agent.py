import os
import json
from dotenv import load_dotenv
from openai import OpenAI

load_dotenv()

client = OpenAI(
    api_key=os.getenv("DEEPSEEK_API_KEY"),
    base_url="https://api.deepseek.com"
)


class RiskAgent:

    # ========================================================
    # DAILY LOG RISK ANALYSIS
    # ========================================================

    def analyze(self, text):

        prompt = f"""
你是一名资深建筑工程项目风险管理专家。

请分析下面的施工日志。

你必须返回一个 JSON 对象，不要输出 Markdown，不要输出解释文字。

JSON 格式必须严格按照下面结构：

{{
    "overall_score": 0,
    "overall_level": "低风险",
    "safety_score": 0,
    "schedule_score": 0,
    "quality_score": 0,
    "cost_score": 0,
    "risks": [
        {{
            "category": "安全",
            "title": "风险名称",
            "level": "高",
            "reason": "风险原因",
            "suggestion": "整改建议"
        }}
    ],
    "summary": "对当前项目风险情况进行简短总结"
}}

要求：

1. overall_score 为 0-100 的整数。
2. 四项风险评分均为 0-100。
3. 风险等级只能是：
   - 低风险
   - 中风险
   - 高风险
4. category 只能使用：
   - 安全
   - 工期
   - 质量
   - 成本
   - 材料
   - 设备
5. level 只能是：
   - 低
   - 中
   - 高
6. 不要凭空制造施工日志中不存在的事实。
7. 如果日志中没有某类明显风险，可以给较低评分。
8. suggestion 必须是具体、可执行的建议。

施工日志：

{text}
"""

        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "你是建筑工程风险管理AI，"
                        "只输出合法JSON。"
                    )
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            temperature=0.2
        )

        result = response.choices[0].message.content

        result = (
            result
            .replace("```json", "")
            .replace("```", "")
            .strip()
        )

        return json.loads(result)

    # ========================================================
    # CURRENT RISK EXPLANATION
    # ========================================================

    def explain_current_risk(self, payload):

        prompt = f"""
You are RiskPilot's construction risk intelligence assistant.

Your task is to explain WHY the project's CURRENT RISK
is at its existing level.

IMPORTANT:

- Do NOT calculate a new risk score.
- Do NOT change the current risk level.
- Do NOT invent any facts.
- Do NOT invent weather conditions.
- Do NOT invent construction incidents.
- Explain the existing assessment using ONLY the supplied data.
- Clearly distinguish baseline risk from recent weather signals
  and recent field observations.
- Write practical explanations for a construction project manager.
- Return ONLY valid JSON.
- Use English.

PROJECT DATA:

{json.dumps(
    payload,
    ensure_ascii=False,
    indent=2
)}

Return JSON using EXACTLY this structure:

{{
    "summary": "A concise explanation of why the current risk is at this level.",

    "key_factors": [
        {{
            "factor": "Factor name",
            "impact": "HIGH",
            "explanation": "Why this factor affects the current risk."
        }}
    ],

    "weather_impact": "Explain whether the supplied weather information is affecting current risk.",

    "log_impact": "Explain whether recent field logs are affecting current risk.",

    "baseline_impact": "Explain how the original environmental baseline affects current risk.",

    "recommendation": "One concise practical recommendation for what the project team should focus on next."
}}

Rules:

1. "impact" must be exactly:
   HIGH
   MEDIUM
   LOW

2. Do not create factors that are not supported by the supplied data.

3. If there are no recent logs, explicitly say that recent field
   observations are not currently contributing additional evidence.

4. If weather data is unavailable, explicitly say that weather
   impact cannot be determined from the supplied data.

5. The explanation must describe the existing RiskPilot assessment,
   not replace it with a new assessment.
"""

        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {
                    "role": "system",
                    "content": (
                        "You are RiskPilot's construction risk "
                        "intelligence assistant. "
                        "Return only valid JSON."
                    )
                },
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            temperature=0.2
        )

        result = response.choices[0].message.content

        result = (
            result
            .replace("```json", "")
            .replace("```", "")
            .strip()
        )

        return json.loads(result)