from agents.safety_agent import SafetyAgent
from agents.schedule_agent import ScheduleAgent
from agents.quality_agent import QualityAgent
from agents.manager_agent import ManagerAgent


text = """
项目：幸福家园住宅项目

今日施工情况：

原计划今日到场的钢筋材料因供应商运输问题延期2天。

下午持续暴雨，混凝土浇筑工作暂停3小时。

现场2名施工人员请假，导致部分工序人员不足。

下午塔吊出现故障，维修30分钟后恢复正常。

今日没有人员伤亡事故。

监理要求加强材料进场检查。
"""


print("🦺 正在进行安全分析...")
safety_agent = SafetyAgent()
safety_result = safety_agent.analyze(text)

print("📅 正在进行工期分析...")
schedule_agent = ScheduleAgent()
schedule_result = schedule_agent.analyze(text)

print("🏗️ 正在进行质量分析...")
quality_agent = QualityAgent()
quality_result = quality_agent.analyze(text)

print("🤖 正在进行综合风险分析...")
manager_agent = ManagerAgent()

final_result = manager_agent.analyze(
    safety_result,
    schedule_result,
    quality_result
)

print("\n========== RiskPilot 综合结果 ==========\n")

print(final_result)