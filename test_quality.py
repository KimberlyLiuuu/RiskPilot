from agents.quality_agent import QualityAgent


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


agent = QualityAgent()

result = agent.analyze(text)

print(result)