from agents.safety_agent import SafetyAgent


text = """
项目：幸福家园住宅项目

今日施工情况：

下午持续暴雨，混凝土浇筑暂停3小时。

现场2名施工人员请假。

下午塔吊出现故障，维修30分钟后恢复正常。

今日没有人员伤亡事故。
"""


agent = SafetyAgent()

result = agent.analyze(text)

print(result)