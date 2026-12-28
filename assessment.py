from bisect import bisect_right

GAD = ["感到紧张、焦虑或急切", "无法停止或控制担忧", "过度担忧各种事情", "很难放松下来", "烦躁不安，难以坐定", "容易生气或烦恼", "感到害怕，仿佛会发生可怕的事情"]
PHQ = ["做事提不起劲或缺少兴趣", "感到心情低落、沮丧或绝望", "难以入睡、睡不安稳或睡眠过多", "感到疲惫或缺乏精力", "食欲不振或吃得过多", "觉得自己很差、很失败，或让自己和家人失望", "难以集中注意力，例如阅读或看电视时", "动作或说话慢到旁人能够察觉，或相反，烦躁不安、活动明显增多", "觉得自己死了会更好，或有伤害自己的念头"]
LEVELS = ["无或极轻微", "轻度", "中度", "重度"]

def assess(values):
    if len(values) != 16 or any(type(x) is not int or not 0 <= x <= 3 for x in values):
        raise ValueError("请完整填写16道题")
    g, p = sum(values[:7]), sum(values[7:])
    return {
        "GAD-7 焦虑症状": (g, 21, LEVELS[bisect_right([5,10,15], g)]),
        "PHQ-9 抑郁症状": (p, 27, (LEVELS[:3]+["中重度","重度"])[bisect_right([5,10,15,20], p)]),
        "PHQ-ADS 综合症状": (g+p, 48, LEVELS[bisect_right([10,20,30], g+p)])
    }
