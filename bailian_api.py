import json
import requests
from assessment import assess

def generate(values, key, app):
    scores = assess(values)
    if values[-1]:
        raise ValueError("需优先获得安全支持")
    prompt = "请检索指南，根据以下筛查数据提供健康建议、专业评估与复测建议和实际使用的指南来源。结果数组依次为得分、满分、等级。请用 Markdown 排版，评分表表头为评估项目、实际得分、总分、症状程度，表格各行紧邻，全文不要包裹在代码块中。"
    prompt += """请优先考虑手机阅读。沿用系统规定的章节，每节使用二级标题，标题单独占一行。
解读先写结论，每段只说一件事，避免重复评分表。管理建议按优先级写3条，每条用“1. **简短行动标题**”独占一行。
下一行用“怎么做：”给出具体步骤。按需另起一行写“注意事项：”。避免反复描述目的和好处。
专业评估与复测单独成节，明确何时、向谁求助。紧急安全信息优先于常规格式。页面另外展示情志调节与五音聆听练习，请避免重复。不得根据量表推断中医证型或给出药物处方。来源按编号逐行列出，只列实际检索到的依据。
"""
    prompt += json.dumps({"结果": scores, "GAD-7逐题": values[:7], "PHQ-9逐题": values[7:], "PHQ-9第9题": values[-1]}, ensure_ascii=False)
    r = requests.post(f"https://dashscope.aliyuncs.com/api/v1/apps/{app}/completion",
        headers={"Authorization": "Bearer "+key}, json={"input":{"prompt":prompt},"parameters":{}},timeout=(8,90))
    r.raise_for_status()
    answer = r.json()["output"]["text"].strip()
    if not answer:
        raise ValueError("空回复")
    return answer
