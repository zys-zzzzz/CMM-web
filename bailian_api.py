import json
import requests
from assessment import assess

def generate(values, key, app):
    scores = assess(values)
    if values[-1]:
        raise ValueError("需优先获得安全支持")
    prompt = "请检索指南，根据以下筛查数据提供健康建议、专业评估与复测建议和实际使用的指南来源。结果数组依次为得分、满分、等级。请用 Markdown 排版，评分表表头为评估项目、实际得分、总分、症状程度，表格各行紧邻，全文不要包裹在代码块中。"
    prompt += json.dumps({"结果": scores, "GAD-7逐题": values[:7], "PHQ-9逐题": values[7:], "PHQ-9第9题": values[-1]}, ensure_ascii=False)
    r = requests.post(f"https://dashscope.aliyuncs.com/api/v1/apps/{app}/completion",
        headers={"Authorization": "Bearer "+key}, json={"input":{"prompt":prompt},"parameters":{}},timeout=(8,90))
    r.raise_for_status()
    answer = r.json()["output"]["text"].strip()
    if not answer:
        raise ValueError("空回复")
    return answer
