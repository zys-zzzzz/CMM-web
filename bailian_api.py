import json
import requests
from assessment import assess

def generate(values, key, app):
    scores = assess(values)
    if values[-1]:
        raise ValueError("需优先获得安全支持")
    prompt = """请检索已关联的专业知识库，依据下列评分生成完整报告，结果数组依次为得分、满分、等级。
安全风险优先，必要时直接输出求助指引。常规报告用 Markdown，严格按以下标题顺序输出，无需重复报告名称和评分表，网页在第一节自动插入评分表。
## 一、心理健康评估结果与解读
结合各题表现简要解读，避免推测病因。
## 二、个性化心理健康管理建议
### 1. 心理调适
### 2. 生活方式管理
### 3. 中医特色调适
### 4. 就医与随访
## 三、参考指南及循证依据
每个标题独占一行。每类建议写1至2条，每条以加粗的方法名开头，用简短的一段话说明具体做法。
取消固定的“注意事项”和“建议频率”栏目。仅在确有必要时把安全提醒和有依据的频率自然写进对应方法，保留引用编号。紧急求助信息始终优先展示。
中医部分检索情志调摄、五音聆听和传统功法，选适用的辅助方式。依据不足时明确说明，禁止用量表推断中医证型、开方或虚构疗效。
就医与随访写明何时找谁、何时复测。引用仅列实际检索并采用的资料，编号对应建议。
本次数据如下：
"""
    prompt += json.dumps({"结果": scores, "GAD-7逐题": values[:7], "PHQ-9逐题": values[7:], "PHQ-9第9题": values[-1]}, ensure_ascii=False)
    r = requests.post(f"https://dashscope.aliyuncs.com/api/v1/apps/{app}/completion",
        headers={"Authorization": "Bearer "+key}, json={"input":{"prompt":prompt},"parameters":{}},timeout=(8,90))
    r.raise_for_status()
    answer = r.json()["output"]["text"].strip()
    if not answer:
        raise ValueError("空回复")
    return answer
