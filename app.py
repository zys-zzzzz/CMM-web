from concurrent.futures import ThreadPoolExecutor, wait
from math import exp
from time import monotonic, sleep
import streamlit as st
from assessment import GAD, PHQ, assess
from bailian_api import generate
from chat_view import chat_panel
from report_view import render_report

from pathlib import Path
from base64 import b64encode

ROOT = Path(__file__).resolve().parent

def image(name):
    return "data:image/svg+xml;base64," + b64encode((ROOT / name).read_bytes()).decode()

st.set_page_config(page_title="医心守护 · MediMind Care", page_icon="🌿",layout="wide")
st.html(f"<style>{(ROOT / 'style.css').read_text(encoding='utf-8')}</style>")
st.html(f'<div class="brand"><img alt="" src="{image("logo.svg")}"><div><b>医心守护</b><small>MediMind Care</small></div><aside>心理自评与问答</aside></div>')

def banner(label, title, subtitle):
    st.html(f'<div class="hero"><img alt="" src="{image("valley.svg")}"><article><span>{label}</span><strong>{title}</strong><div>{subtitle}</div></article></div>')

s = st.session_state
def request_report():
    s.requested = True

def clear():
    s.clear()

def submit():
    values = [s[f"q{i}"] for i in range(16)]
    if None not in values and values[-1] == 0:
        s.answers = values

try:
    app, key = st.secrets.get("APP_ID",""), st.secrets.get("DASHSCOPE_API_KEY","")
except FileNotFoundError:
    app = key = ""

def open_chat():
    s.chat_mode = True

def back():
    s.chat_mode = False
    if s.get("share_scores"):
        s.pop("dialog", None)
        s.pop("share_scores", None)
        s.pop("dialog_shared", None)

if s.get("chat_mode"):
    # Retain partially completed answers while Streamlit hides their widgets.
    for i in range(16):
        name = f"q{i}"
        if name in s:
            s[name] = s[name]
    st.button("← 返回评估结果" if "answers" in s else "← 返回问卷", on_click=back)
    banner("心理健康问答", "有什么想聊的？", "可以从最近的感受说起，也可以直接提问。")
    chat_panel(st.secrets.get("CHAT_APP_ID") or app if key else app, key)
    st.stop()

if "answers" not in s:
    banner("心理健康自评　/　共 16 题", "过去两周，您感觉怎么样？","请按每种情况困扰您的频率，选择最符合的选项。")
    if not s.get("q15"):
        st.button("直接提问　→　心理健康问答", on_click=open_chat, width="stretch")
    count = sum(s.get(f"q{i}") is not None for i in range(16))
    st.html(f'<div class="meter" role="progressbar" aria-label="答题进度" aria-valuemin="0" aria-valuemax="16" aria-valuenow="{count}">答题进度<div class="track"><i style="width:{100*count/16}%"></i></div><b>{count} / 16</b></div>')
    answers = []
    for i, question in enumerate(GAD + PHQ):
        if i in (0,7):
            num, title, scale = ("01","焦虑感受","GAD-7") if not i else ("02","情绪与生活","PHQ-9")
            st.html(f'<div class="section"><span>{num}</span>{title}<small>{scale}</small></div>')
        answers.append(st.radio(f"{i+1:02}　{question}", [0,1,2,3], index=None, key=f"q{i}",
                format_func=["完全没有","有几天","超过一半天数","几乎每天"].__getitem__, horizontal=True,width="stretch"))
    if answers[-1]:
        st.error("请先关注您此刻的安全。您现在是否有自杀或伤害自己的想法、打算，或已经采取行动？")
        st.write("如果现在有自杀想法、已经伤害自己或无法确保安全，请立即联系当地急救服务或前往急诊，请信任的人陪伴，远离可能伤害自己的物品。")
        st.write("即使目前没有紧迫危险，也请尽快联系精神心理专业人员进一步评估。此网页无法代为呼救。")
        st.button("清空并退出本次评估", on_click=clear)
        st.stop()
    st.caption("答案在当前服务端会话中处理。评分后，您可自行决定是否发送至百炼生成建议。")
    if st.button("查看评估结果",type="primary",width="stretch",on_click=submit):
        if None in answers:
            st.warning("请补填第 " + "、".join(str(i+1) for i,x in enumerate(answers) if x is None)+" 题")
    st.stop()

values = s.answers
scores = assess(values)
banner("自评报告　/　已完成 16 题","您的心理健康评估","结果反映过去两周的症状，临床诊断需由专业人员评估。")
def generate_with_progress(bar):
    # The API returns a complete report only. Keep estimated progress below 100.
    start = monotonic()
    percent = 0
    with ThreadPoolExecutor(max_workers=1) as pool:
        task = pool.submit(generate, values, key, app)
        while not wait([task], timeout=0.12).done:
            target = int(96 * (1 - exp(-(monotonic() - start) / 20)))
            if percent < target:
                percent += 1
                bar.progress(percent, text=f"{percent}%　正在生成建议（预估进度）")
        result = task.result()
    for step in range(1, 13):
        value = percent + (100 - percent) * step // 13
        bar.progress(value, text=f"{value}%　正在整理报告")
        sleep(0.04)
    return result


bar = st.empty()
if s.pop("requested", False) and app and key:
    bar.progress(0, text="0%　正在准备评估")
    try:
        s.report = generate_with_progress(bar)
    except Exception:
        bar.empty()
        st.error("百炼暂未返回建议。请核对网络、应用发布状态和密钥。您仍可查看评分结果。")

if not s.get("report") or "评估结果" not in s.report:
    cards = "".join(
        f'<article><b>{name}</b><section><strong>{n}</strong><small> / {total} 分</small><em>{level}</em></section>'
        f'<div class="track"><i style="width:{100*n/total}%"></i></div></article>'
        for name,(n,total,level) in scores.items()
    )
    st.html(f'<div class="chips">{cards}</div>')
    if max(sum(values[:7]),sum(values[7:])) >= 10:
        advice = "建议尽快预约精神心理科进一步评估，并向医生说明症状对工作和生活的影响。"
    else:
        advice = "请留意症状变化。如果困扰持续、加重或影响工作生活，请及时寻求专业评估。"
    st.subheader("本次自评提示")
    frequent = [label for label, value in zip(GAD + PHQ, values) if value >= 2]
    if frequent:
        st.write("过去两周，您有超过一半的天数受到以下情况困扰。")
        st.markdown("\n".join(f"- {label}" for label in frequent))
    st.info(advice)
if s.get("report"):
    bar.progress(100, text="100%　评估建议已生成")
    render_report(s.report, scores)
elif not (app and key):
    st.caption("当前显示本次自评结果和基础建议。百炼尚未配置，暂时无法生成个性化建议。")
else:
    consent = st.checkbox("我同意将本次 16 个条目得分、总分和等级发送至阿里云百炼生成建议。")
    st.button("生成个性化建议",disabled=not consent, on_click=request_report)

st.button("继续提问　→　心理健康问答", on_click=open_chat, width="stretch")
st.button("清空并重新评估",on_click=clear)
