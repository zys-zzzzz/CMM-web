import streamlit as st
from assessment import GAD, PHQ, assess
from bailian_api import generate

st.set_page_config(page_title="医心守护 · 心理健康自评", page_icon="🌿")
s = st.session_state
def clear():
    s.clear()

def submit():
    values = [s[f"q{i}"] for i in range(16)]
    if None not in values and values[-1] == 0:
        s.answers = values

st.caption("医心守护　 /　乡村医生心理健康自评　·　试用版")
if "answers" not in s:
    st.title("过去两周，您感觉怎么样？")
    st.write("请按每种情况困扰您的频率选择。共 16 题，所有选项均需本人填写。")
    st.caption("答案在当前网页的服务端会话中处理。提交后可自行选择是否调用百炼。筛查结果仅供参考。")
    st.progress(sum(s.get(f"q{i}") is not None for i in range(16))/16)
    answers = []
    for i, question in enumerate(GAD + PHQ):
        if i in (0,7):
            st.subheader("01　焦虑感受 · GAD-7" if not i else "02　情绪与生活 · PHQ-9")
        with st.container(border=True):
            answers.append(st.radio(f"{i+1:02}　{question}", [0,1,2,3], index=None, key=f"q{i}",
                format_func=["完全没有","有几天","超过一半天数","几乎每天"].__getitem__, horizontal=True))
    if answers[-1]:
        st.error("请先关注您此刻的安全。您现在是否有自杀或伤害自己的想法、打算，或已经采取行动？")
        st.write("如果现在有自杀想法、已经伤害自己或无法确保安全，请立即联系当地急救服务或前往急诊，请信任的人陪伴，远离可能伤害自己的物品。")
        st.write("即使目前没有紧迫危险，也请尽快联系精神心理专业人员进一步评估。此网页无法代为呼救。")
        st.button("清空并退出本次评估", on_click=clear)
        st.stop()
    if st.button("查看评估结果",type="primary",width="stretch",on_click=submit):
        if None in answers:
            st.warning("请补填第 " + "、".join(str(i+1) for i,x in enumerate(answers) if x is None)+" 题")
    st.stop()

values = s.answers
scores = assess(values)
st.title("您的心理健康评估")
note = "结果反映过去两周的症状，临床诊断需由专业人员评估。"
st.caption(note)
for name,(n,total,level) in scores.items():
    with st.container(border=True):
        st.markdown(f"**{name}**　 {n} / {total} 分　 ·　 **{level}**")
        st.progress(n/total)
if max(sum(values[:7]),sum(values[7:])) >= 10:
    advice = "建议尽快预约精神心理科进一步评估，并向医生说明症状对工作和生活的影响。"
else:
    advice = "请留意症状变化。如果困扰持续、加重或影响工作生活，请及时寻求专业评估。"
st.subheader("结果解读与建议")
frequent = [label for label, value in zip(GAD + PHQ, values) if value >= 2]
if frequent:
    st.write("过去两周，您有超过一半的天数受到以下情况困扰。")
    st.markdown("\n".join(f"- {label}" for label in frequent))
st.info(advice)
try:
    app, key = st.secrets.get("APP_ID",""), st.secrets.get("DASHSCOPE_API_KEY","")
except FileNotFoundError:
    app = key = ""
if s.get("report"):
    st.subheader("个性化建议")
    # 评分表直接取自本次问卷。兼容模型在各行之间插入空行。
    lines = s.report.splitlines()
    header = next((i for i,line in enumerate(lines)
                   if line.count("|") >= 3 and "评估项目" in line and "得分" in line), None)
    if header is None:
        st.markdown(s.report)
    else:
        end = header + 1
        while end < len(lines) and (not lines[end].strip() or lines[end].count("|") >= 3):
            end += 1
        if header:
            st.markdown("\n".join(lines[:header]))
        st.table([{"评估项目": name, "实际得分": n, "总分": total, "症状程度": level}
                  for name, (n, total, level) in scores.items()])
        if end < len(lines):
            st.markdown("\n".join(lines[end:]))
elif not (app and key):
    st.caption("当前显示本次自评结果和基础建议。百炼尚未配置，暂时无法生成个性化建议。")
else:
    consent = st.checkbox("我同意将本次 16 个条目得分、总分和等级发送至阿里云百炼生成建议。")
    if st.button("生成个性化建议",disabled=not consent):
        try:
            with st.spinner("正在请求百炼应用…"):
                s.report = generate(values,key,app)
        except Exception:
            st.error("百炼暂未返回建议。请核对网络、应用发布状态和密钥。您仍可查看上方评估结果。")
        else:
            st.rerun()
st.button("清空并重新评估",on_click=clear)
