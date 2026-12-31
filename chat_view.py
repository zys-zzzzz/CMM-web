import re
import streamlit as st
from assessment import assess
from bailian_api import chat

SAFETY = ("您现在安全吗？是否已经受伤，或有立即伤害自己的打算？"
          "如果现在有自杀想法、已经伤害自己或无法确保安全，请立即联系当地急救服务或前往急诊，"
          "请信任的人陪伴，远离可能伤害自己的物品。即使目前没有紧迫危险，也请尽快联系精神心理专业人员。"
          "这里没有人工值守，无法代为呼救。")


def reset_chat():
    for name in ("dialog", "chat_error", "urgent", "share_scores"):
        st.session_state.pop(name, None)


def chat_panel(app, key):
    s = st.session_state
    history = s.setdefault("dialog", [])
    st.caption("发送后，问题和最近 3 轮对话将提交给阿里云百炼。请省略姓名、联系方式和患者信息。")
    share = False
    if s.get("dialog_shared") != bool(s.get("share_scores", False)):
        history.clear()
        s.pop("chat_error", None)
    s.dialog_shared = bool(s.get("share_scores", False))
    if "answers" in s:
        share = st.checkbox("本次对话附带三项量表总分和等级（不含逐题答案）", key="share_scores",
                            on_change=history.clear)
        st.caption("切换评分授权会清空当前对话，避免沿用之前的评分信息。")
    with st.container(border=True, key="dialog_panel"):
        with st.chat_message("assistant"):
            st.write("您好，我是医心守护。您最近最想解决什么问题？")
            if not history:
                st.caption("例如，工作结束后还在反复想白天的事，怎么放松？" if not share else "例如，从这次评分看，我可以先关注哪一点？")
        for turn in history[-12:]:
            with st.chat_message(turn["role"]):
                st.text(turn["content"])
        if s.get("urgent"):
            st.error(SAFETY)
        else:
            if not (app and key):
                st.info("百炼尚未连接，暂时无法在线问答。仍可返回问卷进行自评。")
            if s.get("chat_error"):
                st.warning("暂未收到回复。请稍后重新发送问题。")
            q = st.chat_input("输入想问的问题…", max_chars=800, disabled=not (app and key))
            if q and q.strip():
                q = q.strip()
                s.chat_error = False
                with st.chat_message("user"):
                    st.text(q)
                if re.search(r"自杀|自残|自伤|不想活|不想再活|结束生命|结束自己的生命|轻生|想死|伤害自己|活不下去|跳楼|割腕|想一了百了", re.sub(r"[^一-鿿]", "", q)):
                    history.append({"role":"user","content":q})
                    s.urgent = True
                    st.rerun()
                try:
                    with st.spinner("正在回复…"):
                        reply = chat(q, history, key, app, assess(s.answers) if share else None)
                except Exception:
                    s.chat_error = True
                else:
                    history.extend([{"role":"user","content":q},{"role":"assistant","content":reply}])
                st.rerun()
    st.button("清空对话", on_click=reset_chat)
