"""Format the published agent's Markdown and plain-text reports."""
import re
import streamlit as st

HEAD = re.compile(r"^(?:[一二三四五六七八九十]+[、.．]|第[一二三四五六七八九十]+部分[ ：:]*)\s*(.+)$")
ITEM = re.compile(r"^(?:\d{1,2}[.、．)）]\s*|[（(]\d{1,2}[)）]\s*|[-*] +(?=\*\*))(.+)$")
LABEL = re.compile(r"^[-*• ]*(建议目的|目的|具体实施方法|实施方法|具体做法|怎么做|建议频率|频率|注意事项|适用时间|什么时候做|为什么)[：:]\s*(.*)$")

def groups(text):
    title, body = "", []
    for line in text.splitlines():
        clean = line.strip().lstrip("# ").replace("**","").rstrip("：:")
        m = HEAD.match(clean)
        if len(clean) < 45 and (m or re.match(r"^#{1,3}\s+",line.strip())):
            if title or body:
                yield title, body
            title, body = (m[1] if m else clean), []
        elif line.strip() not in ("---","\x60\x60\x60","\x60\x60\x60markdown"):
            body.append(line)
    if title or body:
        yield title,body

def paragraph(lines):
    text = "\n".join(lines).strip()
    if text:
        st.markdown(text)

def actions(lines):
    intro, items = [], []
    for raw in lines:
        line = raw.strip()
        m = ITEM.match(line.lstrip("# "))
        if m or line.startswith("#### "):
            name = (m[1] if m else line[5:]).strip()
            items.append([name, []])
        elif items:
            label = LABEL.match(line.replace("**",""))
            items[-1][1].append(f"\n**{label[1]}**　{label[2]}\n" if label else raw)
        else:
            intro.append(raw)
    paragraph(intro)
    for i,(name,body) in enumerate(items,1):
        with st.container(border=True):
            parts = re.split("[：:]", name.replace("**",""), maxsplit=1) if "http" not in name else [name]
            st.markdown(f"**{i:02}　{parts[0]}**")
            if len(parts)>1:
                paragraph([parts[1]])
            paragraph(body)

def render_report(text,scores):
    with st.container(key="guidance"):
        for title,lines in groups(text):
            header = next((i for i,line in enumerate(lines)
                           if line.count("|")>=3 and "评估项目" in line and "得分" in line),None)
            if header is not None:
                end = header+1
                while end<len(lines) and (not lines[end].strip() or lines[end].count("|")>=3):
                    end+=1
                paragraph(lines[:header])
                with st.expander("查看完整评分表"):
                    st.table([{"评估项目":name,"实际得分":n,"总分":total,"症状程度":level}
                              for name,(n,total,level) in scores.items()])
                paragraph(lines[end:])
            elif re.match(r"^(参考|引用|证据来源)",title):
                with st.expander(title):
                    paragraph(lines)
            elif re.search("复测|就医|转介|随访|安全|求助|专业评估",title):
                with st.container(border=True):
                    st.markdown("#### "+title)
                    paragraph(lines)
            elif "建议" in title or "行动" in title or "调适" in title or not title:
                if title:
                    st.markdown("#### "+title)
                actions(lines)
            else:
                if title and (any(line.strip() for line in lines) or "报告" not in title):
                    st.markdown("#### "+title)
                paragraph(lines)

def render_practices(values):
    st.subheader("中医情志调适")
    st.caption("日常自助选项 · 选择一种感觉舒适的方式即可。需要专业评估时，请优先安排就诊。")
    if max(values[1:3]) >= 2:
        action = "当同一件事反复占据思绪时，先写下下一步能做的一件小事。随后放下纸笔，散步片刻，把注意力放在沿途的景色和脚步上。"
    elif max(values[7:9]) >= 2:
        action = "从以前喜欢的事里挑一件容易开始的，例如读一页书、画几笔或给朋友打个电话。留意做完后心情有什么变化。"
    else:
        action = "结束工作后，给自己留一段安静时间。可以散步、看书或画画，把注意力从工作转到眼前的活动上。"
    when = "如果准备入睡，可先在睡前安静坐好，听完关掉播放设备，避免整夜播放。" if values[9]>=2 else "在安静、安全的休息时间，坐稳后听一小段，留意呼吸和肩颈是否放松。"
    with st.container(border=True):
        st.markdown("**01　情志调节 · 移情易性**")
        st.write(action)
    with st.container(border=True):
        st.markdown("**02　五音疗法 · 自选聆听**")
        st.write("从以宫、商、角、徵、羽为基础的五声调式音乐里，选一段自己喜欢的舒缓器乐曲。"+when)
        st.caption("音量以轻柔舒适为宜。若更烦躁、心情变差或耳部不适，请停止聆听。")
    st.caption("以上是日常放松练习。量表得分仅用于提示关注的感受，具体中医辨证请咨询中医师。")
    with st.expander("调适练习参考资料"):
        st.markdown("[辽宁省卫生健康委 · 情志调养](https://wsjk.ln.gov.cn/wsjk/index/syxwxx/jkkp/sljqyjk/2025050210130988919/index.shtml)　"
                    "[北京市中医药管理局 · 中医情志调节实践](https://zyj.beijing.gov.cn/zyyxw/202604/t20260415_4582410.html)　"
                    "[NCCIH · 音乐与健康](https://www.nccih.nih.gov/health/music-and-health-what-you-need-to-know)")
