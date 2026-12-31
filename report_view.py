"""Format the published agent's Markdown and plain-text reports."""
import re
import streamlit as st
from bailian_api import listening_tip, MUSIC_SOURCE

HEAD = re.compile(r"^(?:[一二三四五六七八九十]+[、.．]|第[一二三四五六七八九十]+部分[ ：:]*)\s*(.+)$")
ITEM = re.compile(r"^(?:\d{1,2}[.、．)）]\s*|[（(]\d{1,2}[)）]\s*|[-*] +(?=\*\*))(.+)$")
LABEL = re.compile(r"^[-*• ]*(建议目的|目的|具体实施方法|实施方法|具体做法|怎么做|适用时间|什么时候做|为什么)[：:]\s*(.*)$")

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

# Older agent versions may still emit separate labels. Keep the text in place.
FIELD = re.compile(
    r"^\s*(?:#{1,6}\s*|[-*•]\s+|\d+[、.]\s*)?"
    r"(?:\*\*(?:注意事项|建议频率|频率)[：:]?\*\*[：:]?|"
    r"(?:注意事项|建议频率|频率)(?:[：:]|(?=\s|$)))\s*"
)


def render_report(text, scores):
    sections = groups("\n".join(FIELD.sub("", line) for line in text.splitlines()))
    shown = False
    music_added = False
    safe_for_music = not re.search("急救|紧急求助|自伤风险|自杀风险|不宜聆听|不建议听|暂停聆听",text)
    def music_example():
        st.markdown("**五音聆听 · 可选曲目**")
        st.write(listening_tip())
        st.caption(f"[曲目出处 · 北京市中医药管理局]({MUSIC_SOURCE})")
    with st.container(key="guidance"):
        for title, lines in sections:
            name = re.sub(r"^[(（]?\d+[)）.、．]\s*", "", title)
            cleaned = []
            inside = False
            for line in lines:
                if line.count("|") >= 3 and "得分" in line and "项目" in line:
                    inside = True
                if inside and (not line.strip() or line.count("|") >= 3):
                    continue
                inside = False
                cleaned.append(line)
            if re.match(r"^(参考|引用|证据来源)",name):
                if shown and safe_for_music and not music_added:
                    music_example()
                    music_added = True
                st.subheader("三、参考指南及循证依据")
                paragraph(cleaned)
            elif "评估结果" in name or name in ("量表评分","量表得分"):
                if not shown:
                    st.subheader("一、心理健康评估结果与解读")
                    st.table([{"评估项目":n,"实际得分":v,"总分":total,"症状程度":grade}
                              for n,(v,total,grade) in scores.items()])
                    shown = True
                paragraph(cleaned)
            elif name == "个性化心理健康管理建议":
                st.subheader("二、个性化心理健康管理建议")
                actions(cleaned)
            elif name in ("心理调适","生活方式管理","中医特色调适","就医与随访"):
                with st.container(border=True):
                    st.markdown("#### "+title)
                    paragraph(cleaned)
                    if name == "中医特色调适" and safe_for_music and not music_added:
                        if not any(t in text for t in ("《春江花月夜》","《梅花三弄》","《月儿高》")):
                            music_example()
                        music_added = True
            else:
                if title and "评估报告" not in title:
                    st.markdown("#### "+title)
                paragraph(cleaned)
