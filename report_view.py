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

def combine_notes(lines):
    """Collect method-specific cautions within a single card."""
    marker = re.compile(r"^(?:[-*•]\s+)?(?:\*\*)?注意事项[：:]?(?:\*\*)?[：:]?\s*(.*)$")
    method, body, notes = "", [], []
    pending = iter(lines)
    for raw in pending:
        line = raw.strip()
        note = marker.match(line)
        if note:
            content = note[1]
            if not content:
                content = next((x.strip() for x in pending if x.strip()), "")
                if content.startswith(("-", "*", "#")):
                    return lines
            if not content or re.search("立即求助|紧急|急救|自伤|自杀", content):
                return lines
            entry = f"- **{method}**　{content}" if method else "- "+content
            if entry not in notes:
                notes.append(entry)
            body.append("")
            continue
        heading = re.match(r"^(?:[-•]\s+|\d+[、.]\s*)?\*\*([^*]+)\*\*",line)
        if heading:
            label = heading[1].rstrip("：:")
            if label not in ("实施方式","建议频率","调节方法","具体做法","怎么做","方法","频率","目的"):
                method = label
        body.append(raw)
    return body+["","**注意事项**","",*notes] if notes else lines


def render_report(text, scores):
    sections = list(groups(text))
    shown = False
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
                    paragraph(combine_notes(cleaned) if name != "就医与随访" else cleaned)
            else:
                if title and "评估报告" not in title:
                    st.markdown("#### "+title)
                paragraph(cleaned)
