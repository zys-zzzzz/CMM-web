import json, os, re, urllib.request, urllib.parse
import streamlit as st
from forms import fields,names,units,options,schema,template,prepare,normalize,eyes,vision,urea_help
from transfer import SignedFileClient

st.set_page_config(page_title="心有灵析 · 心血管健康",page_icon="🫀",layout="wide")
S=st.session_state
def secret(k):
    try:return st.secrets.get(k,os.getenv(k,""))
    except FileNotFoundError:return os.getenv(k,"")

def ask(prompt,session=None,url=None):
    key=secret("DASHSCOPE_API_KEY")
    app=secret("BAILIAN_APP_ID")
    if not key or not re.fullmatch("[a-zA-Z0-9_-]+",app):
        raise ValueError("请管理员配置新应用的 BAILIAN_APP_ID 和 DASHSCOPE_API_KEY")
    data={"prompt":prompt}
    if session:data["session_id"]=session
    if url:data["file_list"]=[url]
    headers={"Authorization":"Bearer "+key,"Content-Type":"application/json"}
    if secret("DASHSCOPE_WORKSPACE_ID"):headers["X-DashScope-WorkSpace"]=secret("DASHSCOPE_WORKSPACE_ID")
    req=urllib.request.Request("https://dashscope.aliyuncs.com/api/v1/apps/"+app+"/completion",json.dumps({"input":data,"parameters":{}}).encode(),headers)
    with urllib.request.urlopen(req,timeout=300) as resp:
        out=json.load(resp)["output"]
    if not out.get("text"):raise RuntimeError
    return out["text"],out.get("session_id")

def navigate(dest):
    S.clear()
    S.page=dest

def send(prompt):
    try:
        with st.spinner("正在等待心有灵析回复…"):
            a,sid=ask(prompt,S.get("sid"))
        S.sid=sid
        return a
    except Exception:
        st.error("百炼未返回有效回复。请核对新应用是否已发布、密钥和应用 ID 是否匹配。")

def chat():
    st.subheader("健康咨询")
    st.caption("可直接提问，无需先评估。请勿输入姓名、证件号或联系方式。")
    for role,txt in S.get("chat",[]):
        with st.chat_message(role):st.markdown(txt)
    with st.container():
        q=st.chat_input("想了解饮食、运动或随访安排？")
    if q:
        a=send("居民健康咨询。请查阅关联的 PDF 指南并注明依据，不调用计算工具。用户问题如下\n"+q)
        if a:
            S.setdefault("chat",[]).extend([("user",q),("assistant",a)])
            st.rerun()

def choice(label,start,opts,key):
    values=opts.split()
    return st.selectbox(label,list(range(start,start+len(values))),format_func=lambda i:values[i-start],index=None,key=key,placeholder="请选择")

def personal(short):
    with st.form("assessment"):
        d={}
        if short:
            st.subheader("基本资料")
            a,b=st.columns(2)
            d["age"]=a.number_input("年龄（岁）",40,110,value=None)
            with b:d["gender"]=choice("性别",1,"男 女","gender")
            d["height"]=a.number_input("身高（cm）",100.,230.,value=None)
            d["weight"]=b.number_input("体重（kg）",25.,250.,value=None)
            st.subheader("既往情况与生活习惯")
            for i,(k,label,start,opts) in enumerate([
              ("diabetes","糖尿病或血糖升高",0,"否 是"),("htn","高血压",0,"否 是"),("hld","血脂异常",0,"否 是"),
              ("chestpain","是否有过胸痛",0,"否 是"),("smoking","吸烟情况",1,"目前吸烟 从不吸烟 已戒烟"),
              ("drinking","饮酒情况",1,"目前饮酒 从不饮酒 已戒酒"),("exercise","是否规律锻炼",0,"否 是"),
              ("sleep","每天睡眠时间",1,"不足6小时 6至8小时 超过8小时")]):
                if i%2==0:cols=st.columns(2)
                with cols[i%2]:d[k]=choice(label,start,opts,k)
        else:
            d["baseline_cvd"]=choice(names["baseline_cvd"],*options["baseline_cvd"],"history")
            st.caption("仅适用于基线无心脏疾病及脑卒中记录者。年龄必填，BMI 自动计算，其他指标不详请留空。")
            for title,keys in [("体格检查","age height_cm weight_kg WC_cm systolic diastolic pulse heart_rate temperature"),("裸眼视力","left_naked_eye right_naked_eye"),("检验指标","TC HDL_C LDL_C TG WBC Creatinine Urea"),("身体功能与生活方式","exercise heart_rhythm exercise_freq diet drink_freq")]:
                st.subheader(title)
                if title=="裸眼视力":
                    st.caption("按体检报告选择或输入裸眼视力。选项依次为小数制 / 五分制。不清楚或只有矫正视力时请留空。")
                for i,k in enumerate(keys.split()):
                    if i%2==0:cols=st.columns(2)
                    with cols[i%2]:
                        if k in eyes:
                            choices={f"{dec}  /  {five}":dec for five,dec in vision.items()}
                            val=st.selectbox(names[k],list(choices),index=None,accept_new_options=True,placeholder="选择或输入，如 0.8 或 4.9",key=k)
                            d[k]=choices.get(val,val)
                        elif k in options:d[k]=choice(names[k],*options[k],k)
                        else:
                            lo,hi=schema["bounds"][k]
                            typ=int if k=="age" else float
                            d[k]=st.number_input(names[k]+"（"+units[k]+"）",typ(lo),typ(hi),value=None,key=k,help=urea_help if k=="Urea" else None)
            d["BMI"]=None
        st.caption("提交后将本次评估数据发送至百炼。结果用于研究性复核，不能据此确诊。")
        go=st.form_submit_button("开始评估",type="primary",width="stretch")
    if go:
        for k in ["answer","sid","chat"]:S.pop(k,None)
        if short:
            err="请核实并填写全部12项信息" if None in d.values() else None
        else:d,err=normalize(d)
        if err:st.warning(err)
        else:
            payload={"skill":"bijie-cvd-assessment" if short else "cvd65-three-year","data":d}
            a=send("居民个人评估。请按网页系统提示词运行指定技能，报告真实结果并结合指南解释。\nxyl_personal="+json.dumps(payload))
            if a:S.answer=a
    if S.get("answer"):
        st.subheader("本次评估结果")
        st.markdown(S.answer)
    chat()

def batch_result(txt,n):
    obj=json.loads(re.sub(r"^```(?:json)?\s*|\s*```$","",txt.strip()))
    if obj.get("status")!="completed" or obj.get("skill")!="cvd65-three-year" or obj.get("horizon")!=3:raise RuntimeError
    total,g,b,p=[obj[k] for k in ["records","valid","rejected","positive"]]
    if not all(type(v)==int for v in (total,g,b,p)) or not (total==n==g+b and b>=0 and 0<=p<=g and g>0):raise RuntimeError
    if abs(p/g-float(obj["positive_fraction"]))>.0001:raise RuntimeError
    return obj

def group():
    st.download_button("下载 Excel 体检模板",template(),"心有灵析_三年预测.xlsx")
    st.caption("请按第二张工作表的编码填写。上传 Excel 第一张表或 UTF-8 CSV，勿包含身份信息。")
    f=st.file_uploader("上传体检表",type=["xlsx","csv"])
    if not f:
        S.pop("result",None)
        return
    try:raw,n,issues=prepare(f.getvalue(),f.name.lower().endswith("xlsx"))
    except Exception:
        st.error("请检查文件格式及25列表头。仅支持模板格式，最多1万条、5 MB。")
        return
    if issues:
        st.warning(f"共 {n} 条，{len(issues)} 条需核对。请修正或移出不适用记录后重新上传。")
        st.dataframe(issues,hide_index=True)
        return
    st.success(f"{n} 条记录通过网页校验")
    st.caption("提交后体检指标将经私有 OSS 传至百炼。请仅在授权的内部环境使用。")
    if st.button("提交三年预测",type="primary"):
        S.pop("result",None)
        try:
            with st.spinner("正在传输并核对批量结果…"):
                conf={k:secret(k) for k in ("OSS_BUCKET","OSS_ENDPOINT","OSS_ACCESS_KEY_ID","OSS_ACCESS_KEY_SECRET")}
                if conf["OSS_BUCKET"]!="cmm-screen" or not secret("BAILIAN_APP_ID") or not secret("DASHSCOPE_API_KEY"):
                    st.error("请先配置百炼和匹配技能的私有 OSS。")
                    return
                manifest=SignedFileClient(conf).upload(raw,n)
                txt,_=ask("医务人员群体评估，仅按网页群体输入流程执行三年预测。仅返回约定JSON。\nxyl_batch="+json.dumps({"manifest":manifest}),url=manifest["url"])
                S.result=(f.file_id,batch_result(txt,n))
        except Exception:
            st.error("未取得可核对的批量结果。请核对 OSS 和百炼网页技能脚本、提示词及工具调用记录。")
    if S.get("result") and S.result[0]==f.file_id:
        r=S.result[1];g=r["valid"];p=r["positive"]
        for col,label,v in zip(st.columns(3),["有效记录","待复核","拒算"],[g,p,r["rejected"]]):col.metric(label,v)
        st.progress(p/g,text=f"有效记录中达到复核阈值的比例 {p/g:.1%}")
        for key,label in [("result_url","逐人结果"),("review_url","待复核清单")]:
            link=r.get(key) or ""
            if isinstance(link,str) and re.fullmatch(r"https://[A-Za-z0-9.-]+/[^\s]+",link) and "cmm-input" not in link:
                st.link_button("下载"+label,link)
            else:st.warning(label+"未取得下载链接")

st.markdown("""<style>
.stApp{background:#f3f7f7;color:#153841}
.block-container{max-width:1080px;padding:4.5rem 1.3rem 4rem}
.banner{background:radial-gradient(ellipse at 95% 120%,#278e86,transparent 60%),#103b47;color:white;border-radius:24px;padding:clamp(25px,5vw,54px);margin:12px 0 16px}
.banner h1{font-size:clamp(30px,4vw,44px);color:white;padding:12px 0;font-weight:700;letter-spacing:2px}
.banner small{color:#ace5db;letter-spacing:2px}
.banner p{color:#dfefef;margin:0}
[data-testid=stVerticalBlockBorderWrapper], [data-testid=stForm], [data-testid=stVerticalBlock][style*="border:"]{background:white;border-radius:18px}
div.stButton button,div.stDownloadButton button{min-height:48px;border-radius:12px}
button[kind=primary],button[kind=primaryFormSubmit]{background:#096d68;border-color:#096d68;color:white}
</style>""",unsafe_allow_html=True)
page=S.get("page","首页")
if page!="首页":
    a,b=st.columns([2,1])
    a.button("←  心有灵析首页",on_click=navigate,args=("首页",))
    b.button("清空本次信息",on_click=navigate,args=(page,))
titles={"首页":("心有灵析","中老年心血管健康评估与管理"),"居民":("居民健康服务","选择自测方式，或直接咨询健康管理问题。"),"群体":("群体评估","医务人员专用 · 65 岁及以上人群未来 3 年预测"),"自测":("居民健康自测","40 岁及以上 · 12 项问卷 · 了解当前心血管健康状况"),"预测":("未来 3 年风险预测","65 岁及以上 · 根据体检资料评估未来首次记录心脏疾病或脑卒中的可能性")}
t,sub=titles[page]
st.markdown(f'<div class="banner"><small>心血管健康  /  {page}</small><h1>{t}</h1><p>{sub}</p></div>',unsafe_allow_html=True)
if page in ("首页","居民"):
    cards=[("居民","居民端","个人自测、三年风险预测与健康咨询。"),("群体","医务人员端","批量校验体检表，查看群体分布并下载复核清单。")] if page=="首页" else [("自测","40 岁及以上 · 问卷自测","填写 12 项基本情况与生活习惯。"),("预测","65 岁及以上 · 三年预测","准备好体检报告，核实心血管疾病史。")]
    for i,(col,(dest,title,desc)) in enumerate(zip(st.columns(2,gap="large"),cards),1):
        with col,st.container(border=True):
            st.caption(f"0{i}   /   {dest}服务")
            st.subheader(title)
            st.write(desc)
            st.button("进入"+title.split(" · ")[-1],type="primary",width="stretch",on_click=navigate,args=(dest,))
    if page=="居民":chat()
elif page=="群体":group()
else:personal(page=="自测")
st.divider()
st.caption("心有灵析  ·  研究性评估与健康教育  ·  诊断与治疗请咨询医务人员")
