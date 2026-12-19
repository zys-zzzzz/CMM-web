import csv, io, json, math, zipfile
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill

schema=json.loads(Path(__file__).with_name("schema.json").read_text())
fields=schema["fields"]+["baseline_cvd"]
names=dict(zip(fields,"年龄 收缩压 舒张压 BMI 总胆固醇 高密度脂蛋白胆固醇 脉率 腰围 心率 白细胞计数 肌酐 血尿素（UREA） 低密度脂蛋白胆固醇 甘油三酯 体温 左眼裸眼视力 右眼裸眼视力 身高 体重 运动功能 心律 锻炼频率 饮食习惯 饮酒频率 既往心脏疾病或脑卒中记录".split()))
units=dict(zip(fields,"岁 mmHg mmHg kg/m² mmol/L mmol/L 次/分 cm 次/分 10⁹/L μmol/L mmol/L mmol/L mmol/L ℃ 小数 小数 cm kg".split()))
options=dict(exercise=(0,"正常 异常"),heart_rhythm=(0,"齐 不齐"),exercise_freq=(1,"每天 每周一次以上 偶尔 不锻炼"),diet=(1,"荤素均衡 荤食为主 素食为主"),drink_freq=(1,"从不 偶尔 经常 每天"),baseline_cvd=(0,"无 有 不清楚"))
vision={4.0:0.1,4.1:0.12,4.2:0.15,4.3:0.2,4.4:0.25,4.5:0.3,4.6:0.4,4.7:0.5,4.8:0.6,4.9:0.8,5.0:1.0,5.1:1.2,5.2:1.5,5.3:2.0}
eyes=("left_naked_eye","right_naked_eye")
units.update({k:"小数制或五分制（4.0～5.3）" for k in eyes})
urea_help="在血液生化或肾功能报告中查找尿素（UREA），单位 mmol/L。仅有尿素氮（BUN）、单位不同或不确定时请先留空核实。"
def template():
    wb=Workbook()
    sheet=wb.active
    sheet.title="体检数据"
    sheet.append(fields)
    info=wb.create_sheet("填写说明")
    info.append(["列名","体检指标","单位或编码","说明"])
    for k in fields:
        detail=units.get(k)
        if k in options:
            start,vals=options[k]
            detail="  ".join(f"{i}={v}" for i,v in enumerate(vals.split(),start))
        info.append([k,names[k],detail,urea_help if k=="Urea" else dict(age="65至110岁，必填",BMI="可由身高体重计算",baseline_cvd="仅核实无记录时填写0").get(k,"不详留空，不填假值")])
    for ws in wb:
        ws.freeze_panes="B2"
        for cell in ws[1]:
            cell.font=Font(bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="155956")
            ws.column_dimensions[cell.column_letter].width=21 if ws==sheet else [24,32,55,38][cell.column-1]
    buf=io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def normalize(d):
    out={}
    for k in fields:
        v=d[k]
        if v is None or str(v).strip()=="":
            out[k]=None
            continue
        try:
            if isinstance(v,bool):raise ValueError
            v=float(v)
            if k in eyes:v=vision.get(v,v)
            if not math.isfinite(v):raise ValueError
            if k in options:
                base,opts=options[k]
                if v not in range(base,base+len(opts.split())):raise ValueError
            else:
                lo,hi=schema["bounds"][k]
                if not lo<=v<=hi or (k=="age" and not v.is_integer()):raise ValueError
        except (TypeError,ValueError,OverflowError):
            return None,names[k]+"取值或单位有误"
        out[k]=int(v) if v.is_integer() else v
    if not out["age"]:return None,"年龄缺失"
    if out["baseline_cvd"]!=0:return None,"已有病史或病史未核实"
    if out["systolic"] and out["diastolic"] and out["systolic"]<=out["diastolic"]:return None,"请核对血压"
    if out["BMI"] is None and out["height_cm"] and out["weight_kg"]:
        out["BMI"]=out["weight_kg"]/(out["height_cm"]/100)**2
        if not 10<=out["BMI"]<=80:return None,"请核对身高体重"
    if list(out.values()).count(None)>7:return None,"缺失超过7项"
    return out,None

def prepare(raw,excel):
    if len(raw)>5242880:raise ValueError("文件请控制在5 MB内")
    if excel:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            if sum(i.file_size for i in z.infolist())>50000000:raise ValueError("工作簿过大")
        wb=load_workbook(io.BytesIO(raw),read_only=True,data_only=False,keep_links=False)
        ws=wb.worksheets[0]
        if (ws.max_row or 0)>10001 or (ws.max_column or 0)>25:raise ValueError("请核对模板列数或拆分为每批一万条以内")
        rows=ws.values
    else:
        rows=csv.reader(io.StringIO(raw.decode("utf-8-sig")))
    head=list(next(rows,[]))
    if len(head)!=len(fields) or set(head)!=set(fields):raise ValueError("请使用下载模板的25列英文表头，不添加姓名、电话等额外字段")
    buf=io.StringIO()
    w=csv.DictWriter(buf,fieldnames=fields)
    w.writeheader()
    issues=[];count=0
    for count,row in enumerate(rows,1):
        if count>10000:raise ValueError("每批最多一万条")
        d,err=normalize(dict(zip(head,row))) if len(row)==len(head) else (None,"列数不符")
        if err:issues.append({"表格行":count+1,"需核对":err})
        else:w.writerow(d)
    if not count:raise ValueError("表格没有数据")
    return buf.getvalue().encode("utf-8-sig"),count,issues
