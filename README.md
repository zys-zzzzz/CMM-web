# 心有灵析

将 app.py、forms.py、schema.json、transfer.py、requirements.txt 放在同一目录。使用 Python 3.12，执行 pip install -r requirements.txt 和 streamlit run app.py。Streamlit Cloud 的入口选 app.py。建议使用独立分支或新仓库，启用私有访问。当前网页没有实现医务人员身份认证，入口选择仅作功能导航。

## 百炼

发布 Agent 2.0，挂载 bijie-cvd-assessment 与网页配套的 cvd65-three-year（含 scripts/web_batch.py），替换为网页系统提示词，启用 bash、read、write、download_file，关闭文件预解析。绑定 PDF 指南知识库。群体请求包含临时签名，避免对包含清单和个人健康信息的请求执行全文知识检索。线上发布前检查工具调用轨迹。上传同名技能可能影响其他引用它的应用。请先使用合成数据测试。

## Streamlit Secrets

仅在部署平台私有设置填写。已暴露的密钥应更换。网页不需要旧的 MCP 配置。

    BAILIAN_APP_ID = "新应用ID"
    DASHSCOPE_API_KEY = "新密钥"
    OSS_BUCKET = "cmm-screen"
    OSS_ENDPOINT = "https://oss-cn-beijing.aliyuncs.com"
    OSS_ACCESS_KEY_ID = "受限账号ID"
    OSS_ACCESS_KEY_SECRET = "受限账号密钥"

按需增加 DASHSCOPE_WORKSPACE_ID。个人和咨询仅需百炼配置。批量需要私有北京 OSS，按 cmm-input/ 前缀限制权限并设置自动清理。签名15分钟后失效，原对象仍须按保留策略清理。更改桶名须同步更新 app.py 与三年技能 web_batch.py 的主机限制。

## 测试与限制

仅使用合成样例完成验证后再评估上线条件。请先核对训练数据与当地检验单位及编码，尤其是血糖、血脂、肌酐和尿素。三年预测仅适用于基线明确无心血管疾病记录者，来自回顾性体检记录，未作独立外部验证。群体上传要求首张工作表为模板格式，若存在不适用行则先提示修正或移出，避免结果与表格行号错位。批量接口依赖百炼返回约定 JSON 和真实下载链接。网页检查汇总一致性，未独立验证百炼生成的自然语言和链接内容，必须以脚本执行记录和导出文件复核。
