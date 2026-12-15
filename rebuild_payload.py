# -*- coding: utf-8 -*-
# 重建 exe 内嵌资源包 src\payload.zip（路径全部相对本文件所在目录，可在任何盘符运行）
import zipfile, os
BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "src", "payload.zip")
TMP = OUT + ".new"
mapping = {
    "scripts/工作内容.ps1": os.path.join(BASE, "scripts", "工作内容.ps1"),
    "scripts/第二步_生成日志.ps1": os.path.join(BASE, "scripts", "第二步_生成日志.ps1"),
    "scripts/第三步_核对日志.ps1": os.path.join(BASE, "scripts", "第三步_核对日志.ps1"),
    "scripts/天气数据.ps1": os.path.join(BASE, "scripts", "天气数据.ps1"),
    "scripts/施工日记.ps1": os.path.join(BASE, "scripts", "施工日记.ps1"),
    "scripts/监理日志.ps1": os.path.join(BASE, "scripts", "监理日志.ps1"),
    "模板/施工日记模板.doc": os.path.join(BASE, "模板", "施工日记模板.doc"),
    "模板/监理日志模板.doc": os.path.join(BASE, "模板", "监理日志模板.doc"),
    "历史天气提取.xlsx": os.path.join(BASE, "历史天气提取.xlsx"),
    "天气缓存.json": os.path.join(BASE, "天气缓存.json"),
    "项目配置.json": os.path.join(BASE, "项目配置.json"),
    "资料日期模板.xlsx": os.path.join(BASE, "资料日期模板.xlsx"),
}
with zipfile.ZipFile(TMP, "w", zipfile.ZIP_DEFLATED) as z:
    for name, src in mapping.items():
        z.write(src, name)
os.replace(TMP, OUT)
with zipfile.ZipFile(OUT) as z:
    for i in z.infolist():
        print(i.filename, i.file_size)
print("payload size", os.path.getsize(OUT))
