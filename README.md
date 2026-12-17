# 施工日志生成器（施工日记 / 监理日志 三步工具）

> 说明：本项目使用 AI 编程软件辅助开发。

Windows 单文件便携工具：按「三步走」从《资料日期.xlsx》台账自动推导每日工作内容，取天气后生成配套的《施工日记》与《监理日志》Word 文档，并输出 20 项核对报告。

## 三步流程

| 步骤 | 做什么 | 产出 |
|---|---|---|
| 第一步 | 识别《资料日期.xlsx》版式，推导每日工作内容 | `工作内容\工作内容_待核对.xlsx`（**需人工核对**） |
| 第二步 | 读取核对后的工作内容 + 取天气，生成两份 Word | `输出\施工日记_*.doc`、`输出\监理日志_*.doc` |
| 第三步 | 逐页核对两份日志并出报告 | `输出\核对报告.txt` |

第一步与第二步之间必须人工核对并保存工作内容表。

## 运行环境

- Windows 10/11，系统自带 .NET Framework 4.x + PowerShell 5.1
- 第二、三步需要本机安装 Microsoft Word 或 WPS Office（COM 读写 .doc）
- 第一步不依赖 Office

## 仓库结构

| 路径 | 作用 |
|---|---|
| `src/LogGenerator.cs` | C# 主程序（WinForms 外壳，内嵌 `payload.zip`） |
| `src/app.ico` | 程序图标 |
| `scripts/` | 6 个 PowerShell 母本：`工作内容.ps1`、`第二步_生成日志.ps1`、`第三步_核对日志.ps1`、`施工日记.ps1`、`监理日志.ps1`、`天气数据.ps1` |
| `模板/` | Word 模板（施工日记模板.doc、监理日志模板.doc） |
| `rebuild_payload.py` | 把 scripts / 模板 / 配置 / 缓存打包为 `src/payload.zip` |
| `compile_exe.ps1` | 一键重建 `日志生成器.exe`（先重打 payload，再 csc 编译） |
| `资料日期模板.xlsx` / `历史天气提取.xlsx` / `天气缓存.json` / `项目配置.json` | 模板、天气缓存与默认配置 |

> 不入库（见 `.gitignore`）：`dist/`、`src/payload.zip`、`*.exe`、`runtime/`、`输出/`、`工作内容/`、`工程信息.json`、`参考/`（模板重建参考数据）、`使用说明.md`（完整用户手册，随 Release 分发）、`make_delivery_zips.py` / `sync_delivery.py`（交付 zip 同步脚本）。
> `src/payload.zip` 由 `rebuild_payload.py` 从 `scripts/` 等生成。以上文件仅本机保留，不随仓库分发。

## 构建

```powershell
# 1. 重打内嵌资源 + 编译 exe（输出到上级目录）
powershell -NoProfile -ExecutionPolicy Bypass -File .\compile_exe.ps1
```

编译使用 `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe`（.NET Framework 4.x 自带）。

## 注意事项

- exe 启动时会把内嵌资源**全量释放**到 `runtime\`，改 `runtime\scripts` 无效；必须改 `scripts/` 后重建 exe。
- 只跑旧 exe 不重建，会看到「改了没生效」。
- `工程信息.json` 属本机项目资料，不随仓库分发。

## 许可

本项目采用 [MIT License](LICENSE) 开源。
