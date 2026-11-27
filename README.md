# 文献摘录台 · WoS Literature Desk

一个面向中文科研用户的 Windows 桌面工具。输入筛选条件，生成一行 Web of Science 主题检索式，然后导入带摘要的文献表格，用 DeepSeek 逐篇筛选、摘录指标，并导出带原文证据的 Excel 工作簿。

## 从源码运行

需要 Python 3.10 或更新版本及 Tk。以下命令在仓库目录的 Windows PowerShell 中运行。

```powershell
py -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe app.py
```

打开界面后填入自己的 DeepSeek API Key，也可以用环境变量 `DEEPSEEK_API_KEY` 提供。生成检索式、自动筛选和翻译会使用该密钥调用 DeepSeek API。

## 筛选一批文献

1. 填写纳入和排除条件。如果已有题录表，可以直接导入。需要检索时，先生成单行英文 `TS=(...)` 检索式，复制到 Web of Science 高级检索的 Query Builder，检索后导出含摘要的记录。
2. 点击「导入 Excel / CSV…」。支持混选 CSV、TSV、制表符 TXT 和 Excel（`.xlsx`、`.xls`、`.xlsm`）。Excel 可选择多张工作表。每篇文献一行，提供摘要列，以及题名、DOI 或入藏号中的至少一列。常用表头如 `Article Title / Abstract`、`TI / AB` 或「题名 / 摘要」会自动匹配。导入时会去重并保留来源。
3. 可选的摘录指标每行写一个，例如“测试温度”“循环次数”“容量保持率”。若某个数值决定是否纳入，请将阈值写进筛选条件。
4. 点击「开始 / 续跑」。记录分为「符合」「待复核」「不符合」，结果逐篇保存。缺少摘要的记录放入「待复核」。中途可以暂停、续跑或导出已保存的结果。
5. 在「文献与结果」中，点击最左侧 `#` 列可添加或取消星标。右键可人工改判或单篇重试。双击记录可核对判断依据，或按需翻译题名和摘要并对照阅读。
6. 导出 Excel 后，在「符合文献」和「待复核」查看筛选结果，在「指标明细」查看原始值、单位、工况和摘要引文。「全部记录」同时保留人工判定和自动状态。

**核对数据时**，可从指标行回看原句，再根据来源列定位到原始 CSV 记录或 Excel 工作表行号。引文匹配成功表示能在输入文本中定位这段文字，指标归属和数值含义仍需结合上下文判断。

## 数据与隐私

任务、题录、译文、星标和人工判定保存在应用目录的 `任务数据/` 中，API Key 仅用于当前会话。生成检索式时发送筛选条件，自动筛选时发送当前篇的题录、摘要、条件和指标，翻译时发送所选篇的题名和摘要。API 服务由 DeepSeek 提供，使用费用由调用者的账户承担。

导出的工作簿包含源文件路径。对外分享工作簿前，可以先检查来源列。备份或迁移任务时，关闭程序并复制整个 `任务数据/` 目录。

## 构建 Windows 可执行文件

在 Windows 上，从同一虚拟环境运行以下命令。生成的程序位于 `dist/`。

```powershell
.\.venv\Scripts\python.exe -m pip install pyinstaller
.\.venv\Scripts\python.exe -m PyInstaller --onefile --windowed --name 文献摘录台 app.py
```

## 许可证

本仓库的应用源码与文档使用 MIT 许可证。第三方运行依赖分别遵循各自的许可证。详见 [LICENSE](LICENSE)。
