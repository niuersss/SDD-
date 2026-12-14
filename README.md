# RPA SDD 方案设计文档一键生成助手

基于 **Streamlit + DeepSeek API + docxtpl** 的本地工具：把格式不统一的 RPA 需求文档（Word / PDF / Excel / 纯文本）转成符合规范的 **SDD（Solution Definition Document）**。
版式与质量规则整合了 `sdd-writer` skill 的沉淀（楷体+Consolas、步骤自动编号、表格主题、Visio OLE、生成前后双校验）。

## 一次生成做了什么

```
需求文件 → doc_parser（正文 + 截图锚点）
        → DeepSeek 单次 JSON Mode（SYSTEM_PROMPT 14 条硬约束）
        → content_normalizer（资产合并凭据/类型中文化/默认存储/重试次数一致）
        → preflight（ERROR 阻断导出）
        → Visio 子进程画 2.2 与 7.2（.vsdx + .png + .emf）
        → docxtpl 套模板（占位段 [[DIAGRAM_2_2]] / [[DIAGRAM_7_2]]）
        → postprocess（字体/编号/表格/图宽）
        → embed_visio_ole（Word 里双击进 Visio 可编辑）
        → update_fields.ps1 + fix_toc_font.py（目录页码与字体）
        → selfcheck（FAIL 不交付）→ 交付
```

代码分层：`app.py`（界面）→ `pipeline.py`（编排）→ `jobs.py`（线程/取消/日志）→ `sdd_engine.py`、`postprocess.py`、`visio_flowchart.py`（能力层）。

## 版式基线（postprocess.py 强制执行）

| 项 | 规则 |
|---|---|
| 正文 | 中文**楷体** 12pt、西文 **Consolas** 12pt；`Normal`/`docDefaults`/toc/列表/表格样式一起兜底，封面英文清 `w:hint` |
| 步骤 | 只加 Heading 4，靠样式自动编号（3.2.2.1…），不再手写「步骤 N：」 |
| 条目 | 每个步骤新建 `numId` + `startOverride=1`，从 1. 重新编号；自动剥掉模型手打的「1. 」 |
| 表格 | 表头跨页重复（`tblHeader`）、行不跨页（`cantSplit`）、单元格 Table Value / Body Text、居中 12pt |
| 3.2.1 入参表 | 4 列蓝表（4F81BD / C6D9F1），列宽 4.3/3.2/2.4/7.29cm；无入参时改写为「本流程由定时排班/手动触发，无接口入参。」 |
| 截图 | 按像素档位定宽 + 110 DPI 封顶（全屏 15.5 / 对话框 11 / 控件 7.5 / 图标 4.5cm），不放大不超版心 |
| 图 | 2.2 / 7.2 按行方既有 SDD 的**跨职能泳道图**画：蓝色标题条 + 2~4 条等宽泳道（真实系统名）+ 浅蓝圆角节点/菱形判断 + 直角连线带「是/否」；以 Visio OLE 嵌入（EMF 预览，双击可编辑） |
| 目录 | 导出时更新域并保存，再把目录西文改 Consolas；交付件首次打开不再弹「更新域」 |

> 表格结构沿用现有模板：Asset 表头保持 `NAME/TYPE/DESCRIPTION/VALUE`，第 6 章保持「数据来源 / 存储位置」两列。

## 正文措辞（content_normalizer.polish_wording）

| 问题 | 规则 |
|---|---|
| 「读取Asset中的DCOM网关_管理员密码」 | 去掉「Asset中的」与资产前缀，正文只留业务对象名：「输入管理员密码」 |
| 每条动作都挂「失败时重试N次」 | 输入、读取资产类纯动作不写重试；每个步骤最多 2 处重试表述，全文 ≤ 步骤数+2 |
| 重试保留在哪些条目 | 启动程序、等待页面/窗口加载、点击登录或提交、下载与结果校验 |

> 提示词里同步写了这三条（规则 6b/6c、规则 15），清洗只是兜底；两者都会在日志里报出条数，便于核对。

## 质量闸门

- **preflight.py**（生成前）：流程名、步骤数与条目数、截图引用是否真实存在、各章表格是否为空、Asset 前缀与类型。`ERROR` 直接中止，不产出半成品。
- **content_normalizer.py**（生成后）：`账号+密码` 合并为一条**凭据**、资产名「流程名_中文名」、类型中文化、`重试次数` 取整并同步异常表、数据文件存储路径给默认值、孤图挂末步。
- **selfcheck.py**（渲染后）：批注残留、目录域与更新标记、正文字体、图片超版心、表头重复、行不跨页。`FAIL` 时前端锁定下载按钮。
- **审校清单**：日志 < 2 条/步、异常 < 步骤数+1、数据文件名过长、「待确认」> 2 处等，只提示不阻断。

## 关键稳健性处理

1. **可停止**：`pipeline` 在后台线程执行，`Job` 持有 cancel 事件与「关闭 http 客户端 / 终止 Visio 子进程」回调。
2. **防卡死**：Visio 走子进程（150s 超时强杀）；DeepSeek 90s 超时；取消时清理本次截图/图片/docx。
3. **截断自愈**：`finish_reason=length` 时自动把 `max_tokens` 翻倍重试一次，仍截断则给出可操作结论。
4. **模板自愈**：启动时若模板缺少 3.2.1 入参信息或图占位符，`repair_template.py` 自动补齐（幂等）。
5. **模板可换**：仍支持上传自定义 .docx 模板；`templates/sdd_template.docx` 由 `convert_user_template.py` 从既有 SDD 转换而来。
6. **上传按内容识别格式**（`doc_parser.detect_kind`）：不信任扩展名——老版 `.doc`（OLE2 头 `D0 CF 11 E0`）和 `.rtf` 会用本机 Word 自动转成 `.docx` 再解析；`.docx` 改名/损坏/加密时给出中文提示而不是原始堆栈。临时文件每次用唯一文件名，避免多标签页互相覆盖。

## 运行

```bash
python -m pip install -r requirements.txt   # 需要 Microsoft Word + Visio（OLE 与目录更新）
python -m streamlit run app.py
```

启动后打开 `http://localhost:8501`，左侧填 DeepSeek API Key（或设环境变量 `DEEPSEEK_API_KEY`）。

## 分享给同事（本机服务 + 公网隧道）

本工具依赖本机 **Microsoft Word + Visio**，无法部署到普通云平台，只能在本机运行后开一个公网入口：

1. 双击 `tools\下载cloudflared.bat`，把 cloudflared 下载到 `bin\`（只需一次）
2. 双击 `分享启动.bat`
3. 等窗口里出现 `https://xxxx.trycloudflare.com`，把链接发给同事

注意：
- 服务只监听 `127.0.0.1:8501`，公网流量走 Cloudflare 隧道；同事无需安装任何东西
- 你的电脑和这个窗口必须保持开着，关掉窗口即断开分享
- 免费隧道每次重启链接都会变
- 页面本身没有登录校验，拿到链接的人都能用，会消耗本机配置里的 DeepSeek 额度

## 目录

- `templates/sdd_template.docx`：docxtpl 模板（封面/目录/页眉/样式 + 各章 Jinja 循环 + 图占位段）
- `postprocess.py`：排版后处理（字体/编号/表格/图宽/批注）
- `ui_zh.py`：界面中文化（CSS 隐藏框架外壳 + 同源 iframe 里的 JS 翻译菜单/控件英文，重跑自动重挂）
- `content_normalizer.py`、`preflight.py`：数据规范化与结构预检
- `embed_visio_ole.py`：把 .vsdx 作为 OLE 对象嵌入 docx
- `selfcheck.py`：生成后确定性自检
- `scripts/`：`update_fields.ps1`、`fix_toc_font.py`、`docx2pdf.ps1`、`pdf2png.py`、`slim_media.py`、`check_ole.ps1`、`clean_orphans.ps1`
- `workspace_tmp/verify_run.py`：离线端到端联调脚本（不调 API，用固定样例跑完整链路）
