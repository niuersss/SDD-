# RPA SDD 方案设计文档一键生成助手

基于 **Streamlit + DeepSeek API + docxtpl** 构建的轻量级本地工具，用于将格式不统一的 RPA 需求文档（Word / PDF / Excel / 纯文本）一键转化为符合规范的 **SDD（Solution Definition Document）**。

## 核心省 Token 设计
1. **本地预处理瘦身**（`doc_parser.py`）：自动剔除 PDD 模板中的固定说明废话与空行，支持字符硬上限截断。
2. **截图零 Token 传递**：从 `.docx` 中本地提取截图并生成 `[截图:img_xx.png]` 锚点，不传图片给模型，最后由 `docxtpl` 精准插回 SDD 对应步骤。
3. **静态章节零 Token**：SDD 中的第 1 章（介绍/名词解释）、版本维护策略、第 8 章（标准假设与风险）全部固化在 `templates/sdd_template.docx` 中。
4. **单次 JSON Mode 调用 + 前缀缓存**：固定精简 `SYSTEM_PROMPT`，单次请求完成全部动态章节推理，并实时统计缓存命中与预估费用。

## 快速启动
```bash
python -m pip install -r requirements.txt
python -m streamlit run app.py
```
启动后在浏览器打开 `http://localhost:8501`，在左侧填入 DeepSeek API Key（或提前设置环境变量 `DEEPSEEK_API_KEY`）即可使用。
