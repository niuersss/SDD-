"""把 Streamlit 自带的英文界面文案换成中文。

Streamlit 没有官方中文包，内置控件的英文（文件上传、右上角菜单、输入框提示、
运行状态）只能自己覆盖：
- CSS：隐藏框架的 Deploy / 页脚，并把文件上传区改成中文提示
- 内嵌 JS（同源 iframe）：用 MutationObserver 把剩余的英文文本节点、placeholder
  替换成中文，页面重跑后自动重新挂上
"""
import streamlit as st

CSS = """
<style>
/* 框架外壳：部署按钮、页脚、右上角运行状态 */
[data-testid="stDeployButton"], .stDeployButton {display: none !important;}
footer {visibility: hidden !important;}
[data-testid="stStatusWidget"] {display: none !important;}
[data-testid="InputInstructions"] {display: none !important;}

/* 文件上传区：隐藏英文说明块（图标 + "Drag and drop file here" + 大小限制），换成中文提示；
   按钮文字交给下方 JS 把 "Browse files" 译成「选择文件」 */
[data-testid="stFileUploadDropzone"] > div:not(:has(button)) {display: none !important;}
[data-testid="stFileUploadDropzone"]::before {
    content: "把文件拖到这里，或点击「选择文件」";
    display: block; margin: 0.35rem 0 0.5rem 0; font-size: 14px;
}
</style>
"""

JS = r"""
<script>
(function () {
  var doc;
  try { doc = parent.document; } catch (e) { return; }
  if (!doc || doc.__zhLocalized) { return; }
  doc.__zhLocalized = true;

  var MAP = {
    // ---- 主菜单 ----
    "Print": "打印",
    "Settings": "设置",
    "About": "关于",
    "Report a bug": "报告问题",
    "Get help": "获取帮助",
    "Record a screencast": "录制操作过程",
    "Stop recording": "停止录制",
    "Deploy": "部署",
    "Clear cache": "清除缓存",
    "Rerun": "重新运行",
    "Developer options": "开发者选项",
    "Deploy this app": "部署此应用",
    "Streamlit Cloud": "Streamlit 云端",
    "Report a Streamlit bug": "反馈 Streamlit 问题",
    "Visit Streamlit docs": "查看 Streamlit 文档",
    "Visit Streamlit forums": "访问 Streamlit 论坛",
    "Keyboard shortcuts": "键盘快捷键",
    // ---- 设置面板 ----
    "Development": "开发",
    "Run on save": "保存后自动运行",
    "Automatically updates the app when the underlying code is updated.":
      "底层代码文件保存后自动刷新应用",
    "Appearance": "外观",
    "Wide mode": "宽屏模式",
    "Turn on to make this app occupy the entire width of the screen":
      "开启后应用占满整个屏幕宽度",
    "Theme": "主题",
    "Choose app and font colors/styles": "选择应用与字体的配色、样式",
    "Use system setting": "跟随系统设置",
    "Light": "浅色",
    "Dark": "深色",
    "System": "跟随系统",
    "Edit active theme": "编辑当前主题",
    "Custom theme": "自定义主题",
    "Active theme": "当前主题",
    "Primary color": "主色",
    "Background color": "背景色",
    "Secondary background color": "次级背景色",
    "Text color": "文字颜色",
    "Font family": "字体",
    "Base font size": "基础字号",
    "Sans serif": "无衬线",
    "Serif": "衬线",
    "Monospace": "等宽",
    "Save": "保存",
    "Cancel": "取消",
    "Reset": "重置",
    // ---- 关于 ----
    "Streamlit version": "Streamlit 版本",
    "Python version": "Python 版本",
    "Browser version": "浏览器版本",
    "Made with Streamlit": "由 Streamlit 构建",
    // ---- 控件 ----
    "Always show": "始终显示",
    "Auto rerun": "自动重新运行",
    "Running...": "运行中…",
    "Running": "运行中",
    "Stop": "停止",
    "Browse files": "选择文件",
    "Drag and drop file here": "把文件拖到这里",
    "Drag and drop files here": "把文件拖到这里",
    "Press Enter to apply": "按回车生效",
    "Press Ctrl+Enter to apply": "按 Ctrl+回车生效",
    "Press ⌘+Enter to apply": "按 ⌘+回车生效",
    "No options to select.": "暂无可选项",
    "Choose an option": "请选择",
    "Clear all": "清空",
    "Remove": "移除",
    "Copy": "复制",
    "View fullscreen": "全屏查看",
    "Fullscreen": "全屏",
    "Close": "关闭",
    "Help": "帮助",
    "Show password": "显示密码",
    "Hide password": "隐藏密码",
    "Collapse sidebar": "收起侧边栏",
    "Expand sidebar": "展开侧边栏",
    "Learn more": "了解更多",
    "Dismiss": "知道了",
    "Uploaded": "已上传",
    "Browse": "浏览",
    "Select": "选择",
    "Apply": "应用"
  };
  var MAP_CI = {};
  for (var k in MAP) {
    if (Object.prototype.hasOwnProperty.call(MAP, k)) {
      MAP_CI[k.toLowerCase()] = MAP[k];
    }
  }
  var ATTRS = ["placeholder", "title", "aria-label"];

  function translateText(s) {
    var t = s.trim();
    if (!t) { return null; }
    var hit = MAP[t] || MAP_CI[t.toLowerCase()];
    if (hit) { return s.replace(t, hit); }
    if (/^Limit .* per file/.test(t)) {
      return s.replace(t, t.replace(/^Limit /, "单个文件上限 "));
    }
    return null;
  }

  function walk(root) {
    var walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    var node;
    while ((node = walker.nextNode())) {
      var out = translateText(node.nodeValue || "");
      if (out !== null) { node.nodeValue = out; }
    }
    var els = root.querySelectorAll ? root.querySelectorAll("[placeholder],[title],[aria-label]") : [];
    for (var i = 0; i < els.length; i++) {
      for (var j = 0; j < ATTRS.length; j++) {
        var v = els[i].getAttribute(ATTRS[j]);
        if (!v) { continue; }
        var nv = translateText(v);
        if (nv !== null) { els[i].setAttribute(ATTRS[j], nv); }
      }
    }
  }

  var pending = null;
  function schedule() {
    if (pending) { return; }
    pending = setTimeout(function () {
      pending = null;
      try { walk(doc.body); } catch (e) {}
    }, 120);
  }

  try {
    walk(doc.body);
    var observer = new MutationObserver(schedule);
    observer.observe(doc.body, { childList: true, subtree: true, characterData: true });
  } catch (e) {}
})();
</script>
"""


def inject() -> None:
    """在 set_page_config 之后、页面渲染最开始调用一次。"""
    st.markdown(CSS, unsafe_allow_html=True)
    # 同源 iframe：里面的脚本可以访问父页面 DOM，用来翻译框架自带的英文
    try:
        from streamlit.components.v1 import html as _component_html

        _component_html(JS, height=1, width=0, scrolling=False)
    except Exception:
        pass
