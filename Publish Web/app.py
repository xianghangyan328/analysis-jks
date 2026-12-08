# -*- coding: utf-8 -*-
"""
AI Analysis 业务门户 — Streamlit 统一入口
============================================
板块：利润预处理 · 利润BI看板 · 付款条件 · 撤场回款 · 2年欠费分析
"""

import streamlit as st
import os, sys, glob, subprocess, datetime, zipfile, io, shutil, json
from pathlib import Path
from collections import defaultdict

# ============================================================
# 页面配置
# ============================================================
st.set_page_config(
    page_title="AI Analysis 业务门户",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ============================================================
# 路径常量
# ============================================================
WORKSPACE  = Path(r"C:\Users\admin\CodeBuddy\AI Analysis")
DATA_ROOT  = Path(r"D:\sandbox\analysis")

# ============================================================
# 板块定义
# ============================================================
MODULES = {
    "home": {
        "icon": "🏠", "title": "首页概览",
        "desc": "所有分析板块的统一入口，提供脚本运行、文件上传/下载。",
    },
    "profit_preprocess": {
        "icon": "📦", "title": "利润预处理",
        "desc": "立项台账转化 → 文件搬运 → 待撤场匹配 → 数据翻译 → 归档",
        "work_dir": WORKSPACE / "translateFiles",
        "scripts": {
            "Step 0: 立项台账转化":     "transform_ledger.py",
            "Step 1: 文件搬运":          "move_files.py",
            "Step 2: 待撤场台账匹配立项": "match_debt_to_project.py",
            "Step 3: 数据翻译":          "data_translate.py",
        },
        "data_zones": {
            "📥 上传区（翻译输入）":    DATA_ROOT / "profit" / "translation" / "datasource",
            "📤 下载区（翻译输出）":    DATA_ROOT / "profit" / "translation" / "output",
            "📤 下载区（翻译日志）":    DATA_ROOT / "profit" / "translation" / "logs",
        },
        "docs": (
            "**执行顺序**: Step 0 → Step 1 → Step 2 → Step 3 → 归档\n\n"
            "- Step 0: 按模板格式整理立项台账列名\n"
            "- Step 1: 把立项台账和待撤场台账拷贝到 translation 目录\n"
            '- Step 2: 在立项台账中标记「待撤场」项目（紫色/蓝色标记）\n'
            "- Step 3: 4个数据源文件的6个 sheet 匹配立项台账 → 追加项目状态/进场时间/撤场时间 → 输出到 output/"
        ),
    },
    "profit_bi": {
        "icon": "📈", "title": "利润BI看板",
        "desc": "从利润分析 Excel 提取数据，生成 BI 仪表盘 JSON 数据。",
        "work_dir": WORKSPACE / "profit",
        "scripts": {
            "导出 BI 数据": "export_bi_data.py",
        },
        "data_zones": {
            "📤 下载区（BI数据）":      WORKSPACE / "profit",
            "📤 下载区（利润测试数据）":   DATA_ROOT / "profit" / "test",
            "📤 下载区（利润源数据）":    DATA_ROOT / "profit" / "data",
        },
        "docs": (
            "**生成 BI 仪表盘数据**\n\n"
            "- 读取 `据项目状态分析表.xlsx`（双层表头）\n"
            "- 提取类型/状态/时间/区域及各指标去年/今年值\n"
            "- 输出 `bi_data.json` → 配合 `bi_dashboard.html` 可视化"
        ),
    },
    "payment_term": {
        "icon": "💳", "title": "付款条件翻译",
        "desc": "解析规则模板 → 从数据源筛选汇总 → 回填黄色单元格 → 合并计算。",
        "work_dir": WORKSPACE / "payment term",
        "scripts": {
            "翻译去年数据":   "payment_translate_lastyear.py",
            "翻译今年数据":   "payment_translate_thisyear.py",
            "合并计算":       "payment_translate_combine.py",
        },
        "data_zones": {
            "📥 上传区（规则模板）":   DATA_ROOT / "paymentTerm" / "rules",
            "📥 上传区（纯数据）":     DATA_ROOT / "paymentTerm" / "puredata",
            "📤 下载区（输出结果）":   DATA_ROOT / "paymentTerm" / "output",
        },
        "docs": (
            '**去年/今年翻译**: 读取规则模板 → 解析黄色单元格规则「数据表：{file}\\n{col}列筛选{val}，取{col}列汇总」 → 从数据源筛选汇总 → 回填\n\n'
            "**合并计算**: 综合去年+今年数据 → 差额 → 利润调整 → 合计行 → combine_result.xlsx"
        ),
    },
    "payment_collection": {
        "icon": "💰", "title": "撤场项目回款分析",
        "desc": "筛选撤场项目 → 清理欠费 → 填充基础信息 → 逐月计算回款金额。",
        "work_dir": WORKSPACE / "payment collection",
        "scripts": {
            "Step 1: 复制数据源":         "step1_copy_datasource.py",
            "Step 2: 筛选撤场项目":        "step2_filter_withdrawn.py",
            "Step 2.5: 清理欠费(清稿)":    "step2_5_clean_arrears.py",
            "Step 3-1: 填充基础信息":      "step3_fill_basic_info.py",
            "Step 3-2/3-3: 计算回款":     "step3_compute_month.py",
            "对比工具: AI vs 人工":        "compare_ai_manual.py",
        },
        "data_zones": {
            "📤 下载区（数据源）":   DATA_ROOT / "payment collection" / "datasource",
            "📤 下载区（对比结果）": DATA_ROOT / "payment collection" / "check",
        },
        "docs": (
            "**执行顺序**: Step 1 → Step 2 → Step 2.5 → Step 3-1 → Step 3-2/3-3\n\n"
            "- Step 1: 复制欠费明细 + 立项台账到 datasource\n"
            '- Step 2: 筛选撤场项目（「更新后项目状态」=已撤场）\n'
            "- Step 2.5: filter.txt 中项目清稿（模糊匹配删除）\n"
            "- Step 3-1: 填写基础信息（序号/项目名称/编码/区域/权属/团队）\n"
            "- Step 3-2/3-3: 计算 8 列欠费数据（小业主/大业主/示范区/总欠费/回款等）"
        ),
    },
    "two_year_ooc": {
        "icon": "📅", "title": "2年以上欠费分析",
        "desc": "13步全流水线：数据复制 → 预处理 → MySQL导入 → 汇总回填 → 导出汇总。",
        "work_dir": WORKSPACE / "2year ooc",
        "scripts": {
            "运行全流水线(13步)": "run_pipeline.py",
        },
        "data_zones": {
            "📤 下载区（根目录）":   DATA_ROOT / "2year ooc",
            "📤 下载区（原始数据）":  DATA_ROOT / "2year ooc" / "data",
            "📤 下载区（导入准备）":  DATA_ROOT / "2year ooc" / "to database",
        },
        "docs": (
            "**13步全流水线**: 使用 `run_pipeline.py` 一键执行或 `--start N` 从指定步骤开始\n\n"
            "1. 复制原始表 → 2. 追加小区楼栋列 → 3. 提取sheet → 4-5. MySQL导入\n"
            "6. ★核心★ techthisyear汇总回填2yearooc（截止本月欠费）→ 7-9. 同比导入\n"
            "10. ★核心★ techlastyear汇总回填同比 → 11-12. 导出xlsx → 13. 6列求和汇总"
        ),
    },
}

# ============================================================
# CSS 美化
# ============================================================
def inject_css():
    st.markdown("""
    <style>
    /* 整体暗色主题 */
    .stApp { background-color: #0d1117; }
    .main .block-container { padding-top: 1rem; }
    h1, h2, h3, h4 { color: #e6edf3; }
    p, li, label, span { color: #c9d1d9; }

    /* 卡片 */
    .module-card {
        background: #161b22; border: 1px solid #30363d; border-radius: 12px;
        padding: 24px; margin-bottom: 16px;
    }
    .module-card h3 { color: #58a6ff; margin-bottom: 8px; }
    .module-card p  { color: #8b949e; font-size: 14px; }

    /* 按钮 */
    div.stButton > button {
        background: #238636 !important; color: #fff !important;
        border: 1px solid #2ea043 !important; border-radius: 8px !important;
        font-weight: 600 !important; transition: 0.2s;
    }
    div.stButton > button:hover { background: #2ea043 !important; }

    div.stDownloadButton > button {
        background: #1f6feb !important; color: #fff !important;
        border: 1px solid #388bfd !important; border-radius: 8px !important;
        font-weight: 600 !important;
    }
    div.stDownloadButton > button:hover { background: #388bfd !important; }

    /* Expander */
    .streamlit-expanderHeader {
        background: #161b22 !important; border-radius: 8px !important;
        color: #e6edf3 !important; font-weight: 600 !important;
    }

    /* 提示框 */
    .info-box { background: #1a2332; border-left: 4px solid #58a6ff; border-radius: 6px; padding: 12px 16px; margin: 12px 0; }
    .success-box { background: #1a2e22; border-left: 4px solid #3fb950; border-radius: 6px; padding: 12px 16px; margin: 12px 0; }
    .warn-box { background: #2e2615; border-left: 4px solid #d29922; border-radius: 6px; padding: 12px 16px; margin: 12px 0; }

    /* 标签 */
    .tag { display: inline-block; padding: 2px 10px; border-radius: 12px; font-size: 12px; font-weight: 600; margin: 2px; }
    .tag-blue  { background: #1f6feb33; color: #58a6ff; }
    .tag-green { background: #23863633; color: #3fb950; }
    .tag-orange { background: #d2992233; color: #d29922; }

    /* 文件列表 */
    .file-item { padding: 6px 12px; border-bottom: 1px solid #21262d; display: flex; justify-content: space-between; align-items: center; }
    .file-item:hover { background: #161b22; }
    .file-name { color: #e6edf3; font-family: "Consolas", monospace; }
    .file-size { color: #8b949e; font-size: 12px; }

    /* 隐藏 footer */
    footer { visibility: hidden; }
    #MainMenu { visibility: hidden; }

    /* 表格 */
    .stDataFrame { border: 1px solid #30363d !important; border-radius: 8px !important; }
    </style>
    """, unsafe_allow_html=True)

# ============================================================
# 通用工具
# ============================================================
def get_python():
    return sys.executable

def run_script(work_dir, script_name, extra_args=None):
    """运行脚本，返回 (ok, stdout, stderr)"""
    sp = Path(work_dir) / script_name
    if not sp.exists():
        return False, "", f"脚本不存在: {sp}"
    cmd = [get_python(), str(sp)]
    if extra_args:
        cmd.extend(extra_args)
    try:
        r = subprocess.run(cmd, cwd=str(work_dir), capture_output=True,
                           text=True, timeout=7200, encoding="utf-8", errors="replace")
        return r.returncode == 0, r.stdout, r.stderr
    except subprocess.TimeoutExpired:
        return False, "", "⏰ 脚本运行超时（>2小时）"
    except Exception as e:
        return False, "", str(e)

def format_size(n):
    for unit in ("B","KB","MB","GB"):
        if n < 1024:
            return f"{n:.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"

def list_files_recursive(root, pattern="*"):
    """列出目录下所有文件（递归），返回 [(相对路径, 大小, 修改时间), ...]"""
    p = Path(root)
    if not p.exists():
        return []
    files = []
    for f in sorted(p.rglob(pattern)):
        if f.is_file():
            rel = f.relative_to(p)
            files.append((str(rel), f.stat().st_size, datetime.datetime.fromtimestamp(f.stat().st_mtime)))
    return files

def make_zip_of_dir(dir_path):
    """将目录打包成内存 ZIP"""
    buf = io.BytesIO()
    root = Path(dir_path)
    if not root.exists():
        return buf
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for f in sorted(root.rglob("*")):
            if f.is_file():
                zf.write(f, f.relative_to(root))
    buf.seek(0)
    return buf

def make_zip_of_files(file_paths, arc_names=None):
    """将多个文件打包成内存 ZIP"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, fp in enumerate(file_paths):
            if Path(fp).exists():
                arc = arc_names[i] if arc_names else Path(fp).name
                zf.write(fp, arc)
    buf.seek(0)
    return buf

# ============================================================
# 通用组件
# ============================================================

def render_file_download_section(zone_label, zone_path):
    """渲染一个文件下载区域：文件列表 + 单个下载 + 批量打包"""
    path = Path(zone_path)
    files = list_files_recursive(path)
    st.markdown(f"<div class='info-box'><b>{zone_label}</b>: <code>{path}</code> — {len(files)} 个文件</div>", unsafe_allow_html=True)
    if not files:
        st.info("目录为空或不存在")
        return

    with st.expander(f"查看文件列表 ({len(files)} 个)", expanded=False):
        cols = st.columns([4, 1, 1.5, 1.5])
        cols[0].markdown("**文件名**")
        cols[1].markdown("**大小**")
        cols[2].markdown("**修改时间**")
        cols[3].markdown("**下载**")
        for rel, size, mtime in files:
            c1, c2, c3, c4 = st.columns([4, 1, 1.5, 1.5])
            c1.markdown(f"<span class='file-name'>{rel}</span>", unsafe_allow_html=True)
            c2.markdown(f"<span class='file-size'>{format_size(size)}</span>", unsafe_allow_html=True)
            c3.caption(mtime.strftime("%m-%d %H:%M"))
            full = path / rel
            try:
                with open(full, "rb") as fb:
                    c4.download_button("⬇", fb.read(), file_name=rel, key=f"dl_{zone_label}_{rel}_{mtime.timestamp()}")
            except Exception:
                c4.caption("—")

    # 批量打包下载
    if len(files) > 1 and st.button(f"📦 打包下载全部 {len(files)} 个文件", key=f"zip_{zone_label}"):
        zip_data = make_zip_of_dir(path)
        st.download_button("📥 点击下载 ZIP", zip_data, file_name=f"{Path(zone_label).name}_全部文件.zip",
                           key=f"dlzip_{zone_label}", use_container_width=True)


def render_file_upload_section(zone_label, zone_path):
    """渲染文件上传区域"""
    path = Path(zone_path)
    path.mkdir(parents=True, exist_ok=True)
    st.markdown(f"<div class='warn-box'><b>{zone_label}</b>: <code>{path}</code></div>", unsafe_allow_html=True)

    # 显示已有文件
    existing = list(path.glob("*"))
    if existing:
        st.caption(f"已有 {len(existing)} 个文件:")
        for f in existing:
            if f.is_file():
                sz = format_size(f.stat().st_size)
                st.caption(f"  📄 {f.name} ({sz})")

    uploaded = st.file_uploader("上传文件到此目录", accept_multiple_files=True,
                                key=f"upload_{zone_label}", label_visibility="collapsed")
    if uploaded:
        for uf in uploaded:
            dest = path / uf.name
            with open(dest, "wb") as f:
                f.write(uf.getbuffer())
            st.success(f"✅ 已保存: {uf.name}")


def render_script_runner(work_dir, scripts_dict):
    """渲染脚本运行面板"""
    st.markdown("### 🚀 运行脚本")
    for label, script_name in scripts_dict.items():
        with st.expander(f"▶ {label}  ({script_name})", expanded=False):
            extra = st.text_input("额外参数（可选，留空即可）", key=f"args_{label}", placeholder="如: --dry-run")
            args_list = extra.strip().split() if extra.strip() else None
            if st.button(f"🚀 运行 {label}", key=f"run_{label}", use_container_width=True):
                with st.spinner(f"正在运行 {script_name} ..."):
                    ok, stdout, stderr = run_script(work_dir, script_name, args_list)
                if ok:
                    st.success(f"✅ {label} 运行成功！")
                else:
                    st.error(f"❌ {label} 运行失败")
                if stdout:
                    with st.expander("📄 标准输出", expanded=False):
                        st.code(stdout[-5000:], language="text")
                if stderr:
                    with st.expander("⚠️ 错误输出", expanded=(not ok)):
                        st.code(stderr[-5000:], language="text")


def render_code_viewer(work_dir):
    """渲染代码查看面板"""
    st.markdown("### 📝 代码查看")
    py_files = sorted(Path(work_dir).glob("*.py"))
    if not py_files:
        st.info("该目录无 Python 脚本")
        return
    selected = st.selectbox("选择脚本查看", [f.name for f in py_files], key=f"code_{work_dir.name}")
    if selected:
        code_path = Path(work_dir) / selected
        with open(code_path, "r", encoding="utf-8", errors="replace") as f:
            content = f.read()
        st.code(content, language="python", line_numbers=True)


# ============================================================
# 页面: 首页概览
# ============================================================
def page_home():
    st.title("🏠 AI Analysis 业务门户")
    st.markdown("一站式管理所有财务分析脚本流水线 — 运行、上传、下载、查看代码。")
    st.markdown("---")

    # 服务状态
    cols = st.columns(4)
    checks = {
        "Python 环境": get_python(),
        "Streamlit 版本": st.__version__,
        "工作区": str(WORKSPACE),
        "数据盘 D": str(DATA_ROOT),
    }
    for i, (k, v) in enumerate(checks.items()):
        exists = Path(v).exists() if ":" in v and "\\" in v else True
        icon = "✅" if exists else "❌"
        cols[i].metric(k, f"{icon} {v}"[:40])

    st.markdown("---")

    # 板块卡片
    st.markdown("## 📋 分析板块")
    card_cols = st.columns(3)
    module_list = [m for m in MODULES.items() if m[0] != "home"]
    for i, (key, mod) in enumerate(module_list):
        with card_cols[i % 3]:
            st.markdown(f"""
            <div class="module-card">
                <h3>{mod['icon']} {mod['title']}</h3>
                <p>{mod['desc']}</p>
                <p style="font-size:13px;color:#8b949e;">脚本目录: <code>{mod.get('work_dir', '—')}</code></p>
            </div>
            """, unsafe_allow_html=True)

    # 快速入口
    st.markdown("---")
    st.markdown("## ⚡ 快速操作")
    qc1, qc2, qc3 = st.columns(3)
    with qc1:
        if st.button("📦 利润预处理 → Step 0", use_container_width=True):
            st.switch_page("pages/1_📦_利润预处理.py") if False else st.success("请在左侧菜单进入对应板块操作")
    with qc2:
        if st.button("💰 撤场回款 → Step 1", use_container_width=True):
            st.success("请在左侧菜单进入对应板块操作")
    with qc3:
        if st.button("📅 2年欠费 → 全流水线", use_container_width=True):
            st.success("请在左侧菜单进入对应板块操作")


# ============================================================
# 通用板块页面
# ============================================================
def page_module(key):
    mod = MODULES[key]
    st.title(f"{mod['icon']} {mod['title']}")
    st.markdown(f"*{mod['desc']}*")
    st.markdown("---")

    tab1, tab2, tab3, tab4 = st.tabs(["📖 操作文档", "🚀 运行脚本", "📁 文件管理", "📝 查看代码"])

    with tab1:
        st.markdown(mod.get("docs", "暂无文档"))

    with tab2:
        work_dir = mod.get("work_dir")
        scripts = mod.get("scripts", {})
        if work_dir and scripts:
            render_script_runner(work_dir, scripts)
        else:
            st.info("无可用脚本")

    with tab3:
        st.markdown("## 📁 文件上传 & 下载")
        data_zones = mod.get("data_zones", {})
        for zone_label, zone_path in data_zones.items():
            st.markdown("---")
            if "上传" in zone_label:
                render_file_upload_section(zone_label, zone_path)
            else:
                render_file_download_section(zone_label, zone_path)

    with tab4:
        work_dir = mod.get("work_dir")
        if work_dir:
            render_code_viewer(work_dir)
        else:
            st.info("无代码目录")


# ============================================================
# 主入口
# ============================================================
def main():
    inject_css()

    # 侧边栏导航
    with st.sidebar:
        st.markdown("""
        <div style="text-align:center;padding:12px 0;">
            <h2 style="color:#58a6ff;">📊 AI Analysis</h2>
            <p style="color:#8b949e;font-size:13px;">业务门户 v1.0</p>
        </div>
        """, unsafe_allow_html=True)
        st.markdown("---")

        nav = st.radio(
            "导航",
            options=[k for k in MODULES.keys()],
            format_func=lambda k: f"{MODULES[k]['icon']}  {MODULES[k]['title']}",
            label_visibility="collapsed",
        )

        st.markdown("---")
        st.markdown(f"<p style='font-size:12px;color:#484f58;text-align:center;'>Python: {sys.version.split()[0]}<br>Streamlit: {st.__version__}<br>工作区: {WORKSPACE.name}</p>", unsafe_allow_html=True)

    # 渲染页面
    if nav == "home":
        page_home()
    elif nav in MODULES:
        page_module(nav)

    # 底部
    st.markdown("---")
    st.caption(f"AI Analysis 业务门户 · {datetime.datetime.now().strftime('%Y-%m-%d %H:%M')} · 仅供内网使用")


if __name__ == "__main__":
    main()
