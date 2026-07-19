#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
网盟周报 Streamlit 网页版
不修改 网盟周报.py，通过 import 复用同一套计算逻辑。
"""

from __future__ import annotations

import importlib.util
import sys
import tempfile
import traceback
from pathlib import Path

import pandas as pd
import streamlit as st

CORE_PATH = Path(__file__).resolve().parent / "网盟周报.py"


@st.cache_resource
def load_weekly_core():
    if not CORE_PATH.is_file():
        raise FileNotFoundError(f"找不到核心脚本：{CORE_PATH}")
    spec = importlib.util.spec_from_file_location("wm_weekly_core", CORE_PATH)
    if spec is None or spec.loader is None:
        raise ImportError("无法加载网盟周报.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules["wm_weekly_core"] = module
    spec.loader.exec_module(module)
    return module


def main() -> None:
    st.set_page_config(
        page_title="网盟广告周报",
        page_icon="📊",
        layout="wide",
    )

    st.title("网盟广告数据周报")
    st.caption("上传 Excel 数据文件，一键生成周报。无需安装 Python 命令行操作。")

    with st.sidebar:
        st.header("使用说明")
        st.markdown(
            """
1. 上传 `.xlsx` 数据文件  
2. 选择数据所在的 Sheet  
3. 点击 **生成周报**  
4. 预览结论并下载 `周报输出.xlsx`

**必备字段**：`Time`, `Advertiser`, `Affiliate`, `Offer ID`, `Adv Offer ID`, `App ID`, `GEO`, `Total Revenue`, `Total Profit`
            """
        )
        st.divider()
        st.markdown("计算逻辑与 `网盟周报.py` 完全一致。")

    uploaded = st.file_uploader("上传周报数据（.xlsx）", type=["xlsx"])

    sheet_name = None
    if uploaded is not None:
        try:
            xl = pd.ExcelFile(uploaded, engine="openpyxl")
            sheet_names = xl.sheet_names
            default_idx = 0
            for i, name in enumerate(sheet_names):
                if name.lower() in ("sheet1", "sum"):
                    default_idx = i
                    break
            sheet_name = st.selectbox("选择数据 Sheet", sheet_names, index=default_idx)
        except ImportError:
            st.error(
                "缺少 openpyxl 库，无法读取 .xlsx。"
                "请执行 `pip3 install openpyxl` 后重启；"
                "Streamlit Cloud 部署需在仓库放 requirements.txt 并包含 openpyxl。"
            )
        except Exception as e:
            st.error(f"无法读取 Excel：{e}")
            return

    generate = st.button("生成周报", type="primary", disabled=uploaded is None)

    if not generate:
        if uploaded is None:
            st.info("请先上传 Excel 文件。")
        return

    if uploaded is None or sheet_name is None:
        st.warning("请先上传文件并选择 Sheet。")
        return

    with st.spinner("正在分析数据，请稍候…"):
        try:
            core = load_weekly_core()
            with tempfile.TemporaryDirectory() as tmp:
                input_path = Path(tmp) / "input.xlsx"
                output_path = Path(tmp) / "周报输出.xlsx"
                input_path.write_bytes(uploaded.getvalue())

                core.run(str(input_path), str(output_path), sheet=sheet_name)
                output_bytes = output_path.read_bytes()
                previews = {
                    sn: pd.read_excel(output_path, sheet_name=sn)
                    for sn in [
                        "2_整体结论",
                        "4_预算变动表",
                        "5_广告主分析",
                        "6_下游Affiliate",
                        "7_Top10日均利润",
                        "8_四周流水下滑",
                    ]
                }

            st.success("周报生成成功！")

            overall = previews["2_整体结论"]
            if "结论" in overall.columns and len(overall) > 0:
                st.subheader("整体结论")
                st.write(overall["结论"].iloc[0])

            tabs = st.tabs(
                [
                    "预算变动",
                    "广告主",
                    "下游 Affiliate",
                    "Top10",
                    "四周下滑",
                ]
            )
            preview_map = [
                ("4_预算变动表", tabs[0]),
                ("5_广告主分析", tabs[1]),
                ("6_下游Affiliate", tabs[2]),
                ("7_Top10日均利润", tabs[3]),
                ("8_四周流水下滑", tabs[4]),
            ]
            for sn, tab in preview_map:
                with tab:
                    df = previews[sn]
                    st.caption(f"{sn} · 共 {len(df)} 行")
                    st.dataframe(df, use_container_width=True, height=400)

            st.download_button(
                label="下载周报输出.xlsx",
                data=output_bytes,
                file_name="周报输出.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )

        except Exception as e:
            st.error(f"生成失败：{e}")
            with st.expander("查看错误详情"):
                st.code(traceback.format_exc())


if __name__ == "__main__":
    main()
