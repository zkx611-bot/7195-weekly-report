"""7195 Weekly Report 的私有 Streamlit Cloud 入口。"""
from base64 import b64encode
from decimal import Decimal, ROUND_HALF_UP
from html import escape
from io import BytesIO

import streamlit as st

from report_generator import (
    REPORT_TITLE, REPORT_VERSION, ReportError, build_workbook, parse_report, polo_sales_gap, summarize,
)


def _new_upload():
    st.session_state.upload_revision = st.session_state.get("upload_revision", 0) + 1
    for key in ("parsed_file", "download"):
        st.session_state.pop(key, None)


def _upload():
    uploaded = st.file_uploader("选择或拖入原始 Excel 文件（.xlsx）", type=["xlsx"],
                                on_change=_new_upload, key="source_file")
    if uploaded is None:
        return None
    if "parsed_file" not in st.session_state:
        try:
            st.session_state.parsed_file = parse_report(BytesIO(uploaded.getvalue()))
        except ReportError as error:
            st.session_state.parsed_file = str(error)
    report = st.session_state.parsed_file
    if isinstance(report, str):
        st.error(f"导入失败。{report}")
        return None
    st.success("原始报表校验通过")
    st.text(uploaded.name)
    st.caption(f"识别到 {len(report.employees)} 位员工、{len(report.details)} 条商品明细。")
    return report


def _period(report, revision):
    st.header("报表周期")
    st.caption("日期仅用于 Excel 报表标题和文件名，不会重新筛选原始销售明细。")
    left, right = st.columns(2)
    start = left.date_input("开始日期", report.start_date, key=f"start-{revision}",
                            format="YYYY-MM-DD")
    end = right.date_input("结束日期", report.end_date, key=f"end-{revision}",
                           format="YYYY-MM-DD")
    if start is None or end is None:
        st.info("请选择开始日期和结束日期。")
    elif start > end:
        st.error("结束日期不能早于开始日期。")
    else:
        return start, end
    return None


def _clear_exclusions(keys):
    for key in keys:
        st.session_state[key] = False


def _employee_selection(report, revision):
    st.header("员工筛选")
    st.caption("勾选需要排除的员工。每次导入时默认保留全部员工。")
    keys = [f"exclude-{revision}-{employee.number}" for employee in report.employees]
    count = st.empty()
    st.button("全部保留", on_click=_clear_exclusions, args=(keys,))
    excluded = []
    with st.expander("选择要排除的员工", expanded=True):
        columns = st.columns(3)
        for i, (employee, key) in enumerate(zip(report.employees, keys)):
            if columns[i % len(columns)].checkbox(f"{employee.name} · {employee.number}", key=key):
                excluded.append(employee.number)
    count.write(f"保留 **{len(keys) - len(excluded)}** 人 · 排除 **{len(excluded)}** 人")
    return tuple(excluded)


def _money(value):
    if value is None:
        return "—"
    return f"¥{value.quantize(Decimal('1'), rounding=ROUND_HALF_UP):,}"


def _quantity(value):
    return format(value, ",f").rstrip("0").rstrip(".") if value % 1 else f"{value:,.0f}"


def _preview(report, excluded):
    st.header("销售预览")
    summaries = summarize(report, excluded)
    for panel, summary in zip(st.columns(3), summaries):
        with panel.container(border=True):
            st.subheader(summary.name)
            st.metric("销售金额", _money(summary.total.amount))
            st.caption(f"数量  {_quantity(summary.total.quantity)} 件　·　AUR  {_money(summary.total.aur)}")
    with st.expander("员工销售排名", expanded=True):
        for tab, summary in zip(st.tabs([s.name for s in summaries]), summaries):
            with tab:
                if not summary.rows:
                    st.info("当前筛选下没有适用的 PO 销售。")
                    continue
                rows = [
                    {"排名": i, "SA": result.employee.name, "员工编号": result.employee.number,
                     "数量": _quantity(result.sales.quantity), "销售金额": _money(result.sales.amount),
                     "AUR": _money(result.sales.aur)}
                    for i, result in enumerate(summary.rows, 1)
                ]
                st.dataframe(rows, hide_index=True, width="stretch")
    anomalies = [detail for detail in report.details if detail.sales.flags]
    remaining = sum(detail.employee.number not in excluded for detail in anomalies)
    gap = polo_sales_gap(summaries)
    st.caption(f"异常明细 {len(anomalies)} 条，当前保留员工有 {remaining} 条。原值保留，详见 Excel 的 Data Check。")
    st.caption(f"WTD 含男女装范围之外的其他部门 PO（如 HM）。"
               f"当前差额为 {_quantity(gap.quantity)} 件、¥{gap.amount:,.2f}。")


def _ranking_hidden_first_names():
    try:
        names = st.secrets["RANKING_HIDDEN_FIRST_NAMES"]
    except (FileNotFoundError, KeyError):
        return None
    if not isinstance(names, list) or not names or any(
        not isinstance(name, str) or len(name.split()) != 1 for name in names
    ):
        return None
    return frozenset(name.strip().casefold() for name in names)


def _download_in_browser(filename, data):
    # Only the current Streamlit session receives the file bytes. No shared media URL
    # is registered for the workbook. The HTML contains an escaped filename and base64.
    payload = b64encode(data).decode("ascii")
    st.html(
        f"""
        <button type="button" id="report-download" data-filename="{escape(filename, quote=True)}"
          data-workbook="{payload}" style="font:inherit;color:inherit;background:transparent;
          border:1px solid currentColor;border-radius:0.5rem;padding:0.25rem 0.75rem;
          min-height:2.5rem;cursor:pointer">下载 Excel 周报</button>
        <script>
        (() => {{
          const button = document.getElementById("report-download");
          button.onclick = () => {{
            const bytes = Uint8Array.from(atob(button.dataset.workbook), n => n.charCodeAt(0));
            const file = new Blob([bytes], {{
              type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            }});
            const url = URL.createObjectURL(file);
            const link = document.createElement("a");
            link.href = url;
            link.download = button.dataset.filename;
            document.body.append(link);
            link.click();
            link.remove();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
          }};
        }})();
        </script>
        """,
        unsafe_allow_javascript=True,
    )


def _export(report, revision, excluded, period, hidden_first_names):
    st.header("生成和下载")
    signature = (revision, excluded, period, hidden_first_names)
    saved = st.session_state.get("download")
    if saved and saved[0] != signature:
        st.session_state.pop("download", None)
        saved = None
    all_excluded = len(excluded) == len(report.employees)
    if all_excluded:
        st.warning("所有员工都已排除。请至少保留一名员工。")
    if st.button("生成 Excel 周报", type="primary", disabled=all_excluded or period is None):
        buffer = BytesIO()
        try:
            build_workbook(report, excluded, period=period,
                           ranking_hidden_first_names=hidden_first_names).save(buffer)
        except (ReportError, OSError) as error:
            st.error(f"生成失败。{error}")
            return
        filename = f"7195_Weekly_Report_V{REPORT_VERSION}_{period[0].isoformat()}_{period[1].isoformat()}.xlsx"
        saved = (signature, filename, buffer.getvalue())
        st.session_state.download = saved
    if saved:
        _download_in_browser(saved[1], saved[2])
        st.caption("打开 Excel 后，在 PO Weekly Report 的 OTO 栏手动填写金额。")


def main():
    st.set_page_config(page_title=REPORT_TITLE, layout="wide")
    st.set_option("client.toolbarMode", "minimal")
    st.title(REPORT_TITLE)
    st.markdown("销售周报自动生成工具")
    hidden_first_names = _ranking_hidden_first_names()
    if hidden_first_names is None:
        st.error("请联系管理员，在 Streamlit Secrets 中设置排名名单规则。")
        st.stop()
    st.header("导入原始报表")
    report = _upload()
    if report is None:
        return
    revision = st.session_state.get("upload_revision", 0)
    period = _period(report, revision)
    excluded = _employee_selection(report, revision)
    _preview(report, excluded)
    _export(report, revision, excluded, period, hidden_first_names)


if __name__ == "__main__":
    main()
