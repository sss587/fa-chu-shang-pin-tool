
import os
import re
import math
import traceback
import threading
from datetime import datetime

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


# ============================================================
# 常量
# ============================================================
BASE_COLS = [
    '公司代码', '凭证类型', '凭证编号', '行项目', '过账日期', '利润中心',
    '物料编码', '物料描述', '本币金额', '数量', '单位成本', '交货单',
    '客户编码', '客户名称', '销售订单', '销售办事处', '订单含税金额',
    '订单WBS', 'BILLING', '交货单创建人',
]
AGING_ORDER = ['3个月以下', '3-6个月', '6-12个月', '大于1年']


# ============================================================
# 工具函数
# ============================================================
def excel_roundup(x):
    """Excel ROUNDUP 行为（向远离 0 方向取整）"""
    return math.ceil(x) if x >= 0 else math.floor(x)


def norm_code(v):
    """编码归一化：去空格、去 .0、去前导0"""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except Exception:
        pass
    s = str(v).strip()
    if s.lower() in ('nan', 'none', ''):
        return ''
    if s.endswith('.0'):
        s = s[:-2]
    s = s.lstrip('0')
    return s if s else '0'


def is_related_party(code):
    """客户编码去前导 0 后为 4 位数 -> 关联方"""
    s = norm_code(code)
    return bool(s) and len(s) == 4


def to_excel_value(v):
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    try:
        if pd.isna(v):
            return None
    except Exception:
        pass
    if isinstance(v, pd.Timestamp):
        return v.to_pydatetime()
    if isinstance(v, (np.integer,)):
        return int(v)
    if isinstance(v, (np.floating,)):
        return float(v)
    return v


def find_col(df, candidates):
    cols = [str(c).strip() for c in df.columns]
    for cand in candidates:
        if cand in cols:
            return df.columns[cols.index(cand)]
    for c in df.columns:
        for cand in candidates:
            if cand in str(c):
                return c
    return None


def safe_filename(name):
    s = re.sub(r'[\\/:*?"<>|]', '_', str(name)).strip()
    return s if s else '未分配事业部'


def style_worksheet(ws, money_from_col=2, bold_total_last_row=False):
    header_fill = PatternFill('solid', fgColor='4472C4')
    header_font = Font(bold=True, color='FFFFFF', name='微软雅黑', size=10)
    body_font = Font(name='微软雅黑', size=10)
    thin = Side(style='thin', color='BFBFBF')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = body_font
            cell.border = border
            if cell.column >= money_from_col:
                cell.alignment = Alignment(horizontal='right')
                cell.number_format = '#,##0.00'
            else:
                cell.alignment = Alignment(horizontal='center')

    if bold_total_last_row and ws.max_row >= 2:
        for cell in ws[ws.max_row]:
            cell.font = Font(bold=True, name='微软雅黑', size=10)

    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        width = 12
        for c in col_cells:
            if c.value is not None:
                width = max(width, min(len(str(c.value)) * 1.8 + 4, 42))
        ws.column_dimensions[letter].width = width


def save_df_with_style(df, path, money_from_col=2, sheet_name='Sheet1'):
    with pd.ExcelWriter(path, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    wb = load_workbook(path)
    ws = wb[sheet_name]
    style_worksheet(ws, money_from_col=money_from_col, bold_total_last_row=True)
    wb.save(path)


# ============================================================
# 核心处理逻辑
# ============================================================
def run_process(template_path, detail_path, zfir_path, out_dir,
                analysis_date_str, log=print):
    analysis_date = pd.Timestamp(analysis_date_str).normalize()
    ymd = analysis_date.strftime('%Y%m%d')
    log(f"分析时点：{analysis_date.strftime('%Y-%m-%d')}  输出文件名后缀：{ymd}")

    # ---------- 1. 读取明细 ----------
    log("读取 发出商品明细 ...")
    detail_df = pd.read_excel(detail_path, sheet_name=0)
    log(f"明细行数：{len(detail_df)}")

    for c in BASE_COLS:
        if c not in detail_df.columns:
            detail_df[c] = None
    detail_df = detail_df[BASE_COLS].copy()
    detail_df['过账日期'] = pd.to_datetime(detail_df['过账日期'], errors='coerce')
    detail_df['本币金额'] = pd.to_numeric(detail_df['本币金额'], errors='coerce').fillna(0)

    # ---------- 2. 读取 zfir084 ----------
    log("读取 zfir084 ...")
    xls = pd.ExcelFile(zfir_path)
    zf_df = None
    zc1 = zc2 = zc3 = zc4 = None
    for sn in xls.sheet_names:
        tmp = xls.parse(sn, dtype=object)
        c1 = find_col(tmp, ['公司代码', '公司编码', '公司'])
        c2 = find_col(tmp, ['物料编码', '物料号'])
        c3 = find_col(tmp, ['交货单', '交货单号', '交货单编号'])
        c4 = find_col(tmp, ['客户编码', '客户编号', '客户号'])
        if all([c1, c2, c3, c4]):
            zf_df, zc1, zc2, zc3, zc4 = tmp, c1, c2, c3, c4
            log(f"zfir084 使用工作表：{sn}，行数：{len(tmp)}")
            break
    if zf_df is None:
        raise ValueError('zfir084 中未找到所需列（公司代码/物料编码/交货单/客户编码）')

    zf_keys = set(zip(
        zf_df[zc1].map(norm_code),
        zf_df[zc2].map(norm_code),
        zf_df[zc3].map(norm_code),
        zf_df[zc4].map(norm_code),
    ))

    # ---------- 3. 计算派生列 ----------
    log("计算账龄 / 事业部2 / 关联方 / 是否已清理 ...")

    def calc_age(d):
        if pd.isna(d):
            return None
        days = (analysis_date - d).days
        return excel_roundup(days / 30.0)

    def age_bucket(a):
        if a is None:
            return ''
        if a > 12:
            return '大于1年'
        if a > 6:
            return '6-12个月'
        if a > 3:
            return '3-6个月'
        return '3个月以下'

    def map_dept(x):
        if pd.isna(x):
            return ''
        s = str(x).strip()
        if s == '售后部':
            return '客户服务部'
        if s == '作业本':
            return '消费者BG'
        return s

    ages = detail_df['过账日期'].map(calc_age)
    buckets = ages.map(age_bucket)
    depts = detail_df['销售办事处'].map(map_dept)
    remarks = detail_df['客户编码'].map(lambda x: '关联方' if is_related_party(x) else '非关联方')

    detail_keys = list(zip(
        detail_df['公司代码'].map(norm_code),
        detail_df['物料编码'].map(norm_code),
        detail_df['交货单'].map(norm_code),
        detail_df['客户编码'].map(norm_code),
    ))
    cleaned = ['否' if k in zf_keys else '是' for k in detail_keys]

    result = detail_df.copy()
    result['账龄'] = ages
    result['账龄区间'] = buckets
    result['分析时点'] = analysis_date
    result['事业部2'] = depts
    result['备注'] = remarks
    result['是否已清理'] = cleaned

    matched = sum(1 for c in cleaned if c == '否')
    log(f"匹配 zfir084 成功（需清理）行数：{matched}，失败（已清理）行数：{len(cleaned) - matched}")

    # ---------- 4. 写回模板 ----------
    log("写回模板 发出商品原表 ...")
    wb = load_workbook(template_path)
    if '发出商品原表' in wb.sheetnames:
        ws = wb['发出商品原表']
    else:
        ws = wb.active

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for tup in result.itertuples(index=False):
        ws.append([to_excel_value(v) for v in tup])

    # 日期列格式
    for r in range(2, ws.max_row + 1):
        c = ws.cell(row=r, column=5)   # E 过账日期
        if c.value is not None:
            c.number_format = 'yyyy-mm-dd'
        c2 = ws.cell(row=r, column=23)  # W 分析时点
        if c2.value is not None:
            c2.number_format = 'yyyy-mm-dd'

    wb.save(template_path)
    log("模板已保存")

    # ---------- 5. 生成汇总 ----------
    active = result[result['是否已清理'] == '否'].copy()
    active['事业部2'] = active['事业部2'].fillna('未分配').replace('', '未分配')
    log(f"用于汇总（是否已清理=否）行数：{len(active)}")

    # 5.1 不区分关联方
    if len(active) == 0:
        summary1 = pd.DataFrame(columns=['事业部2'] + AGING_ORDER + ['合计'])
    else:
        s1 = pd.pivot_table(active, index='事业部2', columns='账龄区间',
                            values='本币金额', aggfunc='sum', fill_value=0)
        s1 = s1.reindex(columns=AGING_ORDER, fill_value=0)
        s1['合计'] = s1.sum(axis=1)
        s1 = s1.sort_index().reset_index()
        total = {'事业部2': '合计'}
        for c in AGING_ORDER + ['合计']:
            total[c] = s1[c].sum()
        summary1 = pd.concat([s1, pd.DataFrame([total])], ignore_index=True)

    p1 = os.path.join(out_dir, '不区分关联方汇总表.xlsx')
    save_df_with_style(summary1, p1, money_from_col=2)
    log(f"已生成：{p1}")

    # 5.2 区分关联方
    if len(active) == 0:
        summary2 = pd.DataFrame(columns=['事业部2', '关联方类别'] + AGING_ORDER + ['合计'])
    else:
        a2 = active.rename(columns={'备注': '关联方类别'})
        s2 = pd.pivot_table(a2, index=['事业部2', '关联方类别'], columns='账龄区间',
                            values='本币金额', aggfunc='sum', fill_value=0)
        s2 = s2.reindex(columns=AGING_ORDER, fill_value=0)
        s2['合计'] = s2.sum(axis=1)
        s2 = s2.reset_index()

        rows = []
        for d in sorted(a2['事业部2'].unique()):
            d_rows = s2[s2['事业部2'] == d]
            for label in ['非关联方', '关联方']:
                m = d_rows[d_rows['关联方类别'] == label]
                if len(m):
                    rows.append(m.iloc[0].to_dict())
            sub = {'事业部2': d, '关联方类别': '小计'}
            for c in AGING_ORDER + ['合计']:
                sub[c] = d_rows[c].sum()
            rows.append(sub)

        total = {'事业部2': '合计', '关联方类别': ''}
        for c in AGING_ORDER + ['合计']:
            total[c] = s2[c].sum()
        rows.append(total)

        summary2 = pd.DataFrame(rows, columns=['事业部2', '关联方类别'] + AGING_ORDER + ['合计'])

    p2 = os.path.join(out_dir, '区分关联方汇总表.xlsx')
    save_df_with_style(summary2, p2, money_from_col=3)
    log(f"已生成：{p2}")

    # ---------- 6. 按事业部拆分 ----------
    log("按事业部2 拆分明细 ...")
    dept_list = sorted(active['事业部2'].dropna().unique()) if len(active) else []
    for d in dept_list:
        sub = active[active['事业部2'] == d].copy()
        sub = sub.drop(columns=['是否已清理'], errors='ignore')
        fname = f"{safe_filename(d)}发出商品清理{ymd}.xlsx"
        fpath = os.path.join(out_dir, fname)
        with pd.ExcelWriter(fpath, engine='openpyxl') as w:
            sub.to_excel(w, sheet_name='发出商品清理', index=False)
        # 简单美化
        wb2 = load_workbook(fpath)
        ws2 = wb2['发出商品清理']
        header_fill = PatternFill('solid', fgColor='4472C4')
        header_font = Font(bold=True, color='FFFFFF', name='微软雅黑', size=10)
        for cell in ws2[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        for i, col_cells in enumerate(ws2.columns, start=1):
            w2 = 12
            for c in col_cells:
                if c.value is not None:
                    w2 = max(w2, min(len(str(c.value)) * 1.6 + 2, 40))
            ws2.column_dimensions[get_column_letter(i)].width = w2
        wb2.save(fpath)
        log(f"  已生成：{fname}  （{len(sub)} 行）")

    log(f"共生成 {len(dept_list)} 个事业部明细文件")
    return True


# ============================================================
# GUI
# ============================================================
class App:
    def __init__(self, root):
        self.root = root
        root.title("发出商品分析工具 v1.0")
        root.geometry("780x600")
        root.resizable(False, False)

        self.template_var = tk.StringVar()
        self.detail_var = tk.StringVar()
        self.zfir_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.date_var = tk.StringVar(value="2026-10-31")

        self._build_ui()

    def _build_ui(self):
        frm = ttk.Frame(self.root, padding=12)
        frm.pack(fill='both', expand=True)

        def add_row(r, label, var, browse_cmd):
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=5)
            ttk.Entry(frm, textvariable=var, width=68).grid(
                row=r, column=1, sticky='we', padx=6, pady=5)
            ttk.Button(frm, text="选择...", width=8,
                       command=browse_cmd).grid(row=r, column=2, pady=5)

        add_row(0, "① 发出商品分析模板 (.xlsx)：", self.template_var,
                lambda: self._pick_file(self.template_var, "选择 发出商品分析模板"))
        add_row(1, "② 发出商品明细 (.xlsx)：", self.detail_var,
                lambda: self._pick_file(self.detail_var, "选择 发出商品明细"))
        add_row(2, "③ zfir084 表 (.xlsx)：", self.zfir_var,
                lambda: self._pick_file(self.zfir_var, "选择 zfir084 表"))
        add_row(3, "④ 输出目录：", self.out_var, self._pick_dir)

        ttk.Label(frm, text="⑤ 分析时点 (YYYY-MM-DD)：").grid(row=4, column=0, sticky='w', pady=5)
        ttk.Entry(frm, textvariable=self.date_var, width=20).grid(
            row=4, column=1, sticky='w', padx=6, pady=5)

        self.btn_run = ttk.Button(frm, text="开始处理", command=self._run)
        self.btn_run.grid(row=5, column=1, pady=12, sticky='e')

        ttk.Label(frm, text="运行日志：").grid(row=6, column=0, sticky='w')
        self.log_box = tk.Text(frm, height=18, width=95, state='disabled', wrap='word')
        self.log_box.grid(row=7, column=0, columnspan=3, sticky='we', pady=4)
        sb = ttk.Scrollbar(frm, command=self.log_box.yview)
        sb.grid(row=7, column=3, sticky='ns')
        self.log_box.config(yscrollcommand=sb.set)

        frm.columnconfigure(1, weight=1)

    def _pick_file(self, var, title):
        p = filedialog.askopenfilename(title=title,
                                       filetypes=[("Excel 文件", "*.xlsx *.xls")])
        if p:
            var.set(p)

    def _pick_dir(self):
        p = filedialog.askdirectory(title="选择输出目录")
        if p:
            self.out_var.set(p)

    def log(self, msg):
        def _append():
            self.log_box.config(state='normal')
            self.log_box.insert('end', msg + "\n")
            self.log_box.see('end')
            self.log_box.config(state='disabled')
        self.root.after(0, _append)

    def _run(self):
        t = self.template_var.get().strip()
        d = self.detail_var.get().strip()
        z = self.zfir_var.get().strip()
        o = self.out_var.get().strip()
        ds = self.date_var.get().strip()

        if not all([t, d, z, o]):
            messagebox.showwarning("提示", "请选择全部所需文件及输出目录")
            return
        try:
            pd.Timestamp(ds)
        except Exception:
            messagebox.showerror("错误", "分析时点格式不正确，应为 YYYY-MM-DD")
            return

        self.btn_run.config(state='disabled')
        threading.Thread(target=self._worker,
                         args=(t, d, z, o, ds), daemon=True).start()

    def _worker(self, t, d, z, o, ds):
        try:
            self.log("=" * 60)
            self.log("开始处理 ...")
            run_process(t, d, z, o, ds, self.log)
            self.log("全部处理完成！")
            self.root.after(0, lambda: messagebox.showinfo(
                "完成", "处理完成！\n输出目录：" + o))
        except Exception as e:
            err = traceback.format_exc()
            self.log(err)
            self.root.after(0, lambda: messagebox.showerror(
                "出错了", f"{e}\n\n详细信息见下方日志"))
        finally:
            self.root.after(0, lambda: self.btn_run.config(state='normal'))


if __name__ == '__main__':
    root = tk.Tk()
    App(root)
    root.mainloop()
