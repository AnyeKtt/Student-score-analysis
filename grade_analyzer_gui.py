# -*- coding: utf-8 -*-
"""
学生成绩可视化分析系统 —— 图形界面版
功能：选择/上传成绩单（Excel、CSV）或手动粘贴成绩数据，自动识别字段，
      计算统计指标并生成对应图表，支持保存图片与导出统计报表。
"""
import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

import analyzer_core as core

# 高 DPI 屏幕下界面更清晰
try:
    from ctypes import windll
    windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass


class GradeAnalyzerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('学生成绩可视化分析系统')
        self.geometry('1280x800')
        self.minsize(1080, 680)

        self.raw_df = None
        self.clean_df = None
        self.info = {}
        self.fig = None
        self.chart_items = []      # [(kind, label)]
        self.students = []         # [(label, sid)]

        self._build_ui()

        # 启动后先弹出数据来源选择窗口，选定后再进入主界面
        self.after(80, self.show_welcome)

    # ---------------- 界面 ----------------
    def _build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use('vista')
        except Exception:
            pass

        # 顶部工具区
        top = ttk.Frame(self, padding=(10, 8, 10, 4))
        top.pack(side='top', fill='x')

        ttk.Button(top, text='选择成绩文件', command=self.open_file).pack(side='left')
        ttk.Button(top, text='手动录入数据', command=self.open_manual).pack(side='left', padx=(8, 0))
        ttk.Button(top, text='载入示例数据', command=self.load_sample).pack(side='left', padx=(8, 0))

        self.file_label = ttk.Label(top, text='未载入数据', foreground='#666666')
        self.file_label.pack(side='left', padx=(12, 0))

        # 第二行：图表控制
        ctrl = ttk.Frame(self, padding=(10, 4, 10, 6))
        ctrl.pack(side='top', fill='x')

        ttk.Label(ctrl, text='图表类型：').pack(side='left')
        self.chart_var = tk.StringVar()
        self.chart_combo = ttk.Combobox(ctrl, textvariable=self.chart_var, state='readonly', width=28)
        self.chart_combo.pack(side='left')
        self.chart_combo.bind('<<ComboboxSelected>>', lambda e: self.render_chart())

        ttk.Label(ctrl, text='学生：').pack(side='left', padx=(16, 0))
        self.student_var = tk.StringVar()
        self.student_combo = ttk.Combobox(ctrl, textvariable=self.student_var, state='disabled', width=30)
        self.student_combo.pack(side='left')

        ttk.Button(ctrl, text='生成图表', command=self.render_chart).pack(side='left', padx=(16, 0))
        ttk.Button(ctrl, text='保存图片', command=self.save_png).pack(side='left', padx=(8, 0))
        ttk.Button(ctrl, text='导出统计报表', command=self.export_report).pack(side='left', padx=(8, 0))

        # 主体：左预览 / 右图表
        paned = ttk.Panedwindow(self, orient='horizontal')
        paned.pack(side='top', fill='both', expand=True, padx=10, pady=(0, 10))

        left = ttk.LabelFrame(paned, text='数据预览', padding=6)
        paned.add(left, weight=1)

        tree_wrap = ttk.Frame(left)
        tree_wrap.pack(fill='both', expand=True)
        self.tree = ttk.Treeview(tree_wrap, show='headings', height=18)
        vsb = ttk.Scrollbar(tree_wrap, orient='vertical', command=self.tree.yview)
        hsb = ttk.Scrollbar(tree_wrap, orient='horizontal', command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')
        tree_wrap.rowconfigure(0, weight=1)
        tree_wrap.columnconfigure(0, weight=1)

        self.stat_text = tk.Text(left, height=9, wrap='word', relief='flat',
                                 background='#FAFAFA', font=('微软雅黑', 9))
        self.stat_text.pack(fill='x', pady=(8, 0))
        self.stat_text.insert('1.0', '载入成绩数据后，这里显示统计结果。')
        self.stat_text.configure(state='disabled')

        right = ttk.LabelFrame(paned, text='可视化图表', padding=6)
        paned.add(right, weight=3)
        self.chart_frame = ttk.Frame(right)
        self.chart_frame.pack(fill='both', expand=True)
        self.after(120, lambda: self._set_sash(paned))

    # ---------------- 启动引导 ----------------
    def show_welcome(self):
        """启动时先选择数据来源：导入成绩单 / 手动输入 / 示例数据。"""
        welcome = tk.Toplevel(self)
        welcome.title('学生成绩可视化分析系统')
        welcome.configure(bg='white')
        welcome.resizable(False, False)

        w, h = 780, 470
        x = (welcome.winfo_screenwidth() - w) // 2
        y = (welcome.winfo_screenheight() - h) // 3
        welcome.geometry(f'{w}x{h}+{x}+{y}')

        tk.Label(welcome, text='学生成绩可视化分析系统', font=('微软雅黑', 20, 'bold'),
                 bg='white', fg='#1F3A5F').pack(pady=(28, 6))
        tk.Label(welcome, text='请选择成绩数据的来源，选定后即可生成统计图表与分析结论',
                 font=('微软雅黑', 10), bg='white', fg='#666666').pack()

        cards = tk.Frame(welcome, bg='white')
        cards.pack(pady=24)

        def enter(action):
            welcome.destroy()
            self.deiconify()
            self.lift()
            self.after(40, action)

        def make_card(title, desc, action):
            box = tk.Frame(cards, bg='#F5F8FC', highlightbackground='#D7E3F4',
                           highlightthickness=1, width=226, height=236)
            box.pack(side='left', padx=9)
            box.pack_propagate(False)
            tk.Label(box, text=title, font=('微软雅黑', 13, 'bold'), bg='#F5F8FC',
                     fg='#1F3A5F').pack(pady=(26, 8))
            tk.Label(box, text=desc, font=('微软雅黑', 9), bg='#F5F8FC', fg='#555555',
                     wraplength=190, justify='left', anchor='w', height=5).pack(fill='x', padx=16)
            ttk.Button(box, text='选择', width=14,
                       command=lambda: enter(action)).pack(side='bottom', pady=16)

        make_card('导入成绩单',
                  '选择 Excel 或 CSV 成绩文件，自动识别学号、姓名、班级、课程与各项成绩。',
                  self.open_file)
        make_card('手动输入数据',
                  '直接输入或粘贴成绩记录，每行一条；缺少总评成绩时自动按平时、期末补算。',
                  self.open_manual)
        make_card('示例数据体验',
                  '使用内置的 90 名学生、5 门课程示例成绩，快速查看各类图表的分析效果。',
                  self.load_sample)

        tk.Label(welcome, text='进入主界面后，仍可通过顶部按钮随时更换数据来源',
                 font=('微软雅黑', 9), bg='white', fg='#888888').pack(side='bottom', pady=16)

        def close_all():
            welcome.destroy()
            self.destroy()

        welcome.protocol('WM_DELETE_WINDOW', close_all)
        self.withdraw()
        welcome.grab_set()
        welcome.focus_force()

    def _set_sash(self, paned):
        try:
            paned.sashpos(0, 665)
        except Exception:
            pass

    # ---------------- 数据载入 ----------------
    def open_file(self):
        path = filedialog.askopenfilename(
            title='选择成绩单',
            filetypes=[('成绩表格', '*.xlsx *.xls *.csv *.txt'), ('所有文件', '*.*')]
        )
        if not path:
            return
        try:
            df = core.load_data(path)
        except Exception as exc:
            messagebox.showerror('读取失败', str(exc))
            return
        if df.empty:
            messagebox.showwarning('提示', '文件内容为空，请检查后重试')
            return
        self.file_label.configure(text=f'已载入：{os.path.basename(path)}（{len(df)} 行）')
        self.apply_data(df)

    def open_manual(self):
        win = tk.Toplevel(self)
        win.title('手动录入成绩数据')
        win.geometry('620x460')
        win.transient(self)

        ttk.Label(win, text='每行一条记录，用逗号 / 制表符 / 空格分隔。首行可写列名（也可省略，按下面顺序对应）：',
                  wraplength=580).pack(anchor='w', padx=10, pady=(10, 2))
        ttk.Label(win, text='学号, 姓名, 班级, 课程, 平时成绩, 期末成绩',
                  foreground='#0066CC').pack(anchor='w', padx=10)

        text = tk.Text(win, height=18, font=('Consolas', 10))
        text.pack(fill='both', expand=True, padx=10, pady=8)
        text.insert('1.0',
                    '学号,姓名,班级,课程,平时成绩,期末成绩\n'
                    '2023001,张三,计应3241班,计算机应用技术,85,78\n'
                    '2023002,李四,计应3241班,计算机应用技术,72,65\n')

        def confirm():
            content = text.get('1.0', 'end')
            df = self._parse_manual(content)
            if df is None:
                return
            win.destroy()
            self.file_label.configure(text=f'手动录入（{len(df)} 条记录）')
            self.apply_data(df)

        bar = ttk.Frame(win)
        bar.pack(fill='x', padx=10, pady=(0, 10))
        ttk.Button(bar, text='载入数据', command=confirm).pack(side='right')
        ttk.Button(bar, text='取消', command=win.destroy).pack(side='right', padx=(0, 8))

    def _parse_manual(self, content):
        import pandas as pd
        lines = [ln.strip() for ln in content.strip().splitlines() if ln.strip()]
        if len(lines) < 2:
            messagebox.showwarning('提示', '至少需要一行列名（可省略）和一行数据', parent=self)
            return None
        split = lambda s: [x.strip() for x in s.replace('\t', ',').replace('；', ',').replace(';', ',').split(',')]
        rows = [split(ln) for ln in lines]

        has_header = any(k in ''.join(rows[0]) for k in ('学号', '姓名', '班级', '课程', '平时', '期末', '成绩'))
        header = rows[0] if has_header else ['学号', '姓名', '班级', '课程', '平时成绩', '期末成绩']
        body = rows[1:] if has_header else rows

        ncol = max(len(r) for r in body)
        if len(header) < ncol:
            header += ['列%d' % (i + 1) for i in range(len(header), ncol)]
        body = [r + [''] * (ncol - len(r)) for r in body]
        df = pd.DataFrame(body, columns=header[:ncol])
        return df

    def load_sample(self):
        import numpy as np
        import pandas as pd
        rng = np.random.default_rng(2026)
        courses = ['计算机应用技术', '大数据', '计算机网络', '前端设计', '信息安全']
        classes = ['计应3241班', '计应3242班', '计应3243班']
        rows = []
        for i in range(1, 91):
            sid = f'2023{i:04d}'
            name = f'学生{i:03d}'
            cls = classes[i % 3]
            bias = {'计应3241班': 4, '计应3242班': 0, '计应3243班': -3}[cls]
            for c in courses:
                u = float(np.clip(rng.normal(78 + bias, 9), 40, 100))
                f = float(np.clip(rng.normal(72 + bias, 13), 30, 100))
                rows.append([sid, name, cls, c, round(u, 1), round(f, 1), round(u * .3 + f * .7, 1)])
        df = pd.DataFrame(rows, columns=['学号', '姓名', '班级', '课程', '平时成绩', '期末成绩', '总评成绩'])
        self.file_label.configure(text=f'示例数据（{len(df)} 条记录）')
        self.apply_data(df)

    # ---------------- 分析流程 ----------------
    def apply_data(self, df):
        try:
            self.raw_df = df
            self.clean_df, self.info = core.prepare(df)
        except Exception as exc:
            messagebox.showerror('数据解析失败', str(exc))
            return

        self.clean_df = self.clean_df.reset_index(drop=True)
        self.refresh_preview()
        self.refresh_stats()
        self.refresh_chart_options()
        self.render_chart()

    def refresh_preview(self):
        df = self.clean_df
        cols = [c for c in ('学号', '姓名', '班级', '课程', '平时成绩', '期末成绩', '总评成绩') if c in df.columns]
        widths = {'学号': 95, '姓名': 72, '班级': 100, '课程': 118,
                  '平时成绩': 78, '期末成绩': 78, '总评成绩': 88}
        self.tree.delete(*self.tree.get_children())
        self.tree['columns'] = cols
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=widths.get(c, 90), minwidth=60, anchor='center', stretch=False)
        for _, row in df.head(300).iterrows():
            vals = []
            for c in cols:
                v = row[c]
                if c == '总评成绩':
                    vals.append(f'{v:.1f}')
                elif c in ('平时成绩', '期末成绩'):
                    vals.append('' if pd_isna(v) else f'{float(v):.1f}')
                else:
                    vals.append('' if pd_isna(v) else str(v))
            self.tree.insert('', 'end', values=vals)

    def refresh_stats(self):
        df = self.clean_df
        s = core.summarize(df)
        lines = ['【总体统计】']
        lines.append(f"记录 {s['有效记录数']} 条，学生 {s['学生人数']} 人，"
                     f"平均分 {s['平均分']}，最高 {s['最高分']}，最低 {s['最低分']}，标准差 {s['标准差']}")
        lines.append(f"及格率 {s['及格率']}%，优秀率 {s['优秀率']}%")

        if '课程' in df.columns:
            c = core.course_summary(df)
            lines.append('')
            lines.append('【课程平均分】' + '；'.join(f'{i} {v}' for i, v in c['平均分'].items()))
        if '班级' in df.columns:
            cl = core.class_summary(df)
            lines.append('【班级平均分】' + '；'.join(f'{i} {v}' for i, v in cl['平均分'].items()))
        if self.info.get('notes'):
            lines.append('')
            lines.append('【处理说明】' + '；'.join(self.info['notes']))

        self.stat_text.configure(state='normal')
        self.stat_text.delete('1.0', 'end')
        self.stat_text.insert('1.0', '\n'.join(lines))
        self.stat_text.configure(state='disabled')

    def refresh_chart_options(self):
        self.chart_items = core.available_charts(self.clean_df)
        labels = [lb for _, lb in self.chart_items]
        self.chart_combo['values'] = labels
        if labels:
            self.chart_combo.current(0)

        self.students = core.student_list(self.clean_df)
        self.student_combo['values'] = [lb for lb, _ in self.students]
        if self.students:
            self.student_combo.current(0)

    # ---------------- 绘图与导出 ----------------
    def _current_kind(self):
        idx = self.chart_combo.current()
        if idx < 0 or not self.chart_items:
            return None
        return self.chart_items[idx][0]

    def render_chart(self):
        kind = self._current_kind()
        if not kind or self.clean_df is None:
            return
        student = None
        if kind == 'radar':
            idx = self.student_combo.current()
            if idx >= 0 and self.students:
                student = self.students[idx][1]
            self.student_combo.configure(state='readonly')
        else:
            self.student_combo.configure(state='disabled')

        try:
            fig = core.make_figure(kind, self.clean_df, student=student)
        except Exception as exc:
            messagebox.showerror('绘图失败', str(exc))
            return
        self.fig = fig

        # 让图表尺寸自适应右侧显示区域，避免坐标轴标签被裁切
        self._fit_figure(fig)

        for w in self.chart_frame.winfo_children():
            w.destroy()
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        toolbar = NavigationToolbar2Tk(canvas, self.chart_frame, pack_toolbar=False)
        toolbar.update()
        toolbar.pack(side='bottom', fill='x')
        canvas.get_tk_widget().pack(side='top', fill='both', expand=True)

        # 首次渲染时容器尺寸可能尚未确定，延迟再校正一次
        self.after(80, lambda: self._fit_late(fig, canvas))

    def _fit_figure(self, fig):
        try:
            w = self.chart_frame.winfo_width()
            h = self.chart_frame.winfo_height()
            if w <= 240 or h <= 240:
                return
            is_polar = any(getattr(a, 'name', '') == 'polar' for a in fig.axes)
            # 固定 dpi 为 100，让画布像素与控件像素一一对应，避免图画超出控件被裁切
            fig.set_dpi(100)
            fig.set_size_inches(max(w - 24, 260) / 100, max(h - 90, 200) / 100)
            if is_polar:
                # 极坐标雷达图的课程标签在轴外，需单独留边距，否则右侧文字会被裁掉
                fig.subplots_adjust(left=0.20, right=0.80, top=0.87, bottom=0.13)
            else:
                # 留出底部空间，避免横轴标题被工具栏遮挡或裁切
                fig.tight_layout(pad=2.0)
        except Exception:
            pass

    def _fit_late(self, fig, canvas):
        try:
            self._fit_figure(fig)
            canvas.draw()
        except Exception:
            pass

    def save_png(self):
        if self.fig is None:
            messagebox.showinfo('提示', '请先生成图表')
            return
        default = core.CHART_LABELS.get(self._current_kind(), 'chart') + '.png'
        path = filedialog.asksaveasfilename(title='保存图表', defaultextension='.png',
                                            initialfile=default,
                                            filetypes=[('PNG 图片', '*.png'), ('JPEG 图片', '*.jpg')])
        if not path:
            return
        try:
            self.fig.savefig(path, dpi=200, bbox_inches='tight', facecolor='white')
            messagebox.showinfo('已保存', f'图片已保存到：\n{path}')
        except Exception as exc:
            messagebox.showerror('保存失败', str(exc))

    def export_report(self):
        if self.clean_df is None:
            messagebox.showinfo('提示', '请先载入数据')
            return
        path = filedialog.asksaveasfilename(title='导出统计报表', defaultextension='.xlsx',
                                            initialfile='成绩统计报表.xlsx',
                                            filetypes=[('Excel 工作簿', '*.xlsx')])
        if not path:
            return
        try:
            core.export_stats(self.clean_df, path)
            messagebox.showinfo('已导出', f'统计报表已保存到：\n{path}')
        except Exception as exc:
            messagebox.showerror('导出失败', str(exc))


def pd_isna(v):
    try:
        return v != v  # NaN 自身不等于自身
    except Exception:
        return False


if __name__ == '__main__':
    app = GradeAnalyzerApp()
    app.mainloop()
