# -*- coding: utf-8 -*-
"""
成绩数据智能识别与分析核心模块
- 自动识别表格中的学号、姓名、班级、课程、平时/期末/总评成绩等字段
- 兼容列名不规范的 Excel / CSV 成绩单
- 数据清洗、统计计算、多类型图表生成（返回 matplotlib Figure，供 GUI 或脚本复用）
"""
import os
import re
import unicodedata
import numpy as np
import pandas as pd
import matplotlib
matplotlib.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False
from matplotlib.figure import Figure

SEG_ORDER = ['不及格(0-59)', '及格(60-69)', '中等(70-79)', '良好(80-89)', '优秀(90-100)']
SEG_COLORS = ['#E45756', '#F58518', '#F2CF5B', '#54A24B', '#4C78A8']
MAIN_COLOR = '#4C78A8'

# 字段同义词库：按“精确匹配 → 包含匹配”的优先级识别列名
FIELD_PATTERNS = {
    '学号': ['学号', '学籍号', '学生编号', '编号', 'id', 'studentid', '序号'],
    '姓名': ['姓名', '名字', '学生姓名', 'name', '学生'],
    '班级': ['班级', '班别', '行政班', '所属班级', '所在班级', 'class', '班'],
    '课程': ['课程', '科目', '课程名称', '课程名', 'subject', '学科'],
    '平时成绩': ['平时成绩', '平时分', '平时', '作业成绩', '过程成绩', '过程分', '考勤成绩'],
    '期末成绩': ['期末成绩', '期末分', '期末', '考试成绩', '卷面成绩', '卷面分', '笔试成绩'],
    '总评成绩': ['总评成绩', '总评', '总成绩', '总分', '最终成绩', '综合成绩', '成绩'],
}

CHART_LABELS = {
    'hist': '成绩分数段分布直方图',
    'pie': '成绩等级占比饼图',
    'course_bar': '各课程平均分对比柱状图',
    'class_stack': '各班级分数段分布堆叠图',
    'scatter': '平时成绩与期末成绩散点图',
    'heatmap': '课程与分数段人数热力图',
    'radar': '学生各课程成绩雷达图',
}


def _norm(s):
    """列名归一化：全角转半角、去空白与标点、转小写。"""
    s = unicodedata.normalize('NFKC', str(s))
    s = re.sub(r'[\s\(\)（）\[\]【】:：、,，.。]', '', s)
    return s.lower()


def detect_columns(df):
    """
    自动识别标准字段对应的实际列名。
    返回 {'学号': '实际列名' or None, ...}
    """
    mapping = {}
    used = set()
    norm_map = {c: _norm(c) for c in df.columns}

    # 第一轮：精确匹配
    for field, pats in FIELD_PATTERNS.items():
        for col, nc in norm_map.items():
            if col in used:
                continue
            if nc in pats:
                mapping[field] = col
                used.add(col)
                break

    # 第二轮：包含匹配（避免“成绩”误抢“平时成绩”，被占用的列不再参与）
    for field, pats in FIELD_PATTERNS.items():
        if field in mapping:
            continue
        for col, nc in norm_map.items():
            if col in used:
                continue
            if any(len(p) >= 2 and (p in nc or (nc in p and len(nc) >= 2)) for p in pats):
                mapping[field] = col
                used.add(col)
                break

    for field in FIELD_PATTERNS:
        mapping.setdefault(field, None)
    return mapping


def load_data(path):
    """读取 Excel / CSV 成绩单，自动尝试常见编码。"""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.xlsm'):
        df = pd.read_excel(path, engine='openpyxl')
    elif ext == '.xls':
        try:
            df = pd.read_excel(path)
        except Exception as exc:
            raise ValueError('旧版 .xls 文件需要 xlrd 支持，请用 Excel 另存为 .xlsx 后再上传') from exc
    elif ext in ('.csv', '.txt'):
        df = None
        last_err = None
        for enc in ('utf-8-sig', 'utf-8', 'gbk', 'gb18030'):
            try:
                df = pd.read_csv(path, encoding=enc)
                break
            except Exception as exc:  # 编码不匹配时换下一种
                last_err = exc
        if df is None:
            raise ValueError(f'CSV 读取失败：{last_err}')
    else:
        raise ValueError('仅支持 .xlsx / .xls / .csv 格式的成绩单')

    df.columns = [str(c).strip() for c in df.columns]
    return df.dropna(how='all')


def prepare(df, mapping=None, weight=(0.3, 0.7), calc_total=True):
    """
    按识别结果重命名列、补算总评成绩、清洗数据并划分分数段。
    返回 (清洗后的 DataFrame, 说明信息 dict)
    """
    mapping = mapping or detect_columns(df)
    d = df.copy()
    rename = {v: k for k, v in mapping.items() if v and v in d.columns}
    d = d.rename(columns=rename)

    info = {'fields': {k: v for k, v in mapping.items() if v}, 'notes': []}

    # 数值化
    for f in ('平时成绩', '期末成绩', '总评成绩'):
        if f in d.columns:
            d[f] = pd.to_numeric(d[f], errors='coerce')

    # 总评成绩：缺失时按权重补算，或退化为期末成绩
    if '总评成绩' not in d.columns or d['总评成绩'].isna().all():
        if '平时成绩' in d.columns and '期末成绩' in d.columns and calc_total:
            d['总评成绩'] = (d['平时成绩'].fillna(d['期末成绩']) * weight[0]
                            + d['期末成绩'].fillna(d['平时成绩']) * weight[1]).round(1)
            info['notes'].append(f'未找到总评成绩列，按平时 {int(weight[0]*100)}% + 期末 {int(weight[1]*100)}% 自动计算')
        elif '期末成绩' in d.columns:
            d['总评成绩'] = d['期末成绩']
            info['notes'].append('未找到总评成绩列，以期末成绩作为总评成绩')
        else:
            numeric_cols = [c for c in d.columns
                            if c not in ('学号', '姓名', '班级', '课程')
                            and pd.to_numeric(d[c], errors='coerce').notna().mean() > 0.5]
            if not numeric_cols:
                raise ValueError('表格中未找到可用的成绩数据列，请检查成绩单内容')
            src = numeric_cols[0]
            d['总评成绩'] = pd.to_numeric(d[src], errors='coerce')
            info['notes'].append(f'未识别到成绩字段，已将数值列“{src}”作为成绩使用')
    else:
        # 补齐个别缺失的总评值
        if '平时成绩' in d.columns and '期末成绩' in d.columns:
            fill = (d['平时成绩'] * weight[0] + d['期末成绩'] * weight[1]).round(1)
            d['总评成绩'] = d['总评成绩'].fillna(fill)

    # 清洗：去重、剔除无效成绩、截断越界值
    before = len(d)
    d = d.drop_duplicates()
    dup = before - len(d)
    d = d.dropna(subset=['总评成绩'])
    if len(d) == 0:
        raise ValueError('清洗后没有有效成绩记录，请检查文件内容')
    d['总评成绩'] = d['总评成绩'].clip(0, 100)
    for f in ('平时成绩', '期末成绩'):
        if f in d.columns:
            d[f] = d[f].clip(0, 100)

    d['分数段'] = pd.cut(d['总评成绩'], bins=[0, 60, 70, 80, 90, 100],
                        labels=SEG_ORDER, right=False)

    # 统一学生标识，便于按人分析
    if '学号' in d.columns:
        d['_sid'] = d['学号'].astype(str)
    elif '姓名' in d.columns:
        d['_sid'] = d['姓名'].astype(str)
    else:
        d['_sid'] = ['学生%d' % (i + 1) if d.index.is_unique else str(i) for i, _ in enumerate(d.iterrows())]

    info['rows'] = len(d)
    info['removed_dup'] = dup
    info['removed_na'] = before - dup - len(d)
    return d, info


def summarize(df):
    """总体统计指标。"""
    s = df['总评成绩']
    return {
        '有效记录数': len(df),
        '学生人数': df['_sid'].nunique(),
        '平均分': round(float(s.mean()), 2),
        '最高分': round(float(s.max()), 2),
        '最低分': round(float(s.min()), 2),
        '标准差': round(float(s.std(ddof=1)) if len(s) > 1 else 0.0, 2),
        '及格率': round(float((s >= 60).mean() * 100), 1),
        '优秀率': round(float((s >= 90).mean() * 100), 1),
    }


def course_summary(df):
    if '课程' not in df.columns:
        return None
    g = df.groupby('课程')['总评成绩']
    out = pd.DataFrame({
        '平均分': g.mean().round(2),
        '最高分': g.max().round(2),
        '最低分': g.min().round(2),
        '标准差': g.std().round(2),
        '人数': g.count(),
    })
    out['及格率'] = df.groupby('课程')['总评成绩'].apply(lambda x: round((x >= 60).mean() * 100, 1))
    out['优秀率'] = df.groupby('课程')['总评成绩'].apply(lambda x: round((x >= 90).mean() * 100, 1))
    return out.sort_values('平均分', ascending=False)


def class_summary(df):
    if '班级' not in df.columns:
        return None
    g = df.groupby('班级')['总评成绩']
    out = pd.DataFrame({
        '平均分': g.mean().round(2),
        '最高分': g.max().round(2),
        '最低分': g.min().round(2),
        '人数': g.count(),
    })
    out['及格率'] = df.groupby('班级')['总评成绩'].apply(lambda x: round((x >= 60).mean() * 100, 1))
    return out.sort_values('平均分', ascending=False)


def seg_table(df, by=None):
    """分数段人数统计；by='课程' 或 '班级' 时按该列分组。"""
    order_cols = SEG_ORDER
    if by and by in df.columns:
        t = pd.crosstab(df[by], df['分数段'])
    else:
        t = df['分数段'].value_counts().to_frame('人数').T
    return t.reindex(columns=order_cols, fill_value=0)


def student_list(df):
    """可选学生列表 [(显示名, _sid)]。"""
    rows = df.groupby('_sid').agg(
        显示=('姓名', 'first') if '姓名' in df.columns else ('_sid', 'first'),
        均分=('总评成绩', 'mean')
    ).sort_values('均分', ascending=False)
    out = []
    for sid, row in rows.iterrows():
        name = str(row['显示']) if pd.notna(row['显示']) else ''
        label = f'{sid}  {name}（均分 {row["均分"]:.1f}）' if name and name != sid else f'{sid}（均分 {row["均分"]:.1f}）'
        out.append((label, sid))
    return out


def available_charts(df):
    """根据数据实际包含的字段，返回可生成的图表列表 [(kind, 标签)]。"""
    items = [('hist', CHART_LABELS['hist']), ('pie', CHART_LABELS['pie'])]
    if '课程' in df.columns and df['课程'].nunique() >= 2:
        items.append(('course_bar', CHART_LABELS['course_bar']))
        items.append(('heatmap', CHART_LABELS['heatmap']))
        if df.groupby('_sid')['课程'].nunique().max() >= 3:
            items.append(('radar', CHART_LABELS['radar']))
    if '班级' in df.columns and df['班级'].nunique() >= 2:
        items.append(('class_stack', CHART_LABELS['class_stack']))
    if '平时成绩' in df.columns and '期末成绩' in df.columns:
        items.append(('scatter', CHART_LABELS['scatter']))
    return items


# ============ 绘图 ============

def _new_fig(w=7.2, h=4.6):
    fig = Figure(figsize=(w, h), dpi=100, facecolor='white')
    return fig


def make_figure(kind, df, student=None, bins=10):
    """按图表类型生成 Figure；数据不足时抛出 ValueError。"""
    s = df['总评成绩']

    if kind == 'hist':
        fig = _new_fig()
        ax = fig.add_subplot(111)
        ax.hist(s, bins=bins, range=(0, 100), color=MAIN_COLOR, edgecolor='white')
        ax.set_title(f'成绩分数段分布直方图（共 {len(df)} 条记录）', fontsize=12)
        ax.set_xlabel('总评成绩')
        ax.set_ylabel('人数')
        ax.grid(axis='y', alpha=0.3)
        fig.tight_layout()
        return fig

    if kind == 'pie':
        counts = df['分数段'].value_counts().reindex(SEG_ORDER).fillna(0)
        fig = _new_fig(6.6, 5.2)
        ax = fig.add_subplot(111)
        ax.pie(counts.values, labels=counts.index, autopct='%1.1f%%',
               colors=SEG_COLORS, startangle=90, textprops={'fontsize': 10})
        ax.set_title('成绩等级占比饼图', fontsize=12)
        fig.tight_layout()
        return fig

    if kind == 'course_bar':
        if '课程' not in df.columns:
            raise ValueError('数据中没有“课程”字段，无法生成课程对比图')
        course = course_summary(df)
        fig = _new_fig(8.2, 4.8)
        ax = fig.add_subplot(111)
        bars = ax.bar(course.index.astype(str), course['平均分'], color=MAIN_COLOR, edgecolor='white')
        ax.axhline(60, color='#E45756', linestyle='--', linewidth=1, label='及格线 60 分')
        for b, v in zip(bars, course['平均分']):
            ax.text(b.get_x() + b.get_width() / 2, v + 1.2, f'{v:.1f}', ha='center', fontsize=9)
        ax.set_ylim(0, max(100, course['平均分'].max() + 10))
        ax.set_title('各课程平均分对比', fontsize=12)
        ax.set_ylabel('平均分')
        ax.legend(fontsize=9)
        ax.tick_params(axis='x', labelrotation=15)
        fig.tight_layout()
        return fig

    if kind == 'class_stack':
        if '班级' not in df.columns:
            raise ValueError('数据中没有“班级”字段，无法生成班级对比图')
        t = pd.crosstab(df['班级'], df['分数段']).reindex(columns=SEG_ORDER, fill_value=0)
        fig = _new_fig(8.2, 4.8)
        ax = fig.add_subplot(111)
        bottom = np.zeros(len(t))
        for col, color in zip(SEG_ORDER, SEG_COLORS):
            ax.bar(t.index.astype(str), t[col].values, bottom=bottom, label=col, color=color)
            bottom += t[col].values
        ax.set_title('各班级成绩分数段分布', fontsize=12)
        ax.set_ylabel('人数')
        ax.legend(title='分数段', fontsize=9)
        fig.tight_layout()
        return fig

    if kind == 'scatter':
        if not ('平时成绩' in df.columns and '期末成绩' in df.columns):
            raise ValueError('数据中缺少平时成绩或期末成绩字段，无法生成散点图')
        fig = _new_fig(7.6, 4.8)
        ax = fig.add_subplot(111)
        if '班级' in df.columns and df['班级'].nunique() <= 8:
            groups = [(str(c), g) for c, g in df.groupby('班级')]
            cmap = matplotlib.colormaps['tab10']
            for i, (label, g) in enumerate(groups):
                ax.scatter(g['平时成绩'], g['期末成绩'], s=38, alpha=0.85,
                           color=cmap(i % 10), label=label, edgecolors='white', linewidths=0.5)
            ax.legend(title='班级', fontsize=8)
        else:
            ax.scatter(df['平时成绩'], df['期末成绩'], s=38, alpha=0.85,
                       color=MAIN_COLOR, edgecolors='white', linewidths=0.5)
        ax.set_xlabel('平时成绩')
        ax.set_ylabel('期末成绩')
        ax.set_xlim(0, 100)
        ax.set_ylim(0, 100)
        ax.grid(alpha=0.25)
        ax.set_title('平时成绩与期末成绩关系', fontsize=12)
        fig.tight_layout()
        return fig

    if kind == 'heatmap':
        if '课程' not in df.columns:
            raise ValueError('数据中没有“课程”字段，无法生成热力图')
        t = pd.crosstab(df['课程'], df['分数段']).reindex(columns=SEG_ORDER, fill_value=0)
        fig = _new_fig(8.2, 4.8)
        ax = fig.add_subplot(111)
        im = ax.imshow(t.values, aspect='auto', cmap='YlGnBu')
        ax.set_xticks(range(len(SEG_ORDER)))
        ax.set_xticklabels(['不及格', '及格', '中等', '良好', '优秀'], fontsize=9)
        ax.set_yticks(range(len(t.index)))
        ax.set_yticklabels([str(i) for i in t.index], fontsize=9)
        vmax = t.values.max() if t.values.size else 0
        for i in range(t.shape[0]):
            for j in range(t.shape[1]):
                v = t.values[i, j]
                ax.text(j, i, str(int(v)), ha='center', va='center', fontsize=9,
                        color='white' if vmax and v > vmax * 0.6 else 'black')
        ax.set_title('课程与分数段人数分布', fontsize=12)
        ax.set_xlabel('分数段')
        ax.set_ylabel('课程')
        fig.colorbar(im, ax=ax, shrink=0.8, label='人数')
        fig.tight_layout()
        return fig

    if kind == 'radar':
        if '课程' not in df.columns:
            raise ValueError('数据中没有“课程”字段，无法生成雷达图')
        sid = student or df['_sid'].iloc[0]
        sub = df[df['_sid'].astype(str) == str(sid)]
        scores = sub.groupby('课程')['总评成绩'].mean()
        if len(scores) < 3:
            raise ValueError('该学生有效课程少于 3 门，无法绘制雷达图')
        courses = [str(c) for c in scores.index]
        vals = [float(v) for v in scores.values]
        angles = np.linspace(0, 2 * np.pi, len(courses), endpoint=False).tolist()
        vals_c = vals + vals[:1]
        ang_c = angles + angles[:1]
        fig = Figure(figsize=(6.4, 6.0), dpi=100, facecolor='white')
        ax = fig.add_subplot(111, polar=True)
        ax.plot(ang_c, vals_c, color=MAIN_COLOR, linewidth=2, label='本人成绩')
        ax.fill(ang_c, vals_c, color=MAIN_COLOR, alpha=0.25)
        # 班级均分参考线
        avg = df.groupby('课程')['总评成绩'].mean()
        ref = [float(avg.get(c, 0)) for c in scores.index]
        ax.plot(ang_c, ref + ref[:1], color='#888888', linewidth=1, linestyle='--', label='全体均分')
        ax.set_xticks(angles)
        ax.set_xticklabels(courses, fontsize=9)
        ax.set_ylim(0, 100)
        ax.set_title(f'学生 {sid} 各课程成绩雷达图', fontsize=12)
        ax.legend(loc='lower right', fontsize=8, bbox_to_anchor=(1.02, 0.02))
        fig.tight_layout()
        return fig

    raise ValueError(f'未知图表类型：{kind}')


def export_stats(df, path):
    """把总体、课程、班级统计结果导出为 Excel（多工作表）。"""
    with pd.ExcelWriter(path, engine='openpyxl') as w:
        s = summarize(df)
        pd.DataFrame({'指标': list(s.keys()), '数值': [str(v) for v in s.values()]}).to_excel(
            w, sheet_name='总体统计', index=False)
        c = course_summary(df)
        if c is not None:
            c.to_excel(w, sheet_name='课程统计')
        cl = class_summary(df)
        if cl is not None:
            cl.to_excel(w, sheet_name='班级统计')
        seg_table(df, by='课程' if '课程' in df.columns else None).to_excel(w, sheet_name='分数段分布')
    return path
