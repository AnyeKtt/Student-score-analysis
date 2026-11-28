# -*- coding: utf-8 -*-
"""
基于 Python 的学生成绩数据可视化分析
功能：生成模拟成绩数据 -> 数据清洗 -> 统计分析 -> 多维度可视化绘图
依赖：pandas、numpy、matplotlib、seaborn、openpyxl
"""
import os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')  # 无图形界面后端，直接保存图片，不弹窗
import matplotlib.pyplot as plt
import seaborn as sns

# ========== 一、全局配置 ==========
# 解决 Matplotlib 中文显示与负号乱码问题
matplotlib.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
matplotlib.rcParams['axes.unicode_minus'] = False
sns.set_style('whitegrid', {'font.sans-serif': ['Microsoft YaHei', 'SimHei']})

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
CHART_DIR = os.path.join(BASE_DIR, 'charts')
os.makedirs(DATA_DIR, exist_ok=True)
os.makedirs(CHART_DIR, exist_ok=True)

COURSES = ['计算机应用技术', '大数据', '计算机网络', '前端设计', '信息安全']
CLASSES = ['计应3241班', '计应3242班', '计应3243班']
N_STUDENTS = 120
RANDOM_SEED = 20261126


# ========== 二、成绩数据生成 ==========
def generate_data():
    """生成包含学号、姓名、班级、课程、平时成绩、期末成绩、总评成绩的模拟数据集。"""
    rng = np.random.default_rng(RANDOM_SEED)
    rows = []
    for i in range(1, N_STUDENTS + 1):
        sid = f'2023{i:04d}'
        name = f'学生{i:03d}'
        cls = CLASSES[i % len(CLASSES)]
        # 班级整体水平略有差异，模拟真实教学情况
        class_bias = {'计应3241班': 4, '计应3242班': 0, '计应3243班': -3}[cls]
        for course in COURSES:
            usual = rng.normal(78 + class_bias, 9)
            final = rng.normal(72 + class_bias, 13)
            usual = np.clip(usual, 40, 100)
            final = np.clip(final, 30, 100)
            # 总评 = 平时 30% + 期末 70%
            total = round(usual * 0.3 + final * 0.7, 1)
            rows.append([sid, name, cls, course, round(usual, 1), round(final, 1), total])
    df = pd.DataFrame(rows, columns=['学号', '姓名', '班级', '课程', '平时成绩', '期末成绩', '总评成绩'])

    # 人为制造少量缺失值、重复行和异常成绩，用于演示数据清洗
    df.loc[10, '期末成绩'] = np.nan
    df.loc[55, '总评成绩'] = np.nan
    df = pd.concat([df, df.iloc[[20]]], ignore_index=True)
    df.loc[200, '总评成绩'] = 128.0  # 超出 100 的异常值
    df.to_csv(os.path.join(DATA_DIR, '原始成绩数据.csv'), index=False, encoding='utf-8-sig')
    return df


# ========== 三、数据清洗 ==========
def clean_data(df):
    """去除重复记录、删除关键字段缺失行、修正越界成绩，并按成绩划分数段。"""
    df = df.drop_duplicates()
    df = df.dropna(subset=['平时成绩', '期末成绩', '总评成绩'])
    # 将越界成绩截断到 [0, 100]
    for col in ['平时成绩', '期末成绩', '总评成绩']:
        df[col] = df[col].clip(0, 100)

    bins = [0, 60, 70, 80, 90, 100]
    labels = ['不及格(0-59)', '及格(60-69)', '中等(70-79)', '良好(80-89)', '优秀(90-100)']
    df['分数段'] = pd.cut(df['总评成绩'], bins=bins, labels=labels, right=False)
    df.to_csv(os.path.join(DATA_DIR, '清洗后成绩数据.csv'), index=False, encoding='utf-8-sig')
    return df


# ========== 四、统计分析 ==========
def basic_statistics(df):
    """计算总体描述性统计指标，并输出及格率、优秀率。"""
    score = df['总评成绩']
    stats = {
        '样本记录数': int(len(df)),
        '学生人数': int(df['学号'].nunique()),
        '平均分': round(score.mean(), 2),
        '最高分': round(score.max(), 2),
        '最低分': round(score.min(), 2),
        '标准差': round(score.std(), 2),
        '及格率(>=60)': f"{(score >= 60).mean() * 100:.1f}%",
        '优秀率(>=90)': f"{(score >= 90).mean() * 100:.1f}%",
    }
    print('====== 总体成绩统计 ======')
    for k, v in stats.items():
        print(f'{k}: {v}')
    return stats


def course_statistics(df):
    """按课程分组统计平均分、及格率、优秀率。"""
    g = df.groupby('课程')['总评成绩']
    course = pd.DataFrame({
        '平均分': g.mean().round(2),
        '最高分': g.max().round(2),
        '最低分': g.min().round(2),
        '标准差': g.std().round(2),
        '及格率': ((g.apply(lambda s: (s >= 60).mean() * 100)).round(1)).astype(str) + '%',
        '优秀率': ((g.apply(lambda s: (s >= 90).mean() * 100)).round(1)).astype(str) + '%',
    })
    print('\n====== 各课程成绩统计 ======')
    print(course)
    course.to_csv(os.path.join(DATA_DIR, '课程成绩统计.csv'), encoding='utf-8-sig')
    return course


def class_statistics(df):
    """按班级分组统计平均分与各分数段人数。"""
    g = df.groupby('班级')['总评成绩']
    cls = pd.DataFrame({
        '平均分': g.mean().round(2),
        '及格率': ((g.apply(lambda s: (s >= 60).mean() * 100)).round(1)).astype(str) + '%',
    })
    seg = pd.crosstab(df['班级'], df['分数段'])
    print('\n====== 各班级成绩统计 ======')
    print(cls)
    print(seg)
    cls.to_csv(os.path.join(DATA_DIR, '班级成绩统计.csv'), encoding='utf-8-sig')
    return cls, seg


# ========== 五、可视化绘图 ==========
def plot_score_histogram(df):
    """图1：总评成绩分数段分布直方图。"""
    plt.figure(figsize=(8, 5))
    plt.hist(df['总评成绩'], bins=10, range=(0, 100), color='#4C78A8', edgecolor='white')
    plt.title('学生总评成绩分数段分布直方图')
    plt.xlabel('总评成绩')
    plt.ylabel('人数')
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图1_成绩分布直方图.png'), dpi=200)
    plt.close()


def plot_grade_pie(df):
    """图2：成绩等级占比饼图。"""
    order = ['不及格(0-59)', '及格(60-69)', '中等(70-79)', '良好(80-89)', '优秀(90-100)']
    counts = df['分数段'].value_counts().reindex(order).fillna(0)
    colors = ['#E45756', '#F58518', '#F2CF5B', '#54A24B', '#4C78A8']
    plt.figure(figsize=(7, 6))
    plt.pie(counts, labels=counts.index, autopct='%1.1f%%', colors=colors,
            startangle=90, textprops={'fontsize': 10})
    plt.title('学生成绩等级占比饼图')
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图2_成绩等级饼图.png'), dpi=200)
    plt.close()


def plot_course_bar(course):
    """图3：各课程平均分对比柱状图。"""
    plt.figure(figsize=(9, 5))
    bars = plt.bar(course.index, course['平均分'], color='#4C78A8', edgecolor='white')
    plt.axhline(60, color='#E45756', linestyle='--', linewidth=1, label='及格线 60 分')
    plt.title('各课程平均分对比柱状图')
    plt.ylabel('平均分')
    plt.ylim(0, 100)
    plt.legend()
    for bar, val in zip(bars, course['平均分']):
        plt.text(bar.get_x() + bar.get_width() / 2, val + 1, f'{val}', ha='center', fontsize=9)
    plt.xticks(rotation=15)
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图3_课程平均分柱状图.png'), dpi=200)
    plt.close()


def plot_class_segment(seg):
    """图4：各班级分数段人数堆叠柱状图。"""
    order = ['不及格(0-59)', '及格(60-69)', '中等(70-79)', '良好(80-89)', '优秀(90-100)']
    seg = seg.reindex(columns=order, fill_value=0)
    colors = ['#E45756', '#F58518', '#F2CF5B', '#54A24B', '#4C78A8']
    fig, ax = plt.subplots(figsize=(9, 5))
    bottom = np.zeros(len(seg))
    for col, color in zip(order, colors):
        ax.bar(seg.index, seg[col], bottom=bottom, label=col, color=color)
        bottom += seg[col].values
    ax.set_title('各班级成绩分数段分布堆叠柱状图')
    ax.set_ylabel('人数')
    ax.legend(title='分数段', fontsize=9)
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图4_班级分数段堆叠图.png'), dpi=200)
    plt.close()


def plot_scatter(df):
    """图5：平时成绩与期末成绩关系散点图。"""
    plt.figure(figsize=(8, 5))
    sns.scatterplot(data=df, x='平时成绩', y='期末成绩', hue='班级',
                    palette='Set2', alpha=0.8, s=40)
    plt.title('平时成绩与期末成绩关系散点图')
    plt.xlabel('平时成绩')
    plt.ylabel('期末成绩')
    plt.legend(title='班级', fontsize=9)
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图5_平时期末散点图.png'), dpi=200)
    plt.close()


def plot_radar(df, sid=None):
    """图6：指定学生多课程成绩雷达图；默认取总评平均成绩最高的学生。"""
    if sid is None:
        avg = df.groupby('学号')['总评成绩'].mean().sort_values(ascending=False)
        sid = avg.index[0]
    sub = df[df['学号'] == sid].set_index('课程').reindex(COURSES)
    values = sub['总评成绩'].fillna(0).tolist()
    angles = np.linspace(0, 2 * np.pi, len(COURSES), endpoint=False).tolist()
    values += values[:1]
    angles += angles[:1]

    plt.figure(figsize=(7, 7))
    ax = plt.subplot(111, polar=True)
    ax.plot(angles, values, color='#4C78A8', linewidth=2)
    ax.fill(angles, values, color='#4C78A8', alpha=0.25)
    ax.set_xticks(angles[:-1])
    ax.set_xticklabels(COURSES, fontsize=10)
    ax.set_ylim(0, 100)
    ax.set_title(f'学生 {sid} 各课程成绩雷达图')
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图6_学生成绩雷达图.png'), dpi=200)
    plt.close()
    return sid


def plot_heatmap(course):
    """图7：课程-分数段人数热力图。"""
    seg_course = pd.crosstab(df['课程'], df['分数段'])
    order = ['不及格(0-59)', '及格(60-69)', '中等(70-79)', '良好(80-89)', '优秀(90-100)']
    seg_course = seg_course.reindex(columns=order, fill_value=0)
    plt.figure(figsize=(8, 5))
    sns.heatmap(seg_course, annot=True, fmt='d', cmap='YlGnBu', cbar_kws={'label': '人数'})
    plt.title('课程与分数段人数分布热力图')
    plt.xlabel('分数段')
    plt.ylabel('课程')
    plt.tight_layout()
    plt.savefig(os.path.join(CHART_DIR, '图7_课程分数段热力图.png'), dpi=200)
    plt.close()


# ========== 六、主程序 ==========
if __name__ == '__main__':
    raw = generate_data()
    print(f'原始记录数：{len(raw)}')
    df = clean_data(raw)
    print(f'清洗后记录数：{len(df)}')

    stats = basic_statistics(df)
    course = course_statistics(df)
    cls, seg = class_statistics(df)

    plot_score_histogram(df)
    plot_grade_pie(df)
    plot_course_bar(course)
    plot_class_segment(seg)
    plot_scatter(df)
    top_sid = plot_radar(df)
    plot_heatmap(course)

    print(f'\n绘图完成，图表已保存至：{CHART_DIR}')
    print(f'雷达图展示学生：{top_sid}')
