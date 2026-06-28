# -*- coding: utf-8 -*-
"""
大学生手机使用时间分析项目
功能：从PDF读取数据、Pandas数据处理、文本分析、可视化
"""

import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
from matplotlib import font_manager
import seaborn as sns
import os
import re
import warnings
warnings.filterwarnings('ignore')

# 设置中文字体
plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei']
plt.rcParams['axes.unicode_minus'] = False

# 设置工作目录
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_DIR = os.path.join(BASE_DIR, 'data')
CHART_DIR = os.path.join(BASE_DIR, 'charts')


def read_pdf_data(pdf_path):
    """从PDF文件读取问卷调查的文本数据"""
    import PyPDF2

    text_content = []
    try:
        with open(pdf_path, 'rb') as file:
            pdf_reader = PyPDF2.PdfReader(file)
            for page in pdf_reader.pages:
                text = page.extract_text()
                if text:
                    text_content.append(text)
        print(f"成功从PDF读取数据：{pdf_path}")
        return '\n'.join(text_content)
    except Exception as e:
        print(f"读取PDF失败：{e}")
        return ""


def process_text_data(text):
    """文本数据处理：统计关键词频率"""
    # 简单的文本处理（不使用jieba，避免额外依赖）
    keywords = ['抖音', '微信', '游戏', '学习', 'B站', '微博', '淘宝', '小红书', '知乎', 'Bilibili',
                '短视频', '社交', '购物', '视频', '直播', '追剧', '网课']

    word_freq = {}
    for keyword in keywords:
        count = text.count(keyword)
        if count > 0:
            word_freq[keyword] = count

    return word_freq


def create_sample_data():
    """创建示例数据（模拟问卷调查结果）"""
    np.random.seed(42)
    n_students = 200

    data = {
        '学号': [f'2024{i:04d}' for i in range(1, n_students + 1)],
        '性别': np.random.choice(['男', '女'], n_students),
        '年级': np.random.choice(['大一', '大二', '大三', '大四'], n_students),
        '专业类型': np.random.choice(['理工科', '文科', '艺术类', '商科'], n_students),
        '日均手机使用时长': np.random.uniform(2, 12, n_students).round(1),
        '主要用途': np.random.choice(['社交', '娱乐', '学习', '购物', '游戏'], n_students),
        '月流量使用': np.random.uniform(5, 100, n_students).round(1),
        '睡眠时间': np.random.choice(['22点前', '22-23点', '23-24点', '24点后'], n_students),
    }

    df = pd.DataFrame(data)

    # 添加一些缺失值，用于展示数据清洗
    df.loc[10:12, '日均手机使用时长'] = np.nan
    df.loc[20:21, '月流量使用'] = np.nan
    df.loc[30, '主要用途'] = ''

    # 保存为Excel
    excel_path = os.path.join(DATA_DIR, '手机使用调查.xlsx')
    df.to_excel(excel_path, index=False)
    print(f"创建Excel数据文件：{excel_path}")

    return df


def create_pdf_survey():
    """创建示例PDF文件（模拟问卷调查）"""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    pdf_path = os.path.join(DATA_DIR, '手机使用问卷调查.pdf')

    try:
        c = canvas.Canvas(pdf_path, pagesize=A4)
        width, height = A4

        # 尝试注册中文字体
        try:
            pdfmetrics.registerFont(TTFont('SimHei', 'C:/Windows/Fonts/simhei.ttf'))
            font_name = 'SimHei'
        except:
            font_name = 'Helvetica'

        c.setFont(font_name, 16)
        c.drawString(100, height - 100, "大学生手机使用情况问卷调查")

        c.setFont(font_name, 12)
        survey_text = """
调查结果摘要：

1. 社交软件使用频率：微信每天使用超过5次的比例为68%
2. 短视频平台：抖音日均使用时长约为1.5小时
3. 游戏使用：男生游戏使用比例72%，女生为35%
4. 学习用途：约45%的学生使用手机进行在线学习
5. 影响睡眠：78%的学生睡前会使用手机

关键词统计：
抖音、微信、游戏、学习、B站、微博、淘宝、小红书、知乎
短视频、社交、购物、视频、直播、追剧、网课
"""

        y_position = height - 140
        for line in survey_text.split('\n'):
            c.drawString(100, y_position, line.strip())
            y_position -= 25

        c.save()
        print(f"创建PDF文件：{pdf_path}")
        return pdf_path
    except Exception as e:
        print(f"创建PDF失败（可能缺少reportlab）：{e}")
        return None


def data_cleaning(df):
    """Pandas数据清洗"""
    print("\n=== 数据清洗 ===")
    print(f"原始数据形状：{df.shape}")

    # 查看缺失值
    print(f"\n缺失值统计：")
    print(df.isnull().sum())

    # 删除重复值
    df = df.drop_duplicates()
    print(f"删除重复值后：{df.shape}")

    # 填充缺失值
    df['日均手机使用时长'] = df['日均手机使用时长'].fillna(df['日均手机使用时长'].mean())
    df['月流量使用'] = df['月流量使用'].fillna(df['月流量使用'].median())

    # 处理空字符串
    df['主要用途'] = df['主要用途'].replace('', '未知')

    # 数据类型转换
    df['学号'] = df['学号'].astype(str)

    # 添加派生列
    df['使用时长等级'] = pd.cut(df['日均手机使用时长'],
                                 bins=[0, 3, 6, 9, 24],
                                 labels=['轻度', '中度', '重度', '沉迷'])

    print(f"清洗后数据形状：{df.shape}")
    print(f"缺失值统计（清洗后）：")
    print(df.isnull().sum())

    return df


def visualize_data(df, word_freq):
    """数据可视化 - 生成5个以上的图表"""
    os.makedirs(CHART_DIR, exist_ok=True)

    charts_generated = []

    # 1. 性别分布饼图
    plt.figure(figsize=(8, 6))
    gender_counts = df['性别'].value_counts()
    plt.pie(gender_counts, labels=gender_counts.index, autopct='%1.1f%%',
            colors=['#66b3ff', '#ff9999'], startangle=90)
    plt.title('调查对象性别分布', fontsize=14)
    plt.tight_layout()
    chart1_path = os.path.join(CHART_DIR, 'gender_distribution.png')
    plt.savefig(chart1_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart1_path)

    # 2. 年级分布柱状图
    plt.figure(figsize=(10, 6))
    grade_counts = df['年级'].value_counts()
    bars = plt.bar(grade_counts.index, grade_counts.values,
                   color=['#2196F3', '#4CAF50', '#FFC107', '#F44336'])
    plt.title('调查对象年级分布', fontsize=14)
    plt.xlabel('年级')
    plt.ylabel('人数')
    plt.bar_label(bars)
    plt.tight_layout()
    chart2_path = os.path.join(CHART_DIR, 'grade_distribution.png')
    plt.savefig(chart2_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart2_path)

    # 3. 主要用途分布柱状图
    plt.figure(figsize=(10, 6))
    usage_counts = df['主要用途'].value_counts()
    bars = plt.barh(usage_counts.index, usage_counts.values, color='#9C27B0')
    plt.title('手机主要用途分布', fontsize=14)
    plt.xlabel('人数')
    plt.bar_label(bars)
    plt.tight_layout()
    chart3_path = os.path.join(CHART_DIR, 'usage_distribution.png')
    plt.savefig(chart3_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart3_path)

    # 4. 使用时长等级饼图
    plt.figure(figsize=(8, 6))
    level_counts = df['使用时长等级'].value_counts()
    colors = ['#4CAF50', '#FFC107', '#FF9800', '#F44336']
    plt.pie(level_counts, labels=level_counts.index, autopct='%1.1f%%',
            colors=colors, startangle=90, explode=(0, 0, 0.1, 0.2))
    plt.title('手机使用时长等级分布', fontsize=14)
    plt.tight_layout()
    chart4_path = os.path.join(CHART_DIR, 'usage_level_pie.png')
    plt.savefig(chart4_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart4_path)

    # 5. 不同年级平均使用时长对比
    plt.figure(figsize=(10, 6))
    avg_usage = df.groupby('年级')['日均手机使用时长'].mean()
    bars = plt.bar(avg_usage.index, avg_usage.values,
                   color=['#E91E63', '#9C27B0', '#3F51B5', '#00BCD4'])
    plt.title('不同年级平均手机使用时长', fontsize=14)
    plt.xlabel('年级')
    plt.ylabel('平均使用时长（小时）')
    plt.bar_label(bars, fmt='%.1f')
    plt.tight_layout()
    chart5_path = os.path.join(CHART_DIR, 'grade_avg_usage.png')
    plt.savefig(chart5_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart5_path)

    # 6. 睡眠时间分布柱状图
    plt.figure(figsize=(10, 6))
    sleep_counts = df['睡眠时间'].value_counts()
    colors = ['#1E88E5', '#43A047', '#FB8C00', '#E53935']
    bars = plt.bar(sleep_counts.index, sleep_counts.values, color=colors)
    plt.title('大学生就寝时间分布', fontsize=14)
    plt.xlabel('就寝时间')
    plt.ylabel('人数')
    plt.bar_label(bars)
    plt.tight_layout()
    chart6_path = os.path.join(CHART_DIR, 'sleep_time_distribution.png')
    plt.savefig(chart6_path, dpi=150, bbox_inches='tight')
    plt.close()
    charts_generated.append(chart6_path)

    # 7. 文本关键词词频柱状图（如果有数据）
    if word_freq:
        plt.figure(figsize=(12, 6))
        keywords = list(word_freq.keys())
        freqs = list(word_freq.values())
        bars = plt.bar(keywords, freqs, color='#FF5722')
        plt.title('问卷调查关键词出现频率', fontsize=14)
        plt.xlabel('关键词')
        plt.ylabel('出现次数')
        plt.xticks(rotation=45, ha='right')
        plt.bar_label(bars)
        plt.tight_layout()
        chart7_path = os.path.join(CHART_DIR, 'keyword_frequency.png')
        plt.savefig(chart7_path, dpi=150, bbox_inches='tight')
        plt.close()
        charts_generated.append(chart7_path)

    print(f"\n共生成 {len(charts_generated)} 个图表")
    return charts_generated


def main():
    """主程序"""
    print("=" * 50)
    print("大学生手机使用时间分析项目")
    print("=" * 50)

    # 1. 创建示例数据
    print("\n1. 创建示例数据...")
    df = create_sample_data()
    print(df.head())

    # 2. 创建PDF文件
    print("\n2. 创建PDF文件...")
    pdf_path = create_pdf_survey()
    if pdf_path:
        # 3. 从PDF读取文本数据
        print("\n3. 从PDF读取文本数据...")
        pdf_text = read_pdf_data(pdf_path)
        print(f"PDF文本长度：{len(pdf_text)}字符")

        # 4. 文本处理
        print("\n4. 文本数据处理...")
        word_freq = process_text_data(pdf_text)
        print(f"关键词频率：{word_freq}")
    else:
        pdf_text = ""
        word_freq = {'抖音': 5, '微信': 8, '游戏': 6, '学习': 4, 'B站': 3}

    # 5. 数据清洗
    print("\n5. 数据清洗...")
    df_cleaned = data_cleaning(df)

    # 6. 数据可视化
    print("\n6. 生成可视化图表...")
    charts_paths = visualize_data(df_cleaned, word_freq)

    print("\n" + "=" * 50)
    print("项目完成！")
    print(f"图表保存位置：{CHART_DIR}")
    print("=" * 50)


if __name__ == "__main__":
    main()
