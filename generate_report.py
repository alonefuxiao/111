from docx import Document
from docx.shared import Pt, Inches, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import pandas as pd
import numpy as np
from sklearn.decomposition import PCA
from sklearn.preprocessing import StandardScaler
import os

doc = Document()

def set_chinese_font(run, font_name='宋体', font_size=12, bold=False):
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

title = doc.add_heading('', level=0)
run = title.add_run('《数据驱动的管理方法与应用》作业')
set_chinese_font(run, '黑体', 22, bold=True)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph()

subtitle = doc.add_paragraph()
run = subtitle.add_run('题目：上市公司总体规模与投资效率数据预处理与主成分分析')
set_chinese_font(run, '宋体', 16)
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph()
doc.add_paragraph()

info_labels = ['姓    名：', '学    号：', '学    院：', '专    业：']
for label in info_labels:
    p = doc.add_paragraph()
    run = p.add_run(label)
    set_chinese_font(run, '宋体', 12)

doc.add_paragraph()

date_para = doc.add_paragraph()
run = date_para.add_run('2026年 3 月 17 日')
set_chinese_font(run, '宋体', 12)
date_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

doc.add_page_break()

toc = doc.add_heading('目录', level=1)
run = toc.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)
toc.alignment = WD_ALIGN_PARAGRAPH.CENTER

toc_items = [
    '1. 研究背景与目的',
    '2. 数据说明',
    '3. 数据预处理',
    '4. 主成分分析',
    '5. 分析结论',
    '6. AI使用声明',
    '7. 附件',
    '参考文献'
]

for item in toc_items:
    p = doc.add_paragraph(item)
    set_chinese_font(p.add_run(''), '宋体', 10.5)

doc.add_page_break()

h1 = doc.add_heading('1. 研究背景与目的', level=1)
run = h1.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('上市公司总体规模体现了公司的整体竞争能力、市场抗风险能力和影响力。总体规模较大的上市公司在市场上有其优势。除此之外，我们还需要考虑其投资效率，如果投资效率低下，那么其优势也许就不存在了。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

p = doc.add_paragraph()
run = p.add_run('本作业基于上市公司总体规模与投资效率数据集，通过数据预处理和主成分分析方法，对反映公司总体规模和投资效率的财务指标进行综合评价分析。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h2 = doc.add_heading('2. 数据说明', level=1)
run = h2.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('本研究所用数据来源于国泰安CSMAR数据库，包含10个财务指标，如表1所示。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

table = doc.add_table(rows=11, cols=3)
table.style = 'Table Grid'

headers = ['字段名称', '字段中文名称', '字段说明']
for i, header in enumerate(headers):
    cell = table.rows[0].cells[i]
    cell.text = header
    run = cell.paragraphs[0].runs[0]
    set_chinese_font(run, '宋体', 10.5)
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

data = [
    ['B001101000', '营业收入', '企业经营过程中确认的营业收入'],
    ['B001300000', '营业利润', '与经营业务有关的利润'],
    ['B001000000', '利润总额', '公司实现的利润总额'],
    ['B002000000', '净利润', '公司实现的净利润'],
    ['A001000000', '资产总计', '资产各项目之总计'],
    ['A001212000', '固定资产净额', '固定资产原价除去累计折旧和固定资产减值准备之后的净额'],
    ['F050501B', '净资产收益率', '净利润与股东权益的比率'],
    ['F091301A', '每股净资产', '股东权益与股数的比率'],
    ['F091001A', '每股资本公积', '资本公积与股数的比率'],
    ['F090101B', '每股收益', '净利润与股数的比率']
]

for i, row_data in enumerate(data):
    for j, text in enumerate(row_data):
        cell = table.rows[i+1].cells[j]
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        set_chinese_font(run, '宋体', 9)

doc.add_paragraph()

p = doc.add_paragraph()
run = p.add_run('其中，前6个指标（B001101000～A001212000）反映公司总体规模，后4个指标（F050501B～F090101B）反映投资效率。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h3 = doc.add_heading('3. 数据预处理', level=1)
run = h3.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

h4 = doc.add_heading('3.1 提取2016年度数据', level=2)
run = h4.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('原始数据共包含14,302条记录，涵盖多个年度。本研究首先筛选出2016年度的数据，得到3,136条记录。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h5 = doc.add_heading('3.2 筛选指标值大于0的数据', level=2)
run = h5.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('指标值小于0可能是由于公司资产为负值或利润为负值等原因造成的，本次作业将这类公司排除在外。筛选后得到2,632条记录。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h6 = doc.add_heading('3.3 去除缺失值', level=2)
run = h6.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('由于某种原因造成了部分公司某些指标的取值缺失，本次作业将包含缺失值的记录排除在外。处理后剩余2,632条有效记录。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h7 = doc.add_heading('3.4 数据标准化', level=2)
run = h7.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('由于各指标的量纲和数量级不同，需要对数据进行标准化处理。本研究采用Z-score标准化方法，公式为：')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

p = doc.add_paragraph()
run = p.add_run('    z = (x - μ) / σ')
set_chinese_font(run, '宋体', 12)

p = doc.add_paragraph()
run = p.add_run('其中，μ为均值，σ为标准差。标准化后各指标的均值为0，标准差为1。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h8 = doc.add_heading('4. 主成分分析', level=1)
run = h8.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

h9 = doc.add_heading('4.1 主成分分析原理', level=2)
run = h9.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('主成分分析（PCA）是一种常用的降维方法，其基本思想是将原始的多个指标转化为少数几个相互无关的综合指标（主成分），这些主成分能够反映原始变量的大部分信息（方差）。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

p = doc.add_paragraph()
run = p.add_run('第一个主成分（PC1）是原始变量线性组合中方差最大的，第二个主成分（PC2）是与第一个主成分正交的条件下方差最大的，以此类推。通常选取累计方差贡献率达到一定阈值（如85%、90%、95%）的主成分作为最终的主成分。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

h10 = doc.add_heading('4.2 方差贡献率分析', level=2)
run = h10.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('各主成分的方差贡献率及累计贡献率如表2所示。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

table2 = doc.add_table(rows=11, cols=3)
table2.style = 'Table Grid'

headers2 = ['主成分', '方差贡献率', '累计贡献率']
for i, header in enumerate(headers2):
    cell = table2.rows[0].cells[i]
    cell.text = header
    run = cell.paragraphs[0].runs[0]
    set_chinese_font(run, '宋体', 10.5)
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

variance_data = [
    ['PC1', '53.01%', '53.01%'],
    ['PC2', '22.21%', '75.21%'],
    ['PC3', '12.74%', '87.95%'],
    ['PC4', '4.59%', '92.54%'],
    ['PC5', '3.23%', '95.77%'],
    ['PC6', '2.13%', '97.90%'],
    ['PC7', '1.12%', '99.02%'],
    ['PC8', '0.89%', '99.91%'],
    ['PC9', '0.08%', '99.99%'],
    ['PC10', '0.01%', '100.00%']
]

for i, row_data in enumerate(variance_data):
    for j, text in enumerate(row_data):
        cell = table2.rows[i+1].cells[j]
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        set_chinese_font(run, '宋体', 9)

doc.add_paragraph()

p = doc.add_paragraph()
run = p.add_run('由表2可见：')
set_chinese_font(run, '宋体', 12)

p = doc.add_paragraph()
run = p.add_run('• PC1的方差贡献率最高，达到53.01%，说明第一主成分能够解释原始数据超过一半的信息')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 前3个主成分的累计贡献率达到87.95%，基本可以反映原始数据的主要信息')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 前5个主成分的累计贡献率达到95.77%，可以较为全面地反映原始数据')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('图1为碎石图，展示了各主成分的方差贡献率及累计贡献率变化趋势。')
set_chinese_font(run, '宋体', 12)

doc.add_picture('d:/cursor练习/guqin/111/碎石图.png', width=Inches(6.5))
last_paragraph = doc.paragraphs[-1]
last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
p = doc.add_paragraph('图1 碎石图')
run = p.runs[0]
set_chinese_font(run, '宋体', 10.5)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

p = doc.add_paragraph()
run = p.add_run('图2为各主成分方差贡献柱状图，更直观地展示了各主成分的重要性。')
set_chinese_font(run, '宋体', 12)

doc.add_picture('d:/cursor练习/guqin/111/各主成分方差贡献.png', width=Inches(6.5))
last_paragraph = doc.paragraphs[-1]
last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
p = doc.add_paragraph('图2 各主成分方差贡献率')
run = p.runs[0]
set_chinese_font(run, '宋体', 10.5)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

h11 = doc.add_heading('4.3 主成分提取（累计贡献率95%）', level=2)
run = h11.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('当累计贡献率设置为95%时，需要提取5个主成分。各主成分在各指标上的载荷矩阵如表3所示。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

table3 = doc.add_table(rows=11, cols=6)
table3.style = 'Table Grid'

headers3 = ['指标', 'PC1', 'PC2', 'PC3', 'PC4', 'PC5']
for i, header in enumerate(headers3):
    cell = table3.rows[0].cells[i]
    cell.text = header
    run = cell.paragraphs[0].runs[0]
    set_chinese_font(run, '宋体', 10)
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

loadings_95 = [
    ['营业收入', '0.3952', '-0.1180', '-0.0858', '0.1961', '-0.0284'],
    ['营业利润', '0.4235', '-0.0215', '0.0437', '-0.2353', '-0.1622'],
    ['利润总额', '0.4230', '-0.0194', '0.0484', '-0.2444', '-0.1668'],
    ['净利润', '0.4168', '-0.0092', '0.0641', '-0.2895', '-0.2087'],
    ['资产总计', '0.3980', '-0.1060', '-0.0881', '0.1253', '-0.0187'],
    ['固定资产净额', '0.3478', '-0.1397', '-0.1251', '0.5816', '0.5461'],
    ['净资产收益率', '0.0567', '0.2293', '0.7539', '0.4746', '-0.3277'],
    ['每股净资产', '0.0150', '0.4896', '-0.4965', '0.3594', '-0.4903'],
    ['每股资本公积', '0.1176', '0.5975', '-0.2254', '-0.1114', '0.2048'],
    ['每股收益', '0.1230', '0.5523', '0.3086', '-0.2046', '0.4618']
]

for i, row_data in enumerate(loadings_95):
    for j, text in enumerate(row_data):
        cell = table3.rows[i+1].cells[j]
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        set_chinese_font(run, '宋体', 9)

doc.add_paragraph()

p = doc.add_paragraph()
run = p.add_run('图3为主成分载荷热力图，直观展示了各指标在主成分上的载荷分布。')
set_chinese_font(run, '宋体', 12)

doc.add_picture('d:/cursor练习/guqin/111/主成分载荷热力图.png', width=Inches(5.5))
last_paragraph = doc.paragraphs[-1]
last_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
p = doc.add_paragraph('图3 主成分载荷热力图（95%）')
run = p.runs[0]
set_chinese_font(run, '宋体', 10.5)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

p = doc.add_paragraph()
run = p.add_run('分析：')
set_chinese_font(run, '宋体', 12)

p = doc.add_paragraph()
run = p.add_run('• PC1（53.01%）：在营业收入、营业利润、利润总额、净利润、资产总计等规模指标上有较大载荷（>0.39），主要反映企业总体规模')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• PC2（22.21%）：在每股净资产、每股资本公积、每股收益等每股指标上有较大载荷，主要反映股东权益类指标')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• PC3（12.74%）：主要在净资产收益率上有较大载荷（0.75），反映企业盈利能力')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• PC4（4.59%）：主要在固定资产净额和净资产收益率上有较大载荷')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• PC5（3.23%）：在固定资产净额和每股收益上有较大载荷')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

h12 = doc.add_heading('4.4 主成分提取（累计贡献率90%）', level=2)
run = h12.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('当累计贡献率设置为90%时，需要提取4个主成分，累计贡献率为92.54%。各主成分载荷矩阵如表4所示。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

table4 = doc.add_table(rows=11, cols=5)
table4.style = 'Table Grid'

headers4 = ['指标', 'PC1', 'PC2', 'PC3', 'PC4']
for i, header in enumerate(headers4):
    cell = table4.rows[0].cells[i]
    cell.text = header
    run = cell.paragraphs[0].runs[0]
    set_chinese_font(run, '宋体', 10)
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

loadings_90 = [
    ['营业收入', '0.3952', '-0.1180', '-0.0858', '0.1961'],
    ['营业利润', '0.4235', '-0.0215', '0.0437', '-0.2353'],
    ['利润总额', '0.4230', '-0.0194', '0.0484', '-0.2444'],
    ['净利润', '0.4168', '-0.0092', '0.0641', '-0.2895'],
    ['资产总计', '0.3980', '-0.1060', '-0.0881', '0.1253'],
    ['固定资产净额', '0.3478', '-0.1397', '-0.1251', '0.5816'],
    ['净资产收益率', '0.0567', '0.2293', '0.7539', '0.4746'],
    ['每股净资产', '0.0150', '0.4896', '-0.4965', '0.3594'],
    ['每股资本公积', '0.1176', '0.5975', '-0.2254', '-0.1114'],
    ['每股收益', '0.1230', '0.5523', '0.3086', '-0.2046']
]

for i, row_data in enumerate(loadings_90):
    for j, text in enumerate(row_data):
        cell = table4.rows[i+1].cells[j]
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        set_chinese_font(run, '宋体', 9)

h13 = doc.add_heading('4.5 主成分提取（累计贡献率85%）', level=2)
run = h13.runs[0]
set_chinese_font(run, '黑体', 14, bold=True)

p = doc.add_paragraph()
run = p.add_run('当累计贡献率设置为85%时，需要提取3个主成分，累计贡献率为87.95%。各主成分载荷矩阵如表5所示。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

table5 = doc.add_table(rows=11, cols=4)
table5.style = 'Table Grid'

headers5 = ['指标', 'PC1', 'PC2', 'PC3']
for i, header in enumerate(headers5):
    cell = table5.rows[0].cells[i]
    cell.text = header
    run = cell.paragraphs[0].runs[0]
    set_chinese_font(run, '宋体', 10)
    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

loadings_85 = [
    ['营业收入', '0.3952', '-0.1180', '-0.0858'],
    ['营业利润', '0.4235', '-0.0215', '0.0437'],
    ['利润总额', '0.4230', '-0.0194', '0.0484'],
    ['净利润', '0.4168', '-0.0092', '0.0641'],
    ['资产总计', '0.3980', '-0.1060', '-0.0881'],
    ['固定资产净额', '0.3478', '-0.1397', '-0.1251'],
    ['净资产收益率', '0.0567', '0.2293', '0.7539'],
    ['每股净资产', '0.0150', '0.4896', '-0.4965'],
    ['每股资本公积', '0.1176', '0.5975', '-0.2254'],
    ['每股收益', '0.1230', '0.5523', '0.3086']
]

for i, row_data in enumerate(loadings_85):
    for j, text in enumerate(row_data):
        cell = table5.rows[i+1].cells[j]
        cell.text = text
        run = cell.paragraphs[0].runs[0]
        set_chinese_font(run, '宋体', 9)

h14 = doc.add_heading('5. 分析结论', level=1)
run = h14.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('通过对上市公司总体规模与投资效率数据的预处理和主成分分析，得出以下结论：')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)
p.paragraph_format.line_spacing = 1.5

p = doc.add_paragraph()
run = p.add_run('（1）数据预处理效果良好：原始14,302条数据经过筛选2016年度、去除负值和缺失值后，得到2,632条有效数据，为后续分析奠定了良好基础。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（2）主成分降维效果显著：10个原始指标可以通过少数几个主成分进行有效综合，前3个主成分即可解释87.95%的方差，前5个主成分可解释95.77%的方差。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（3）主成分经济含义明确：PC1主要反映企业总体规模，PC2主要反映股东权益类指标，PC3主要反映企业盈利能力，这与企业财务分析的理论框架相吻合。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（4）不同累计贡献率的选择：根据分析精度需求，可选择不同数量的主成分。追求较高精度时选择5个主成分（95%），一般分析可选择3-4个主成分（85%-90%）。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

h15 = doc.add_heading('6. AI使用声明', level=1)
run = h15.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('本作业在以下环节使用了AI辅助工具：')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（1）工具名称：MiniMax-M2（Trae AI助手）')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（2）具体用途：用于Python代码编写与调试、报告文档格式调整与生成、图表绘制指导')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('（3）原创性说明：数据分析的理论框架、研究思路、分析方法由本人设计；数据处理过程、代码实现、结果分析为在AI辅助下独立完成；报告内容为本人撰写。')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

h16 = doc.add_heading('7. 附件', level=1)
run = h16.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('附件1：数据预处理与主成分分析Python代码')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

with open('d:/cursor练习/guqin/111/data_preprocessing.py', 'r', encoding='utf-8') as f:
    code_content = f.read()

p = doc.add_paragraph()
run = p.add_run(code_content)
set_chinese_font(run, '宋体', 8)
p.paragraph_format.first_line_indent = Cm(0)
p.paragraph_format.line_spacing = 1.0

p = doc.add_paragraph()
run = p.add_run('附件2：报告生成Python代码')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

with open('d:/cursor练习/guqin/111/generate_report.py', 'r', encoding='utf-8') as f:
    report_code = f.read()

p = doc.add_paragraph()
run = p.add_run(report_code)
set_chinese_font(run, '宋体', 8)
p.paragraph_format.first_line_indent = Cm(0)
p.paragraph_format.line_spacing = 1.0

p = doc.add_paragraph()
run = p.add_run('附件3：数据说明')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 预处理后数据.xlsx：经过2016年度筛选、去除负值和缺失值处理后的原始数据')
set_chinese_font(run, '宋体', 11)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 标准化数据.xlsx：经过Z-score标准化处理后的数据')
set_chinese_font(run, '宋体', 11)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 主成分分析结果汇总.xlsx：各主成分的方差贡献率和累计贡献率')
set_chinese_font(run, '宋体', 11)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('• 主成分载荷矩阵_95percent.xlsx、_90percent.xlsx、_85percent.xlsx：不同累计贡献率下的主成分载荷矩阵')
set_chinese_font(run, '宋体', 11)
p.paragraph_format.first_line_indent = Cm(0.5)

h17 = doc.add_heading('参考文献', level=1)
run = h17.runs[0]
set_chinese_font(run, '黑体', 16, bold=True)

p = doc.add_paragraph()
run = p.add_run('[1] 薛薇. 基于Python的数据分析与数据挖掘实战[M]. 北京: 人民邮电出版社, 2019.')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

p = doc.add_paragraph()
run = p.add_run('[2] 张文霖. 主成分分析在综合评价中的应用[J]. 统计与决策, 2005(10): 125-127.')
set_chinese_font(run, '宋体', 12)
p.paragraph_format.first_line_indent = Cm(0.5)

doc.save('d:/cursor练习/guqin/111/数据分析实验报告_final.docx')
print('报告已生成：数据分析实验报告_final.docx')
print('报告包含：')
print('1. 碎石图（图1）')
print('2. 各主成分方差贡献图（图2）')
print('3. 主成分载荷热力图（图3）')
print('4. Python代码作为附件')
