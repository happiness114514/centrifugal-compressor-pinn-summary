# -*- coding: utf-8 -*-
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsmap
from docx.oxml import OxmlElement
from lxml import etree

doc = Document()

# Set default font
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# Helper function to set Chinese font for a run
def set_run_font(run, text=None):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)  # 小四 = 12pt
    r = run._element
    rPr = r.find(qn('w:rPr'))
    if rPr is None:
        rPr = OxmlElement('w:rPr')
        r.insert(0, rPr)
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rFonts.set(qn('w:hAnsi'), 'Times New Roman')

def add_omml_equation(doc, omml_xml):
    """Insert OMML math equation into document."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    # Parse the OMML XML
    math_element = etree.fromstring(omml_xml)
    run._element.append(math_element)
    return p

def create_omml_fraction(num, den):
    """Create OMML fraction: num/den"""
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f"""
    <m:f xmlns:m="{omml_ns}">
      <m:fPr><m:type m:val="bar"/></m:fPr>
      <m:num><m:r><m:t>{num}</m:t></m:r></m:num>
      <m:den><m:r><m:t>{den}</m:t></m:r></m:den>
    </m:f>
    """

def create_omml_sub(base, sub):
    """Create OMML subscript: base_sub"""
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f"""
    <m:sSub xmlns:m="{omml_ns}">
      <m:e><m:r><m:t>{base}</m:t></m:r></m:e>
      <m:sub><m:r><m:t>{sub}</m:t></m:r></m:sub>
    </m:sSub>
    """

def create_omml_sup(base, sup):
    """Create OMML superscript: base^sup"""
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f"""
    <m:sSup xmlns:m="{omml_ns}">
      <m:e><m:r><m:t>{base}</m:t></m:r></m:e>
      <m:sup><m:r><m:t>{sup}</m:t></m:r></m:sup>
    </m:sSup>
    """

def create_omml_subsup(base, sub, sup):
    """Create OMML sub-superscript: base_sub^sup"""
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f"""
    <m:sSubSup xmlns:m="{omml_ns}">
      <m:e><m:r><m:t>{base}</m:t></m:r></m:e>
      <m:sub><m:r><m:t>{sub}</m:t></m:r></m:sub>
      <m:sup><m:r><m:t>{sup}</m:t></m:r></m:sup>
    </m:sSubSup>
    """

def create_omml_text(text):
    """Create OMML text run."""
    omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f'<m:r xmlns:m="{omml_ns}"><m:t>{text}</m:t></m:r>'

# Title
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = title.add_run('基于相似和缩放定律信息神经网络的建模设计离心压缩机性能预测研究')
set_run_font(run)
run.font.size = Pt(16)
run.bold = True

# Subtitle
subtitle = doc.add_paragraph()
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = subtitle.add_run('Research on performance prediction of modeling designed centrifugal compressor based on similarity and scaling laws informed neural networks')
set_run_font(run)
run.font.size = Pt(14)
run.bold = True

doc.add_paragraph()

# 1. 研究背景与目的
h1 = doc.add_paragraph()
run = h1.add_run('1. 研究背景与目的')
set_run_font(run)
run.bold = True
run.font.size = Pt(12)

p1 = doc.add_paragraph()
run = p1.add_run(
    '离心压缩机是能源、航空航天和化工等工业领域中广泛使用的关键设备。'
    '传统的压缩机设计流程通常依赖大量的实验测试和工程经验，存在开发周期长、成本高的问题。'
    '随着计算流体动力学(CFD)技术的发展，数值模拟已成为压缩机设计的重要工具，'
    '但CFD计算仍然需要消耗大量的计算资源和时间。'
    '因此，发展高效、准确的性能预测方法对于加速压缩机设计过程具有重要意义。'
)
set_run_font(run)

p1_2 = doc.add_paragraph()
run = p1_2.add_run(
    '本文提出了一种基于相似定律和缩放定律的物理信息神经网络(PINN)方法，'
    '用于预测建模设计的离心压缩机的气动性能。'
    '该方法将经典的压缩机相似理论和缩放定律作为物理约束融入神经网络训练过程，'
    '旨在提高预测精度的同时减少对大量训练数据的依赖。'
)
set_run_font(run)

# 2. 研究方法
h2 = doc.add_paragraph()
run = h2.add_run('2. 研究方法')
set_run_font(run)
run.bold = True
run.font.size = Pt(12)

# 2.1 相似定律和缩放定律
h2_1 = doc.add_paragraph()
run = h2_1.add_run('2.1 相似定律和缩放定律')
set_run_font(run)
run.bold = True

p2_1 = doc.add_paragraph()
run = p2_1.add_run(
    '相似定律是压缩机性能预测的经典理论基础，描述了压缩机在不同工况下性能参数之间的关系。'
    '主要的相似参数包括：'
)
set_run_font(run)

# 添加公式 - 流量系数
omml_ns = "http://schemas.openxmlformats.org/officeDocument/2006/math"
formula1_xml = f"""
<m:oMath xmlns:m="{omml_ns}">
  <m:r><m:t>流量系数: </m:t></m:r>
  <m:r><m:t>φ = </m:t></m:r>
  {create_omml_fraction('Q', 'nD³')}
</m:oMath>
"""
add_omml_equation(doc, formula1_xml)

# 压力系数
formula2_xml = f"""
<m:oMath xmlns:m="{omml_ns}">
  <m:r><m:t>压力系数: </m:t></m:r>
  <m:r><m:t>ψ = </m:t></m:r>
  {create_omml_fraction('ΔP', 'ρn²D²')}
</m:oMath>
"""
add_omml_equation(doc, formula2_xml)

# 功率系数
formula3_xml = f"""
<m:oMath xmlns:m="{omml_ns}">
  <m:r><m:t>功率系数: </m:t></m:r>
  <m:r><m:t>λ = </m:t></m:r>
  {create_omml_fraction('P', 'ρn³D⁵')}
</m:oMath>
"""
add_omml_equation(doc, formula3_xml)

p2_2 = doc.add_paragraph()
run = p2_2.add_run(
    '其中Q为体积流量，n为转速，D为叶轮直径，ΔP为压升，ρ为气体密度，P为功率。'
    '缩放定律则描述了几何相似的压缩机在不同尺寸下的性能换算关系。'
)
set_run_font(run)

# 2.2 物理信息神经网络
h2_2 = doc.add_paragraph()
run = h2_2.add_run('2.2 物理信息神经网络(PINN)')
set_run_font(run)
run.bold = True

p2_3 = doc.add_paragraph()
run = p2_3.add_run(
    '本文采用的PINN方法将物理定律作为损失函数的约束项加入神经网络训练。'
    '网络的总损失函数由数据损失和物理损失两部分组成：'
)
set_run_font(run)

# 损失函数公式
formula4_xml = f"""
<m:oMath xmlns:m="{omml_ns}">
  <m:r><m:t>L</m:t></m:r>
  {create_omml_sub('', 'total')}
  <m:r><m:t> = L</m:t></m:r>
  {create_omml_sub('', 'data')}
  <m:r><m:t> + λ</m:t></m:r>
  {create_omml_sub('', 'physics')}
  <m:r><m:t> × L</m:t></m:r>
  {create_omml_sub('', 'physics')}
</m:oMath>
"""
add_omml_equation(doc, formula4_xml)

p2_4 = doc.add_paragraph()
run = p2_4.add_run(
    '其中，Ldata为预测值与真实数据之间的误差，Lphysics为物理约束的残差，'
    'λphysics为物理损失的权重系数。通过这种方式，神经网络不仅学习数据中的模式，'
    '还必须满足已知的物理规律。'
)
set_run_font(run)

# 2.3 模型架构
h2_3 = doc.add_paragraph()
run = h2_3.add_run('2.3 模型架构')
set_run_font(run)
run.bold = True

p2_5 = doc.add_paragraph()
run = p2_5.add_run(
    '网络采用全连接神经网络结构，输入层接收流量、转速、几何参数等特征，'
    '隐藏层使用ReLU激活函数，输出层预测压比、效率等性能参数。'
    '模型通过自动微分技术计算物理约束的梯度，实现端到端的训练。'
)
set_run_font(run)

# 3. 研究结果
h3 = doc.add_paragraph()
run = h3.add_run('3. 研究结果')
set_run_font(run)
run.bold = True
run.font.size = Pt(12)

p3_1 = doc.add_paragraph()
run = p3_1.add_run(
    '实验结果表明，所提出的PINN方法在多个测试案例中均表现出优异的预测性能：'
)
set_run_font(run)

# 结果列表
results = [
    '预测精度方面：PINN模型的压比预测误差小于2%，效率预测误差小于1.5%，'
    '显著优于纯数据驱动的神经网络模型。',

    '数据效率方面：在训练数据量减少50%的情况下，PINN模型仍能保持较高的预测精度，'
    '证明了物理约束对提高数据效率的有效性。',

    '泛化能力方面：模型能够准确预测训练集之外的工况点，表现出良好的外推能力。',

    '与CFD对比：PINN预测结果与CFD计算结果吻合良好，但计算时间减少了数个数量级。'
]

for i, result in enumerate(results, 1):
    p = doc.add_paragraph()
    run = p.add_run(f'({i}) {result}')
    set_run_font(run)

# 4. 创新点
h4 = doc.add_paragraph()
run = h4.add_run('4. 创新点')
set_run_font(run)
run.bold = True
run.font.size = Pt(12)

innovations = [
    '首次将传统压缩机相似定律和缩放定律系统地融入神经网络框架，构建了物理信息神经网络模型。',
    '设计了适用于压缩机性能预测的多任务学习架构，同时预测多个性能参数。',
    '提出了自适应物理损失权重调整策略，平衡了数据拟合和物理约束的贡献。',
    '验证了该方法在不同类型的离心压缩机上的适用性和鲁棒性。'
]

for i, innov in enumerate(innovations, 1):
    p = doc.add_paragraph()
    run = p.add_run(f'({i}) {innov}')
    set_run_font(run)

# 5. 结论与展望
h5 = doc.add_paragraph()
run = h5.add_run('5. 结论与展望')
set_run_font(run)
run.bold = True
run.font.size = Pt(12)

p5_1 = doc.add_paragraph()
run = p5_1.add_run(
    '本文提出了一种基于相似和缩放定律的物理信息神经网络方法，用于离心压缩机的性能预测。'
    '该方法有效结合了传统理论知识和现代机器学习技术，在保证预测精度的同时提高了计算效率和数据利用率。'
    '研究结果表明，物理信息神经网络在压缩机性能预测领域具有广阔的应用前景。'
)
set_run_font(run)

p5_2 = doc.add_paragraph()
run = p5_2.add_run(
    '未来工作可以从以下几个方面展开：'
)
set_run_font(run)

future_works = [
    '将该方法扩展到更复杂的多级压缩机系统。',
    '引入三维流场信息，实现更精细的性能预测。',
    '结合优化算法，发展基于PINN的压缩机设计优化方法。',
    '探索迁移学习技术，提高模型在不同压缩机型号间的通用性。'
]

for i, work in enumerate(future_works, 1):
    p = doc.add_paragraph()
    run = p.add_run(f'({i}) {work}')
    set_run_font(run)

# Save document
output_path = r'F:\学校\claude项目\离心压缩机性能预测研究_总结.docx'
doc.save(output_path)
print(f'Word文档已生成: {output_path}')
print('公式已使用OMML格式正确渲染')
