import pandas as pd
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import os
from datetime import datetime
import openpyxl
import sys
import re
import numpy as np


class PerformanceReportGenerator:
    def __init__(self, excel_file, template_file, assessment_file, output_folder):
        """
        初始化绩效报告生成器

        Args:
            excel_file: Excel数据文件路径（员工绩效数据）
            template_file: Word模板文件路径
            assessment_file: 绩效考核表文件路径（考核标准和等级规则）
            output_folder: 输出文件夹路径
        """
        self.excel_file = excel_file
        self.template_file = template_file
        self.assessment_file = assessment_file
        self.output_folder = output_folder

        # 验证输入文件是否存在
        self._validate_input_files()

        # 创建输出文件夹（如果不存在）
        if not os.path.exists(output_folder):
            os.makedirs(output_folder)
            print(f"✓ 已创建输出文件夹：{output_folder}")

        # 加载考核标准
        self.assessment_rules = self._load_assessment_rules()

        # 加载鼓励语库
        self.encouragements = self._load_encouragements()

    def _validate_input_files(self):
        """验证输入文件是否存在"""
        if not os.path.exists(self.excel_file):
            raise FileNotFoundError(f"Excel数据文件不存在：{self.excel_file}")

        if not os.path.exists(self.template_file):
            raise FileNotFoundError(f"Word模板文件不存在：{self.template_file}")

        if not os.path.exists(self.assessment_file):
            raise FileNotFoundError(f"绩效考核表文件不存在：{self.assessment_file}")

    def _load_assessment_rules(self):
        """
        加载绩效考核标准

        Returns:
            dict: 考核规则字典
        """
        try:
            # 读取绩效考核表
            df = pd.read_excel(self.assessment_file, sheet_name=None)

            rules = {}

            # 读取等级规则
            if '等级规则' in df:
                grade_df = df['等级规则']
                rules['grades'] = grade_df.to_dict('records')
                print(f"✓ 加载等级规则：{len(rules['grades'])}个等级")

            # 读取评分维度
            if '评分维度' in df:
                dimension_df = df['评分维度']
                rules['dimensions'] = dimension_df.to_dict('records')
                print(f"✓ 加载评分维度：{len(rules['dimensions'])}个维度")

            # 读取权重配置
            if '权重配置' in df:
                weight_df = df['权重配置']
                rules['weights'] = weight_df.to_dict('records')
                print(f"✓ 加载权重配置：{len(rules['weights'])}个权重")

            return rules

        except Exception as e:
            print(f"⚠️ 加载考核标准失败：{e}")
            return self._get_default_assessment_rules()

    def _load_encouragements(self):
        """
        加载鼓励语库

        Returns:
            dict: 鼓励语字典（按等级分类）
        """
        try:
            # 尝试从绩效考核表读取鼓励语
            df = pd.read_excel(self.assessment_file, sheet_name='鼓励语')
            encouragements = {}

            for _, row in df.iterrows():
                grade = row.get('绩效等级', '')
                message = row.get('鼓励语', '')
                if grade and message:
                    if grade not in encouragements:
                        encouragements[grade] = []
                    encouragements[grade].append(message)

            if encouragements:
                print(f"✓ 加载鼓励语：{sum(len(v) for v in encouragements.values())}条")
                return encouragements

        except:
            pass

        # 返回默认鼓励语
        return self._get_default_encouragements()

    def _get_default_assessment_rules(self):
        """获取默认考核规则"""
        return {
            'grades': [
                {'等级': 'S', '最低分': 95, '最高分': 100, '描述': '卓越', '颜色': '#FFD700'},
                {'等级': 'A', '最低分': 85, '最高分': 94, '描述': '优秀', '颜色': '#98FB98'},
                {'等级': 'B', '最低分': 75, '最高分': 84, '描述': '良好', '颜色': '#87CEEB'},
                {'等级': 'C', '最低分': 60, '最高分': 74, '描述': '合格', '颜色': '#DDA0DD'},
                {'等级': 'D', '最低分': 0, '最高分': 59, '描述': '待改进', '颜色': '#FFB6C1'}
            ]
        }

    def _get_default_encouragements(self):
        """获取默认鼓励语"""
        return {
            'S': [
                "表现卓越！你是团队的榜样，继续保持！",
                "超出预期，为公司创造了巨大价值！",
                "你的专业能力和敬业精神值得所有人学习！"
            ],
            'A': [
                "表现优秀！继续努力，向卓越迈进！",
                "工作成果显著，继续保持良好状态！",
                "你的努力和付出得到了充分认可！"
            ],
            'B': [
                "表现良好！继续加油，争取更好成绩！",
                "工作稳定，期待你更大的突破！",
                "保持进步态势，未来可期！"
            ],
            'C': [
                "基本达标，但还有提升空间，加油！",
                "相信你可以做得更好，继续努力！",
                "找出不足，制定计划，稳步提升！"
            ],
            'D': [
                "需要加倍努力，我们相信你可以！",
                "正视不足，积极改进，期待你的进步！",
                "别气馁，制定改进计划，我们一起努力！"
            ]
        }

    def calculate_performance_grade(self, employee_data):
        """
        根据考核标准计算绩效等级

        Args:
            employee_data: 员工数据字典

        Returns:
            dict: 包含等级和评语的字典
        """
        # 获取绩效评分（支持多个评分字段）
        score_fields = ['绩效评分', '绩效得分', '总分', 'score', 'performance_score']
        score = None

        for field in score_fields:
            if field in employee_data:
                score = float(employee_data[field])
                break

        if score is None:
            # 如果没有直接评分，尝试计算综合评分
            score = self._calculate_comprehensive_score(employee_data)

        # 根据规则确定等级
        grade_info = self._determine_grade(score)

        # 获取鼓励语
        encouragement = self._get_encouragement(grade_info['等级'], employee_data)

        return {
            '绩效等级': grade_info['等级'],
            '等级描述': grade_info['描述'],
            '等级颜色': grade_info.get('颜色', '#000000'),
            '绩效评分': score,
            '鼓励语': encouragement,
            '改进建议': self._generate_improvement_suggestions(employee_data, grade_info['等级'])
        }

    def _calculate_comprehensive_score(self, employee_data):
        """
        计算综合评分

        Args:
            employee_data: 员工数据字典

        Returns:
            float: 综合评分
        """
        # 如果有权重配置，使用权重计算
        if 'weights' in self.assessment_rules:
            total_score = 0
            total_weight = 0

            for weight in self.assessment_rules['weights']:
                dimension = weight.get('维度', '')
                weight_value = float(weight.get('权重', 0))

                if dimension in employee_data:
                    score = float(employee_data[dimension])
                    total_score += score * weight_value
                    total_weight += weight_value

            if total_weight > 0:
                return total_score / total_weight

        # 默认计算：使用常见字段的平均值
        score_fields = ['工作完成率', '出勤天数', '项目参与数', '培训完成数']
        scores = []

        for field in score_fields:
            if field in employee_data:
                # 对不同字段进行归一化处理
                value = float(employee_data[field])
                if field == '工作完成率':
                    scores.append(value)
                elif field == '出勤天数':
                    scores.append((value / 22) * 100)  # 假设标准出勤22天
                elif field == '项目参与数':
                    scores.append(min(value * 10, 100))  # 假设每个项目10分
                elif field == '培训完成数':
                    scores.append(min(value * 20, 100))  # 假设每个培训20分

        if scores:
            return sum(scores) / len(scores)

        return 75  # 默认返回中等分数

    def _determine_grade(self, score):
        """
        根据分数确定等级

        Args:
            score: 绩效分数

        Returns:
            dict: 等级信息
        """
        grades = self.assessment_rules.get('grades', self._get_default_assessment_rules()['grades'])

        for grade in grades:
            min_score = float(grade.get('最低分', 0))
            max_score = float(grade.get('最高分', 100))

            if min_score <= score <= max_score:
                return grade

        # 默认返回最后一个等级
        return grades[-1] if grades else {'等级': 'C', '描述': '合格'}

    def _get_encouragement(self, grade, employee_data):
        """
        获取个性化鼓励语

        Args:
            grade: 绩效等级
            employee_data: 员工数据

        Returns:
            str: 鼓励语
        """
        encouragements = self.encouragements.get(grade, self.encouragements.get('B', ['继续加油！']))

        # 随机选择一条鼓励语
        import random
        base_message = random.choice(encouragements)

        # 个性化定制
        name = employee_data.get('员工姓名', '')
        if name:
            base_message = f"{name}，{base_message}"

        # 根据具体表现添加针对性鼓励
        if '绩效评分' in employee_data:
            score = float(employee_data['绩效评分'])
            if score >= 95:
                base_message += " 你是团队的明星！"
            elif score >= 90:
                base_message += " 表现非常出色！"

        return base_message

    def _generate_improvement_suggestions(self, employee_data, grade):
        """
        生成改进建议

        Args:
            employee_data: 员工数据
            grade: 绩效等级

        Returns:
            str: 改进建议
        """
        suggestions = []

        # 检查各个维度的表现
        if '工作完成率' in employee_data:
            rate = float(employee_data['工作完成率'])
            if rate < 90:
                suggestions.append("提高工作完成率，确保任务按时交付")

        if '出勤天数' in employee_data:
            days = float(employee_data['出勤天数'])
            if days < 20:
                suggestions.append("注意出勤情况，保持良好的工作纪律")

        if '项目参与数' in employee_data:
            projects = float(employee_data['项目参与数'])
            if projects < 3:
                suggestions.append("积极参与更多项目，提升经验")

        if '培训完成数' in employee_data:
            trainings = float(employee_data['培训完成数'])
            if trainings < 3:
                suggestions.append("参加更多培训，提升专业技能")

        if grade in ['C', 'D']:
            if not suggestions:
                suggestions.append("制定个人发展计划，全面提升工作表现")
        elif grade in ['A', 'S']:
            if not suggestions:
                suggestions.append("保持优秀表现，同时帮助团队其他成员成长")
        else:
            if not suggestions:
                suggestions.append("继续保持，争取更大进步")

        return "；".join(suggestions) if suggestions else "无"

    def read_excel_data(self):
        """
        从Excel读取员工绩效数据

        Returns:
            DataFrame: 包含员工绩效数据的DataFrame
        """
        try:
            # 读取Excel文件
            df = pd.read_excel(self.excel_file)
            print(f"✓ 成功读取员工数据：{self.excel_file}")
            print(f"  共 {len(df)} 条记录，数据列：{', '.join(list(df.columns))}")
            return df
        except Exception as e:
            print(f"✗ 读取Excel文件失败：{e}")
            return None

    def fill_template(self, employee_data):
        """
        填充Word模板并保存

        Args:
            employee_data: 单个员工的数据（字典形式）

        Returns:
            str: 生成的报告文件路径
        """
        try:
            # 计算绩效等级和鼓励语
            grade_info = self.calculate_performance_grade(employee_data)

            # 合并所有数据
            merged_data = {**employee_data, **grade_info}

            # 打开模板文件
            doc = Document(self.template_file)

            # 遍历文档中的所有段落
            for paragraph in doc.paragraphs:
                self._replace_placeholders(paragraph, merged_data)

            # 遍历文档中的所有表格
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            self._replace_placeholders(paragraph, merged_data)

            # 遍历页眉和页脚
            for section in doc.sections:
                for paragraph in section.header.paragraphs:
                    self._replace_placeholders(paragraph, merged_data)
                for paragraph in section.footer.paragraphs:
                    self._replace_placeholders(paragraph, merged_data)

            # 生成文件名
            employee_name = employee_data.get('员工姓名', '未知')
            employee_id = employee_data.get('员工编号', '0000')
            grade = grade_info.get('绩效等级', '')

            # 清理文件名中的非法字符
            clean_name = re.sub(r'[\\/*?:"<>|]', "", employee_name)
            clean_id = re.sub(r'[\\/*?:"<>|]', "", str(employee_id))
            filename = f"{clean_id}_{clean_name}_{grade}_绩效报告.docx"
            filepath = os.path.join(self.output_folder, filename)

            # 保存文档
            doc.save(filepath)
            return filepath

        except Exception as e:
            print(f"✗ 生成报告失败（{employee_data.get('员工姓名', '未知')}）：{e}")
            return None

    def _replace_placeholders(self, paragraph, data):
        """
        替换段落中的占位符

        Args:
            paragraph: Word段落对象
            data: 替换数据字典
        """
        for key, value in data.items():
            placeholder = f"{{{{{key}}}}}"
            if placeholder in paragraph.text:
                for run in paragraph.runs:
                    if placeholder in run.text:
                        run.text = run.text.replace(placeholder, str(value))

    def generate_reports(self):
        """
        生成所有员工的绩效报告

        Returns:
            list: 生成的报告文件路径列表
        """
        # 读取Excel数据
        df = self.read_excel_data()
        if df is None or df.empty:
            print("✗ 错误：没有读取到数据")
            return []

        # 将DataFrame转换为字典列表
        employees_data = df.to_dict('records')

        print(f"\n开始生成绩效报告，共 {len(employees_data)} 名员工...")
        print("-" * 50)

        # 为每个员工生成报告
        generated_files = []
        success_count = 0
        fail_count = 0

        for i, employee in enumerate(employees_data, 1):
            # 添加生成日期
            employee['生成日期'] = datetime.now().strftime('%Y年%m月%d日')

            # 显示进度
            print(f"[{i}/{len(employees_data)}] 正在处理：{employee.get('员工姓名', '未知')}", end=" ")

            filepath = self.fill_template(employee)
            if filepath:
                generated_files.append(filepath)
                success_count += 1
                print("✓")
            else:
                fail_count += 1
                print("✗")

        print("-" * 50)
        print(f"📊 统计结果：成功 {success_count} 份，失败 {fail_count} 份")
        print(f"📁 报告保存在：{os.path.abspath(self.output_folder)}")

        return generated_files


def create_assessment_template():
    """创建绩效考核表模板"""
    print("\n📝 正在创建绩效考核表模板...")

    # 创建Excel文件，包含多个工作表
    with pd.ExcelWriter('绩效考核表.xlsx', engine='openpyxl') as writer:
        # 等级规则
        grade_data = {
            '等级': ['S', 'A', 'B', 'C', 'D'],
            '最低分': [95, 85, 75, 60, 0],
            '最高分': [100, 94, 84, 74, 59],
            '描述': ['卓越', '优秀', '良好', '合格', '待改进'],
            '颜色': ['#FFD700', '#98FB98', '#87CEEB', '#DDA0DD', '#FFB6C1']
        }
        pd.DataFrame(grade_data).to_excel(writer, sheet_name='等级规则', index=False)

        # 评分维度
        dimension_data = {
            '维度': ['工作完成率', '出勤天数', '项目参与数', '培训完成数', '团队协作'],
            '说明': ['任务完成情况', '出勤记录', '参与项目数量', '培训完成数量', '团队合作表现'],
            '满分': [100, 100, 100, 100, 100]
        }
        pd.DataFrame(dimension_data).to_excel(writer, sheet_name='评分维度', index=False)

        # 权重配置
        weight_data = {
            '维度': ['工作完成率', '出勤天数', '项目参与数', '培训完成数', '团队协作'],
            '权重': [0.3, 0.2, 0.2, 0.15, 0.15]
        }
        pd.DataFrame(weight_data).to_excel(writer, sheet_name='权重配置', index=False)

        # 鼓励语库
        encouragement_data = {
            '绩效等级': ['S', 'S', 'A', 'A', 'B', 'B', 'C', 'C', 'D', 'D'],
            '鼓励语': [
                '表现卓越！你是团队的榜样！',
                '超出预期，为公司创造巨大价值！',
                '表现优秀！继续努力！',
                '工作成果显著，值得肯定！',
                '表现良好，继续加油！',
                '稳定进步，期待突破！',
                '基本达标，还有提升空间',
                '相信你可以做得更好！',
                '需要加倍努力，我们支持你！',
                '正视不足，积极改进！'
            ]
        }
        pd.DataFrame(encouragement_data).to_excel(writer, sheet_name='鼓励语', index=False)

    print("✓ 已创建绩效考核表：绩效考核表.xlsx")
    return '绩效考核表.xlsx'


def interactive_mode():
    """交互式模式"""
    print("=" * 60)
    print("📋 员工绩效报告生成器 - 交互式模式（增强版）")
    print("=" * 60)

    # 询问用户是否需要创建示例文件
    create_example = input("\n是否需要创建示例文件？(y/n) [默认：n]: ").strip().lower()
    if create_example == 'y':
        # 创建员工数据
        excel_data = {
            '员工编号': ['EMP001', 'EMP002', 'EMP003', 'EMP004', 'EMP005'],
            '员工姓名': ['张三', '李四', '王五', '赵六', '孙七'],
            '部门': ['销售部', '技术部', '市场部', '人事部', '财务部'],
            '职位': ['销售经理', '高级工程师', '市场专员', '人事主管', '财务分析师'],
            '绩效评分': [96, 82, 88, 75, 91],
            '工作完成率': [98, 92, 95, 85, 94],
            '出勤天数': [22, 21, 22, 20, 21],
            '项目参与数': [5, 8, 4, 3, 6],
            '培训完成数': [4, 6, 3, 2, 5],
            '领导评价': [
                '业绩突出，团队协作能力强',
                '技术能力优秀，项目交付质量高',
                '市场开拓能力强，客户反馈好',
                '人事管理规范，员工满意度高',
                '财务分析准确，成本控制到位'
            ]
        }

        excel_path = '员工绩效数据.xlsx'
        pd.DataFrame(excel_data).to_excel(excel_path, index=False)
        print(f"✓ 已创建员工数据：{excel_path}")

        # 创建绩效考核表
        assessment_path = create_assessment_template()

        # 创建Word模板
        doc = Document()
        title = doc.add_heading('员工绩效报告', 0)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_heading('基本信息', level=1)
        doc.add_paragraph('员工编号：{{员工编号}}')
        doc.add_paragraph('员工姓名：{{员工姓名}}')
        doc.add_paragraph('部门：{{部门}}')
        doc.add_paragraph('职位：{{职位}}')

        doc.add_heading('绩效评定', level=1)
        doc.add_paragraph('绩效等级：{{绩效等级}}（{{等级描述}}）')
        doc.add_paragraph('绩效评分：{{绩效评分}}分')

        doc.add_heading('绩效数据', level=1)
        table = doc.add_table(rows=5, cols=2)
        table.style = 'Table Grid'
        table.cell(0, 0).text = '工作完成率'
        table.cell(0, 1).text = '{{工作完成率}}%'
        table.cell(1, 0).text = '出勤天数'
        table.cell(1, 1).text = '{{出勤天数}}天'
        table.cell(2, 0).text = '项目参与数'
        table.cell(2, 1).text = '{{项目参与数}}个'
        table.cell(3, 0).text = '培训完成数'
        table.cell(3, 1).text = '{{培训完成数}}个'
        table.cell(4, 0).text = '领导评价'
        table.cell(4, 1).text = '{{领导评价}}'

        doc.add_heading('鼓励与建议', level=1)
        doc.add_paragraph('{{鼓励语}}')
        doc.add_paragraph('改进建议：{{改进建议}}')

        doc.add_paragraph('')
        doc.add_paragraph('报告生成日期：{{生成日期}}')

        template_path = '绩效报告模板.docx'
        doc.save(template_path)
        print(f"✓ 已创建Word模板：{template_path}")

        print("\n✅ 所有示例文件创建完成！")
        excel_file = excel_path
        template_file = template_path
        assessment_file = assessment_path

        use_example = input("\n是否使用这些示例文件继续？(y/n) [默认：y]: ").strip().lower()
        if use_example == 'n':
            excel_file = None
            template_file = None
            assessment_file = None
    else:
        excel_file = None
        template_file = None
        assessment_file = None

    print("\n📂 请指定输入文件路径")
    print("-" * 40)

    # 获取员工数据文件
    while True:
        if not excel_file:
            excel_file = input("请输入员工绩效数据文件路径: ").strip()
            if not os.path.exists(excel_file):
                print(f"❌ 文件不存在：{excel_file}")
                continue
            if not excel_file.endswith(('.xlsx', '.xls')):
                print("❌ 文件必须为Excel格式（.xlsx或.xls）")
                continue
        else:
            print(f"员工数据文件：{excel_file}")
            break

    # 获取绩效考核表
    while True:
        if not assessment_file:
            assessment_file = input("请输入绩效考核表文件路径: ").strip()
            if not os.path.exists(assessment_file):
                print(f"❌ 文件不存在：{assessment_file}")
                continue
            if not assessment_file.endswith(('.xlsx', '.xls')):
                print("❌ 文件必须为Excel格式（.xlsx或.xls）")
                continue
        else:
            print(f"绩效考核表：{assessment_file}")
            break

    # 获取Word模板
    while True:
        if not template_file:
            template_file = input("请输入Word模板文件路径: ").strip()
            if not os.path.exists(template_file):
                print(f"❌ 文件不存在：{template_file}")
                continue
            if not template_file.endswith('.docx'):
                print("❌ 文件必须为Word格式（.docx）")
                continue
        else:
            print(f"Word模板：{template_file}")
            break

    # 获取输出文件夹
    output_folder = input("\n请输入输出文件夹路径 [默认：绩效报告输出]: ").strip()
    if not output_folder:
        output_folder = '绩效报告输出'

    # 确认信息
    print("\n📋 请确认以下信息：")
    print("-" * 40)
    print(f"员工数据文件：{excel_file}")
    print(f"绩效考核表：{assessment_file}")
    print(f"Word模板：{template_file}")
    print(f"输出文件夹：{output_folder}")
    print("-" * 40)

    confirm = input("\n确认开始生成？(y/n) [默认：y]: ").strip().lower()
    if confirm == 'n':
        print("操作已取消")
        return

    try:
        # 创建报告生成器
        generator = PerformanceReportGenerator(
            excel_file=excel_file,
            template_file=template_file,
            assessment_file=assessment_file,
            output_folder=output_folder
        )

        # 生成报告
        generated_files = generator.generate_reports()

        if generated_files:
            print(f"\n✅ 所有报告已生成完毕！")

            open_folder = input("\n是否打开输出文件夹？(y/n) [默认：n]: ").strip().lower()
            if open_folder == 'y':
                if sys.platform == 'win32':
                    os.startfile(output_folder)
                elif sys.platform == 'darwin':
                    os.system(f'open "{output_folder}"')
                else:
                    os.system(f'xdg-open "{output_folder}"')
        else:
            print("\n❌ 未生成任何报告，请检查输入文件。")

    except FileNotFoundError as e:
        print(f"\n❌ 文件错误：{e}")
    except Exception as e:
        print(f"\n❌ 程序执行出错：{e}")
        import traceback
        traceback.print_exc()


import subprocess


def open_file(filepath):
    """用系统默认程序打开文件"""
    try:
        if sys.platform == 'win32':
            os.startfile(filepath)
        elif sys.platform == 'darwin':  # macOS
            subprocess.run(['open', filepath])
        else:  # Linux
            subprocess.run(['xdg-open', filepath])
        print(f"已打开：{filepath}")
    except Exception as e:
        print(f"无法打开文件：{e}")


def create_template_example():
    """创建示例Excel和Word模板，并询问是否打开模板"""
    # ... 原有代码 ...
    template_path = '绩效报告模板.docx'
    # ... 保存模板 ...

    print("\n是否立即打开Word模板进行查看/编辑？(y/n) [默认：n]: ", end='')
    choice = input().strip().lower()
    if choice == 'y':
        open_file(template_path)

    return excel_path, template_path


def create_assessment_template():
    """创建绩效考核表模板，并询问是否打开"""
    filepath = '绩效考核表.xlsx'
    # ... 原有代码 ...

    print("\n是否立即打开绩效考核表进行查看/编辑？(y/n) [默认：n]: ", end='')
    choice = input().strip().lower()
    if choice == 'y':
        open_file(filepath)

    return filepath

def main():
    """主函数"""
    # 检查依赖
    required_packages = ['pandas', 'docx', 'openpyxl']
    missing_packages = []

    for package in required_packages:
        try:
            __import__(package)
        except ImportError:
            missing_packages.append(package)

    if missing_packages:
        print("❌ 缺少必要的Python库：")
        for package in missing_packages:
            print(f"  - {package}")
        print("\n请运行以下命令安装：")
        print(f"pip install {' '.join(missing_packages)}")
        return

    # 进入交互式模式
    interactive_mode()



if __name__ == "__main__":
    main()