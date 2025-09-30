import os
import datetime
from ctypes import *
from PyQt5.Qt import *
from docx import Document
from tanhua_pane import Ui_Form
from docxtpl import DocxTemplate
import win32com.client
import pandas as pd
import subprocess
import json


class tanhua_pane(QWidget, Ui_Form):

    def __init__(self, parent=None, *args, **kwargs):
        super().__init__(parent, *args, **kwargs)
        self.setupUi(self)
        self.company_pane.setEditable(True)
        self.dict = {}  # 用于存储案件相关数据
        self.init_paths()

        # 初始化案本号计数器
        self._daily_counter = 1
        self.load_counter()

        self.current_case_folder = None
        self.current_person_name = ""  # 当前本人姓名
        self.case_versions = {}  # 存储同名案件的版本号

        # 获取界面上的复选框控件
        self.death_case_checkbox = self.findChild(QCheckBox, "deathCaseCheckbox")
        self.personal_application_checkbox = self.findChild(QCheckBox, "personalApplicationCheckbox")

        # 连接信号
        self.death_case_checkbox.stateChanged.connect(self.on_case_type_changed)
        self.personal_application_checkbox.stateChanged.connect(self.on_case_type_changed)

        # 初始化字典字段
        self.dict['案件性质'] = "工伤案件"
        self.dict['申请类型'] = "单位申请"

        # 连接公司相关信号
        self.company_pane.currentTextChanged.connect(self.company)
        self.construction_company.currentTextChanged.connect(self.sync_employer_to_dict)
        self.constuction_plant.currentTextChanged.connect(self.c_plant)

        # 创建要用到的文件夹
        if not os.path.exists(self.BASE_PATH):
            os.makedirs(self.BASE_PATH)

        # 初始化案件类型下拉框
        self.comboBox.addItem("1.普通案件（工伤保险条例第十四条第一款）")
        self.comboBox.addItem("2.工作前后案件（工伤保险条例第十四条第二款）")
        self.comboBox.addItem("3.暴力伤害案件（工伤保险条例第十四条第三款）")
        self.comboBox.addItem("4.患职业病案件（工伤保险条例第十四条第四款）")
        self.comboBox.addItem("5.因工外出案件（工伤保险条例第十四条第五款）")
        self.comboBox.addItem("6.上下班时案件（工伤保险条例第十四条第六款）")

        # 初始化组合框
        file = pd.read_excel(os.path.join(self.TEMPLATE_PATH, '公司名称汇总.xlsx'))
        self.items_list = file['公司名称汇总'].tolist()
        file1 = pd.read_excel(os.path.join(self.TEMPLATE_PATH, '用人单位汇总.xlsx'))
        self.items_list1 = file1['用人单位汇总'].tolist()
        file2 = pd.read_excel(os.path.join(self.TEMPLATE_PATH, '工地名称汇总.xlsx'))
        self.items_list2 = file2['工地名称汇总'].tolist()
        self.init_combobox_data()
        self.init_comboboxes()

        # 绑定身份证输入框的事件
        self.idnumer_pane.editingFinished.connect(self.on_id_input_finished)

        # 设置测试数据
        self.setup_test_data()

    def get_case_folder_path(self, person_name):
        """
        获取案件文件夹路径
        :param person_name: 本人姓名
        :return: 文件夹路径
        """
        # 检查是否已经有同名案件
        if person_name in self.case_versions:
            version = self.case_versions[person_name]
            folder_name = f"{person_name}{version:02d}"  # 使用两位数版本号
        else:
            # 检查BASE_PATH中是否已存在同名文件夹
            existing_folders = [f for f in os.listdir(self.BASE_PATH)
                                if f.startswith(person_name) and os.path.isdir(os.path.join(self.BASE_PATH, f))]

            if existing_folders:
                # 找出最大的版本号
                max_version = 0
                for folder in existing_folders:
                    # 提取版本号（去掉姓名部分，取数字）
                    version_str = folder.replace(person_name, "").strip()
                    if version_str.isdigit():
                        version = int(version_str)
                        if version > max_version:
                            max_version = version

                version = max_version + 1
            else:
                version = 1

            self.case_versions[person_name] = version
            folder_name = f"{person_name}{version:02d}"

        return os.path.join(self.BASE_PATH, folder_name)

    def load_counter(self):
        """加载案本号计数器"""
        counter_file = os.path.join(self.BASE_PATH, 'case_counter.json')
        try:
            if os.path.exists(counter_file):
                with open(counter_file, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    current_date = datetime.datetime.now().strftime("%Y%m%d")

                    # 如果是同一天，继续计数；否则重置
                    if data.get('date') == current_date:
                        self._daily_counter = data.get('counter', 1)
                    else:
                        self._daily_counter = 1
            print(f"📊 案本号计数器加载完成: {self._daily_counter}")
        except Exception as e:
            print(f"❌ 加载计数器失败，使用默认值: {e}")
            self._daily_counter = 1

    def save_counter(self):
        """保存案本号计数器"""
        counter_file = os.path.join(self.BASE_PATH, 'case_counter.json')
        try:
            data = {
                'date': datetime.datetime.now().strftime("%Y%m%d"),
                'counter': self._daily_counter
            }
            with open(counter_file, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            print(f"💾 案本号计数器已保存: {self._daily_counter}")
        except Exception as e:
            print(f"❌ 保存计数器失败: {e}")

    def handle_personal_application(self):
        """处理个人申请案件的特殊逻辑"""
        # 检查是否已经填写了单位不配合的情况
        if '单位配合情况' not in self.dict:
            # 可以弹出一个对话框让用户填写单位不配合的详细信息
            self.collect_company_cooperation_info()

        self.dict['申请原因'] = "单位不配合工伤认定"

    def handle_death_case(self):
        """处理工亡案件的特殊逻辑"""
        # 确保工亡案件有必要的字段
        required_fields = ['死亡时间', '死亡原因', '医院诊断']
        for field in required_fields:
            if field not in self.dict:
                self.dict[field] = "待补充"

        # 工亡案件可能需要额外的证明材料
        self.dict['需要材料'] = "死亡证明、抢救记录、诊断证明等"

    def collect_company_cooperation_info(self):
        """收集单位不配合情况信息"""
        # 这里可以简单地在字典中设置默认值
        # 或者你可以创建一个更复杂的对话框来收集详细信息
        self.dict['单位配合情况'] = {
            '提供材料': '否',
            '配合调查': '否',
            '承认事实': '否',
            '沟通记录': '多次联系未果',
            '不配合原因': '单位拒绝配合'
        }

    def on_case_type_changed(self):
        """当案件类型选择改变时调用"""
        is_death_case = self.death_case_checkbox.isChecked()
        is_personal = self.personal_application_checkbox.isChecked()

        # 更新字典
        self.dict['案件性质'] = "工亡案件" if is_death_case else "工伤案件"
        self.dict['申请类型'] = "个人申请" if is_personal else "单位申请"

        # 调试输出
        print(f"📋 案件配置更新: 性质={self.dict['案件性质']}, 类型={self.dict['申请类型']}")

        # 根据选择情况更新界面提示
        self.update_case_type_hint()

    def update_case_type_hint(self):
        """更新案件类型提示信息"""
        is_death_case = self.death_case_checkbox.isChecked()
        is_personal = self.personal_application_checkbox.isChecked()

        hint_text = "当前案件类型: "

        if is_death_case and is_personal:
            hint_text += "个人申请的工亡案件"
        elif is_death_case:
            hint_text += "单位申请的工亡案件"
        elif is_personal:
            hint_text += "个人申请的工伤案件"
        else:
            hint_text += "单位申请的工伤案件"

        # 显示提示信息（假设你有一个QLabel用于显示提示）
        hint_label = self.findChild(QLabel, "labelCaseHint")
        if hint_label:
            hint_label.setText(hint_text)

    def insert_self_introduction_and_questions(self, case_type, role_type="本人"):
        """
        在特定位置插入自我介绍和问题，保持基本格式一致
        所有案件都插入自我介绍，只有特殊案件才插入额外问题
        """
        from docx import Document
        import tempfile
        import shutil

        # 创建临时文件
        temp_path = os.path.join(tempfile.gettempdir(),
                                 f"temp_template_{datetime.datetime.now().strftime('%Y%m%d%H%M%S')}.docx")

        # 复制原模板到临时文件
        shutil.copy2(self.open_file_path, temp_path)

        # 读取临时模板
        doc = Document(temp_path)

        # ==================== 所有案件都需要插入自我介绍 ====================
        # 获取自我介绍
        if role_type == "证人":
            self_intro = self.get_witness_introduction()
        elif role_type == "法人":
            self_intro = self.get_legal_person_introduction()
        else:
            self_intro = self.get_self_introduction()

            # 插入自我介绍到固定问题后面
        found_intro = False
        target_question = "问：请介绍一下你的姓名、住址、工作单位以及从事的工作？"

        for i, paragraph in enumerate(doc.paragraphs):
            if target_question in paragraph.text:
                # 找到目标问题段落作为格式参考
                format_paragraph = doc.paragraphs[i]

                # 在下一段落前插入新段落
                if i + 1 < len(doc.paragraphs):
                    new_paragraph = doc.paragraphs[i + 1].insert_paragraph_before("")
                else:
                    new_paragraph = doc.add_paragraph("")

                # 添加带下划线的自我介绍文本
                run = new_paragraph.add_run(self_intro)
                run.underline = True  # 设置下划线

                # 复制其他基本格式
                self.copy_basic_format(format_paragraph, new_paragraph)

                found_intro = True
                break

        if not found_intro:
            # 如果没找到，在开头插入
            if doc.paragraphs:
                format_paragraph = doc.paragraphs[0]  # 使用第一个段落作为格式参考
                new_paragraph = doc.paragraphs[0].insert_paragraph_before(self_intro)
                self.copy_basic_format(format_paragraph, new_paragraph)
            else:
                doc.add_paragraph(self_intro)

        # ==================== 只有特殊案件才插入额外问题 ====================
        is_death_case, is_personal = self.get_current_case_config()

        if is_death_case or is_personal:
            # 根据案件类型和角色获取问题模板
            basic_questions = self.get_basic_question_template(case_type, role_type)

            # 找到格式参考段落（使用最后一个段落）
            format_paragraph = doc.paragraphs[-1] if doc.paragraphs else None

            # 插入其它问题
            found_other = False
            for i, paragraph in enumerate(doc.paragraphs):
                if "有没有其它问题" in paragraph.text:
                    format_paragraph = paragraph  # 使用当前段落作为格式参考
                    insert_index = i + 1

                    for qa in basic_questions:
                        # 处理回答文本
                        answer_with_data = qa["answer_hint"]
                        for key, value in self.dict.items():
                            if value:
                                placeholder = "{" + key + "}"
                                answer_with_data = answer_with_data.replace(placeholder, str(value))

                        # 插入问题
                        question_para = doc.paragraphs[insert_index].insert_paragraph_before(qa["question"])
                        if format_paragraph:
                            self.copy_basic_format(format_paragraph, question_para)
                        insert_index += 1

                        # 插入回答
                        answer_para = doc.paragraphs[insert_index].insert_paragraph_before(answer_with_data)
                        if format_paragraph:
                            self.copy_basic_format(format_paragraph, answer_para)
                        insert_index += 1

                        # 插入空行
                        empty_para = doc.paragraphs[insert_index].insert_paragraph_before("")
                        if format_paragraph:
                            self.copy_basic_format(format_paragraph, empty_para)
                        insert_index += 1

                    found_other = True
                    break

            if not found_other and basic_questions:
                # 在文档末尾插入
                for qa in basic_questions:
                    # 处理回答文本
                    answer_with_data = qa["answer_hint"]
                    for key, value in self.dict.items():
                        if value:
                            placeholder = "{" + key + "}"
                            answer_with_data = answer_with_data.replace(placeholder, str(value))

                    # 插入问题
                    question_para = doc.add_paragraph(qa["question"])
                    if format_paragraph:
                        self.copy_basic_format(format_paragraph, question_para)

                    # 插入回答
                    answer_para = doc.add_paragraph(answer_with_data)
                    if format_paragraph:
                        self.copy_basic_format(format_paragraph, answer_para)

                    # 插入空行
                    empty_para = doc.add_paragraph("")
                    if format_paragraph:
                        self.copy_basic_format(format_paragraph, empty_para)

        # 保存修改后的模板
        doc.save(temp_path)
        return temp_path

    def copy_basic_format(self, source_paragraph, target_paragraph):
        """
        复制基本段落格式（对齐方式和字体）
        """
        try:
            # 复制段落对齐方式
            target_paragraph.paragraph_format.alignment = source_paragraph.paragraph_format.alignment

            # 复制段落间距
            target_paragraph.paragraph_format.space_before = source_paragraph.paragraph_format.space_before
            target_paragraph.paragraph_format.space_after = source_paragraph.paragraph_format.space_after

            # 如果有文字内容，复制字体格式
            if source_paragraph.runs and target_paragraph.runs:
                source_run = source_paragraph.runs[0]  # 使用第一个run作为参考
                target_run = target_paragraph.runs[0]

                # 复制字体名称和大小
                target_run.font.name = source_run.font.name
                target_run.font.size = source_run.font.size

        except Exception as e:
            # 格式复制失败不影响主要功能
            print(f"⚠️ 格式复制失败（不影响功能）: {e}")

    def get_witness_introduction(self):
        """
        生成证人自我介绍语句
        返回：证人自我介绍字符串
        """
        # 直接从界面读取数据
        company = self.company_pane.currentText().strip()
        employer = self.construction_company.currentText().strip()
        site = self.constuction_plant.currentText().strip()

        # 从字典获取证人个人信息
        name = self.dict.get('证人姓名', '')
        position = self.dict.get('证人岗位', '')
        id_address = self.dict.get('证人身份证地址', '')  # 获取证人身份证地址

        # 情况1：只有公司名称
        if company and not employer and not site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，从事{position}工作。"

        # 情况2：有公司名称和用人单位
        elif company and employer and not site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{employer}工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{employer}工作，从事{position}工作。"

        # 情况3：有公司名称、用人单位和工地名称
        elif company and employer and site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{employer}承建的{site}工地工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{employer}承建的{site}工地工作，从事{position}工作。"

        # 情况4：有公司名称和工地名称（没有用人单位）
        elif company and site and not employer:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{site}工地工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{site}工地工作，从事{position}工作."

        # 默认情况（没有公司信息）
        else:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，从事{position}工作。"
            else:
                result = f"答：我是{name}，从事{position}工作。"

        return result

    def get_basic_question_template(self, case_type, role="本人"):
        """
        根据案件类型和角色获取基本问题模板
        :param case_type: 案件类型索引 (0-5)
        :param role: 角色类型（本人/证人/法人）
        :return: 包含问题和回答提示的列表
        """
        if role == "证人":
            # 证人的问题模板 - 所有案件类型
            if case_type == 0:  # 普通案件
                return [
                    {"question": "问：请介绍一下你的姓名、住址、工作单位以及从事的工作？",
                     "answer_hint": "答：我是{证人姓名}，住在{证人身份证地址}，为{公司名称}的职工，从事{证人岗位}工作。"},
                    {"question": "问：请描述你看到的事故发生经过？",
                     "answer_hint": "答：当时我看到{本人姓名}正在{工作内容}，突然发生了{事故描述}。"},
                    {"question": "问：事故发生时的现场环境如何？",
                     "answer_hint": "答：现场环境{环境描述}，有{其他人员}等人在场。"},
                    {"question": "问：受伤人员当时在进行什么操作？",
                     "answer_hint": "答：{本人姓名}当时正在{具体操作}。"},
                    {"question": "问：事故发生后采取了哪些措施？",
                     "answer_hint": "答：事故发生后，{采取了什么措施}。"}
                ]

            elif case_type == 1:  # 工作前后案件
                return [
                    {"question": "问：请介绍一下你的基本情况？",
                     "answer_hint": "答：我是{证人姓名}，在{公司名称}工作，从事{证人岗位}。"},
                    {"question": "问：事故发生前受伤人员在做什么准备工作？",
                     "answer_hint": "答：事故发生前{本人姓名}正在{准备工作内容}。"},
                    {"question": "问：事故发生后受伤人员在做什么收尾工作？",
                     "answer_hint": "答：事故发生后{本人姓名}正在{收尾工作内容}。"},
                    {"question": "问：事故发生在工作前还是工作后？",
                     "answer_hint": "答：事故发生在工作{开始前/结束后}。"},
                    {"question": "问：准备工作与事故发生的关联性？",
                     "answer_hint": "答：因为需要{准备原因}，所以发生了事故。"}
                ]

            elif case_type == 2:  # 暴力伤害案件
                return [
                    {"question": "问：请描述你看到的暴力伤害发生经过？",
                     "answer_hint": "答：当时我看到{施暴者姓名}对{本人姓名}实施了{伤害行为}。"},
                    {"question": "问：施暴者是什么人？与受伤人员有什么关系？",
                     "answer_hint": "答：施暴者是{施暴者身份}，因为{冲突原因}发生了伤害。"},
                    {"question": "问：现场还有哪些人在场？",
                     "answer_hint": "答：现场还有{其他证人}等人在场。"},
                    {"question": "问：伤害发生前双方有什么争执？",
                     "answer_hint": "答：伤害发生前，双方因为{争执原因}发生了争执。"},
                    {"question": "问：公司是否知道相关人员之间的矛盾？",
                     "answer_hint": "答：公司{知道/不知道}这个情况。"}
                ]

            elif case_type == 3:  # 患职业病案件
                return [
                    {"question": "问：请介绍一下你的基本情况？",
                     "answer_hint": "答：我是{证人姓名}，和{本人姓名}是同事，都在{公司名称}工作。"},
                    {"question": "问：受伤人员接触了哪些职业危害因素？",
                     "answer_hint": "答：{本人姓名}接触了{危害因素}。"},
                    {"question": "问：受伤人员接触这些危害因素有多长时间？",
                     "answer_hint": "答：{本人姓名}已经接触了{接触时间}。"},
                    {"question": "问：公司提供了哪些防护措施？",
                     "answer_hint": "答：公司提供了{防护措施}。"},
                    {"question": "问：受伤人员什么时候开始出现症状？",
                     "answer_hint": "答：{本人姓名}从{时间}开始出现{症状}。"}
                ]

            elif case_type == 4:  # 因工外出案件
                return [
                    {"question": "问：请介绍一下你的基本情况？",
                     "answer_hint": "答：我是{证人姓名}，和{本人姓名}是同事。"},
                    {"question": "问：受伤人员外出的具体事由是什么？",
                     "answer_hint": "答：{本人姓名}因为{外出事由}需要外出。"},
                    {"question": "问：外出是否经过公司批准？",
                     "answer_hint": "答：经过{批准人}批准。"},
                    {"question": "问：外出期间受伤人员进行了哪些工作？",
                     "answer_hint": "答：外出期间{本人姓名}{工作内容}。"},
                    {"question": "问：事故与外出工作有什么关联？",
                     "answer_hint": "答：事故发生在{外出工作过程中/往返途中}。"}
                ]

            elif case_type == 5:  # 上下班时案件
                return [
                    {"question": "问：请介绍一下你的基本情况？",
                     "answer_hint": "答：我是{证人姓名}，和{本人姓名}是同事。"},
                    {"question": "问：受伤人员上下班的常规路线是怎样的？",
                     "answer_hint": "答：{本人姓名}通常从{起点}到{终点}。"},
                    {"question": "问：事故发生的具体地点是否在常规路线上？",
                     "answer_hint": "答：是在/不在常规路线上。"},
                    {"question": "问：事故发生时的交通方式？",
                     "answer_hint": "答：当时{本人姓名}乘坐{交通方式}。"},
                    {"question": "问：事故是否与上下班有必然联系？",
                     "answer_hint": "答：因为要上班/下班，所以{关联原因}。"}
                ]

            else:  # 默认证人模板
                return [
                    {"question": "问：请介绍一下你的姓名、住址、工作单位以及从事的工作？",
                     "answer_hint": "答：我是{证人姓名}，住在{证人身份证地址}，为{公司名称}的职工，从事{证人岗位}工作。"},
                    {"question": "问：请描述你看到的事故发生经过？",
                     "answer_hint": "答：当时我看到{本人姓名}正在{工作内容}，突然发生了{事故描述}。"},
                    {"question": "问：事故发生时的现场情况如何？",
                     "answer_hint": "答：现场情况{现场描述}。"}
                ]

        elif role == "法人":
            # 法人的问题模板 - 所有案件类型
            if case_type == 0:  # 普通案件
                return [
                    {"question": "问：请介绍一下你的姓名、职务以及公司基本情况？",
                     "answer_hint": "答：我是{法人姓名}，是{公司名称}的{法人职务}，负责公司{负责业务}。"},
                    {"question": "问：受伤人员与公司是什么关系？",
                     "answer_hint": "答：{本人姓名}是我公司职工，于{入职时间}入职，担任{本人岗位}。"},
                    {"question": "问：公司有哪些安全管理制度？",
                     "answer_hint": "答：公司制定了{安全制度}等安全管理制度，并定期进行安全培训。"},
                    {"question": "问：事故发生后公司采取了哪些措施？",
                     "answer_hint": "答：事故发生后，公司立即{采取措施}，并及时向相关部门报告。"},
                    {"question": "问：公司是否认可此次事故为工伤？",
                     "answer_hint": "答：公司认可此次事故为工伤，愿意配合工伤认定工作。"}
                ]

            elif case_type == 1:  # 工作前后案件
                return [
                    {"question": "问：请介绍一下公司对工作前后准备和收尾工作的管理规定？",
                     "answer_hint": "答：公司规定{管理规定}，要求职工在工作前后{具体要求}。"},
                    {"question": "问：受伤人员是否按照公司规定进行操作？",
                     "answer_hint": "答：{本人姓名}{遵守情况}公司的操作规定。"},
                    {"question": "问：公司是否提供了必要的安全防护设备？",
                     "answer_hint": "答：公司提供了{防护设备}等安全防护设备。"},
                    {"question": "问：事故与工作前后的准备工作有什么关系？",
                     "answer_hint": "答：事故发生在{工作前/后}的{具体环节}。"},
                    {"question": "问：公司对此类事故有什么预防措施？",
                     "answer_hint": "答：公司采取了{预防措施}来防止类似事故。"}
                ]

            elif case_type == 2:  # 暴力伤害案件
                return [
                    {"question": "问：请介绍一下公司对安全管理的规定？",
                     "answer_hint": "答：公司制定了{安全规定}，要求{具体要求}。"},
                    {"question": "问：公司是否知道相关人员之间的矛盾？",
                     "answer_hint": "答：公司{知道/不知道}相关人员之间的矛盾。"},
                    {"question": "问：公司有什么纠纷处理机制？",
                     "answer_hint": "答：公司有{处理机制}来处理职工之间的纠纷。"},
                    {"question": "问：事故发生后公司采取了什么措施？",
                     "answer_hint": "答：事故发生后，公司{采取措施}并{后续处理}。"},
                    {"question": "问：公司是否认可此次伤害与工作有关？",
                     "answer_hint": "答：公司认可此次伤害{与工作有关/无关}。"}
                ]

            elif case_type == 3:  # 患职业病案件
                return [
                    {"question": "问：请介绍一下公司的职业危害防护措施？",
                     "answer_hint": "答：公司采取了{防护措施}来防护职业危害。"},
                    {"question": "问：公司是否定期进行职业健康检查？",
                     "answer_hint": "答：公司{定期/不定期}进行职业健康检查。"},
                    {"question": "问：受伤人员接触了哪些职业危害因素？",
                     "answer_hint": "答：{本人姓名}接触了{危害因素}。"},
                    {"question": "问：公司是否提供了防护用品？",
                     "answer_hint": "答：公司提供了{防护用品}等防护用品。"},
                    {"question": "问：公司对职业病诊断有什么态度？",
                     "answer_hint": "答：公司{支持/配合}职业病诊断工作。"}
                ]

            elif case_type == 4:  # 因工外出案件
                return [
                    {"question": "问：请介绍一下公司对外出工作的管理规定？",
                     "answer_hint": "答：公司规定{管理规定}，要求外出人员{具体要求}。"},
                    {"question": "问：受伤人员外出是否经过批准？",
                     "answer_hint": "答：{本人姓名}外出{经过/未经过}批准。"},
                    {"question": "问：外出的事由是什么？",
                     "answer_hint": "答：外出事由是{外出事由}。"},
                    {"question": "问：公司对外出人员有什么安全保障措施？",
                     "answer_hint": "答：公司采取了{安全保障}措施。"},
                    {"question": "问：事故与外出工作有什么关系？",
                     "answer_hint": "答：事故发生在{外出工作过程中}。"}
                ]

            elif case_type == 5:  # 上下班时案件
                return [
                    {"question": "问：请介绍一下公司的考勤制度？",
                     "answer_hint": "答：公司实行{考勤制度}，上下班时间为{上下班时间}。"},
                    {"question": "问：受伤人员的上下班路线是否合理？",
                     "answer_hint": "答：{本人姓名}的上下班路线{合理/不合理}。"},
                    {"question": "问：公司是否提供通勤交通工具？",
                     "answer_hint": "答：公司{提供/不提供}通勤交通工具。"},
                    {"question": "问：事故发生在什么时间？",
                     "answer_hint": "答：事故发生在{事故发生时间}。"},
                    {"question": "问：公司是否认可此次事故为上下班途中？",
                     "answer_hint": "答：公司认可此次事故{是/不是}上下班途中。"}
                ]

            else:  # 默认法人模板
                return [
                    {"question": "问：请介绍一下你的姓名、职务以及公司基本情况？",
                     "answer_hint": "答：我是{法人姓名}，是{公司名称}的{法人职务}。"},
                    {"question": "问：受伤人员的工作情况？",
                     "answer_hint": "答：{本人姓名}担任{本人岗位}，工作内容是{工作内容}。"},
                    {"question": "问：公司对安全生产的管理措施？",
                     "answer_hint": "答：公司采取了{管理措施}来确保安全生产。"},
                    {"question": "问：事故发生后公司采取了哪些措施？",
                     "answer_hint": "答：事故发生后，公司{采取措施}并及时报告。"}
                ]

        else:  # 本人的问题模板
            if case_type == 0:  # 普通案件
                return [
                    {"question": "问：你跟{{公司名称}}有没有签订劳动合同关系？有没有参加工伤保险？",
                     "answer_hint": "答：我与“{{公司名称}}”的劳动关系已经由永嘉县劳动人事争议仲裁委员会【浙永嘉劳人仲案（2025）"
                                    "XXX号】裁决书予以确认。裁决书上裁定我和公司于20XX年X月X日至20XX年X月X日存在事实劳动关系，我和公"
                                    "司均未提起起诉，该裁决已生效，公司没有帮我参加工伤保险。"},
                    {"question": "问：事故发生后{{公司名称}}是否和你协商过处理事宜？",
                     "answer_hint": "答：有协商过，但协商不成功。"},
                    {"question": "问： 你向公司领导XXX报告时，他的原话是什么？ 他是否有查看你的伤势？有无其"
                                 "他表示？（如询问怎么伤的、严不严重）",
                     "answer_hint": "答：他询问了我受伤的经过，查看了我受伤部位，但表示问题不大，明天再去医院看看"},
                    {"question": "问：现场是否有其他人员在岗？",
                     "answer_hint": "答：现场有{证人姓名}等人在场。"}
                ]

            elif case_type == 1:  # 工作前后案件
                return [
                    {"question": "问：工作前进行了哪些准备工作？",
                     "answer_hint": "答：工作前我准备了{准备工作内容}。"},
                    {"question": "问：工作后进行了哪些收尾工作？",
                     "answer_hint": "答：工作结束后我正在{收尾工作内容}。"},
                    {"question": "问：事故发生在工作前还是工作后？",
                     "answer_hint": "答：事故发生在工作{开始前/结束后}。"},
                    {"question": "问：准备工作与事故发生的关联性？",
                     "answer_hint": "答：因为需要{准备原因}，所以发生了事故。"}
                ]

            elif case_type == 2:  # 暴力伤害案件
                return [
                    {"question": "问：请描述暴力伤害发生的具体经过？",
                     "answer_hint": "答：当时{施暴者姓名}突然{伤害行为}。"},
                    {"question": "问：施暴者是什么人？与工作有什么关系？",
                     "answer_hint": "答：施暴者是{同事/客户/陌生人}，因为{工作原因}。"},
                    {"question": "问：伤害发生的原因是什么？",
                     "answer_hint": "答：因为{冲突原因}发生了伤害。"}
                ]

            elif case_type == 3:  # 患职业病案件
                return [
                    {"question": "问：你接触了哪些职业危害因素？",
                     "answer_hint": "答：接触了{危害因素}。"},
                    {"question": "问：接触这些危害因素有多长时间？",
                     "answer_hint": "答：已经接触了{接触时间}。"},
                    {"question": "问：公司提供了哪些防护措施？",
                     "answer_hint": "答：公司提供了{防护措施}。"}
                ]

            elif case_type == 4:  # 因工外出案件
                return [
                    {"question": "问：外出的具体事由是什么？",
                     "answer_hint": "答：因为{外出事由}需要外出。"},
                    {"question": "问：外出是否经过公司批准？",
                     "answer_hint": "答：经过{批准人}批准。"},
                    {"question": "问：外出期间进行了哪些工作？",
                     "answer_hint": "答：外出期间我{工作内容}。"}
                ]

            elif case_type == 5:  # 上下班时案件
                return [
                    {"question": "问：请描述上下班的常规路线？",
                     "answer_hint": "答：我通常从{起点}到{终点}。"},
                    {"question": "问：事故发生的具体地点是否在常规路线上？",
                     "answer_hint": "答：是在/不在常规路线上。"},
                    {"question": "问：事故发生时的交通方式？",
                     "answer_hint": "答：当时乘坐{交通方式}。"}
                ]

            else:  # 默认本人模板
                return [
                    {"question": "问：请介绍一下你的姓名、住址、工作单位以及从事的工作？",
                     "answer_hint": "答：我是{本人姓名}，住在{本人身份证地址}，为{公司名称}的职工，从事{本人岗位}工作。"},
                    {"question": "问：请详细介绍事故发生当天的具体情况？",
                     "answer_hint": "答：当时我正在进行{具体工作内容}，突然发生了{事故描述}。"}
                ]

    def setup_test_data(self):
        """设置测试数据"""
        # 设置默认选择的角色
        # self.radioButton.setChecked(True)  # 选择"本人"角色

        # 设置案件类型
        # self.comboBox.setCurrentIndex(0)  # 选择第一个案件类型

        # 设置基本信息
        self.name_pane.setText("张三")
        self.lineEdit.setText("男")  # 性别
        self.age_pane.setText("35")
        self.idnumer_pane.setText("110101199001011234")  # 测试用身份证号
        self.textEdit.setPlainText("北京市海淀区中关村大街1号")
        self.lineEdit_4.setText("13800138000")  # 手机号
        self.lineEdit_5.setText("建筑工人")  # 岗位
        # self.lineEdit_2.setText("张三")  # 本人姓名

        # 设置公司信息
        # self.company_pane.setCurrentText("北京建筑集团有限公司")
        # self.construction_company.setCurrentText("北京劳务派遣有限公司")
        # self.constuction_plant.setCurrentText("中关村科技园建设项目")

    def init_paths(self):
        """初始化所有路径"""
        # 获取程序所在目录
        if getattr(sys, 'frozen', False):
            # 打包后的exe文件所在目录
            base_dir = os.path.dirname(sys.executable)
        else:
            # 源代码所在目录
            base_dir = os.path.dirname(os.path.abspath(__file__))

        # 基础存储路径 - 使用当前用户的桌面
        desktop_path = os.path.join(os.path.expanduser("~"), "Desktop")
        self.BASE_PATH = os.path.join(desktop_path, "工伤助手存储案本")

        # 模板路径 - 相对于程序目录
        self.TEMPLATE_PATH = os.path.join(base_dir, "resource", "模板文件")

        # 确保目录存在
        os.makedirs(self.BASE_PATH, exist_ok=True)
        os.makedirs(self.TEMPLATE_PATH, exist_ok=True)

        # 自动查找WPS
        self.WPS_PATH = self.find_wps_path()

    def find_wps_path(self):
        """自动查找WPS安装路径"""
        # 常见WPS安装路径（使用环境变量，避免硬编码）
        possible_paths = [
            r"C:\Program Files (x86)\Kingsoft\WPS Office\ksolaunch.exe",
            r"C:\Program Files\Kingsoft\WPS Office\ksolaunch.exe",
            os.path.join(os.environ.get('LOCALAPPDATA', ''), "Kingsoft", "WPS Office", "ksolaunch.exe"),
            os.path.join(os.environ.get('LOCALAPPDATA', ''), "kingsoft", "WPS Office", "ksolaunch.exe"),
            # 不再使用硬编码的Administrator路径
        ]

        # 添加系统盘符检测
        system_drive = os.environ.get('SystemDrive', 'C:')
        possible_paths.extend([
            os.path.join(system_drive, r"Program Files\Kingsoft\WPS Office\ksolaunch.exe"),
            os.path.join(system_drive, r"Program Files (x86)\Kingsoft\WPS Office\ksolaunch.exe")
        ])

        for path in possible_paths:
            if os.path.exists(path):
                return path
        return None

    def init_combobox_data(self):
        """初始化组合框数据，处理文件不存在的情况"""
        try:
            company_file = os.path.join(self.TEMPLATE_PATH, '公司名称汇总.xlsx')
            if os.path.exists(company_file):
                file = pd.read_excel(company_file)
                self.items_list = file['公司名称汇总'].tolist()
            else:
                self.items_list = []
        except Exception as e:
            self.items_list = []
        # 对用人单位汇总做同样处理
        try:
            employer_file = os.path.join(self.TEMPLATE_PATH, '用人单位汇总.xlsx')
            if os.path.exists(employer_file):
                file1 = pd.read_excel(employer_file)
                self.items_list1 = file1['用人单位汇总'].tolist()
            else:
                self.items_list1 = []
        except Exception as e:
            self.items_list1 = []
        # 对工地名称汇总做同样处理
        try:
            site_file = os.path.join(self.TEMPLATE_PATH, '工地名称汇总.xlsx')
            if os.path.exists(site_file):
                file2 = pd.read_excel(site_file)
                self.items_list2 = file2['工地名称汇总'].tolist()
            else:
                self.items_list2 = []
        except Exception as e:
            self.items_list2 = []

    def update_construction_company(self):
        """同步用人单位到字典（修改后的方法名）"""
        self.dict['用人单位'] = self.construction_company.currentText()

    def on_id_input_finished(self):
        """当身份证输入框完成编辑时(失去焦点)自动计算年龄和性别"""
        # 获取当前角色
        if self.radioButton.isChecked():
            role = "本人"
        elif self.radioButton_2.isChecked():
            role = "证人"
        elif self.radioButton_3.isChecked():
            role = "法人"
        else:
            return  # 没有选择角色

        # 获取输入的身份证号
        idcard = self.idnumer_pane.text().strip()
        if not idcard or len(idcard) not in (15, 18):
            return  # 身份证号无效

        # 更新字典中的身份证号
        self.dict[f"{role}身份证号"] = idcard

        # 计算并显示性别年龄
        self.process_id_info(role)
        self.calculate_age_from_id(role)

    def save_company(self):
        self._save_item(self.company_pane, self.items_list, '公司名称汇总.xlsx', '公司名称汇总')

    def save_construction_company(self):
        self._save_item(self.construction_company, self.items_list1, '用人单位汇总.xlsx', '用人单位汇总')

    def save_construction_plant(self):
        self._save_item(self.constuction_plant, self.items_list2, '工地名称汇总.xlsx', '工地名称汇总')

    def _save_item(self, combobox, items_list, excel_filename, column_name):
        """
        内部通用保存函数
        """
        # 先保存当前文本
        current_text = combobox.currentText()

        new_item = combobox.currentText().strip()
        item_type = column_name.replace('汇总', '')

        if new_item and new_item not in items_list:
            items_list.append(new_item)
            excel_path = os.path.join(self.TEMPLATE_PATH, excel_filename)

            try:
                # 检查文件是否存在，如果存在则读取原有数据
                if os.path.exists(excel_path):
                    existing_df = pd.read_excel(excel_path)
                    existing_items = existing_df[column_name].tolist()
                    # 合并新旧数据（去重）
                    all_items = list(set(existing_items + items_list))
                    df = pd.DataFrame(all_items, columns=[column_name])
                else:
                    df = pd.DataFrame(items_list, columns=[column_name])

                df.to_excel(excel_path, index=False)
                # 更新内存中的列表为最新数据
                items_list.clear()
                items_list.extend(df[column_name].tolist())

                self.init_combobox(combobox, items_list)
                if current_text:
                    index = combobox.findText(current_text)
                    if index >= 0:
                        combobox.setCurrentIndex(index)
                    else:
                        combobox.setCurrentText(current_text)

            except Exception as e:
                print(f"保存{item_type}失败: {str(e)}")
        else:
            reason = "为空" if not new_item else "已存在"
            print(f"{item_type}{reason}！")

    def init_combobox(self, combobox, items):
        """
        初始化组合框。
        :param combobox: 需要初始化的组合框。
        :param items: 组合框的选项列表。
        """
        combobox.clear()  # 清空原有内容
        for item in items:
            combobox.addItem(item)
        combobox.setCurrentIndex(-1)
        completer = QCompleter(items)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        combobox.setCompleter(completer)

    def calculate_age(self, birth_date_str):
        """
        根据出生日期计算年龄。
        :param birth_date_str: 出生日期字符串（格式：YYYYMMDD）。
        :return: 年龄（整数）。
        :raises ValueError: 如果出生日期格式不正确。
        """
        birth_date = datetime.datetime.strptime(birth_date_str, "%Y%m%d")
        today = datetime.datetime.now()
        age = today.year - birth_date.year
        if today.month < birth_date.month or (today.month == birth_date.month and today.day < birth_date.day):
            age -= 1
        return age

    def calculate_age_from_id(self, role):
        """
        根据身份证号计算年龄并更新界面。
        :param role: 角色名称（本人、证人、法人）。
        """
        try:
            id_key = f"{role}身份证号"
            birth_key = f"{role}出生年月日"
            age_key = f"{role}年龄"

            idcard = self.dict.get(id_key, "")
            if not idcard:
                print(f"未找到{role}的身份证号")
                return

            birth_date_str = idcard[6:14]
            age = self.calculate_age(birth_date_str)
            self.dict[age_key] = age
            self.age_pane.setText(str(age))

            if role == "本人":
                gender = self.dict.get("本人性别", "")
                if (gender == "男" and age > 60) or (gender == "女" and age > 50):
                    self.label_12.setText('此人已经超龄')
                    self.label_12.setStyleSheet("""QLabel{color:red;}""")
        except Exception as e:
            print(f"计算年龄时出错: {str(e)}")
            self.label_12.setText('年龄计算错误')
            self.label_12.setStyleSheet("""QLabel{color:red;}""")

    def clear_fields(self):
        """
        清空所有输入控件，但不重置案件文件夹
        """
        fields = [
            self.name_pane, self.age_pane, self.lineEdit,
            self.idnumer_pane, self.textEdit, self.lineEdit_4, self.lineEdit_5
        ]
        for field in fields:
            if isinstance(field, QLineEdit):
                field.clear()
            elif isinstance(field, QTextEdit):
                field.clear()

        self.label_14.setText('信息提示')
        self.label_14.setStyleSheet("""QLabel{color:black;}""")
        self.label_12.setText('信息提示')
        self.label_12.setStyleSheet("""QLabel{color:black;}""")

    def clear_role_fields(self, role):
        """
        根据角色清空字段（新统一方法）
        :param role: 角色类型（"本人"/"证人"/"法人"）
        """
        self.clear_fields()  # 先执行基础清理
        print(f"已清理{role}字段")  # 调试用
        # 角色特定的清理逻辑
        if role == "本人":
            self.lineEdit_2.clear()  # 示例：本人特有的字段清理
        elif role == "证人":
            self.lineEdit_6.clear()  # 示例：证人特有的字段
        # ...其他角色特定清理

    def approve(self):
        """
        打开案件审批表并生成新的审批表（修复版）
        """
        try:
            # 获取本人姓名
            file = self.dict.get("本人姓名", "")
            if not file:
                self.label_14.setText('请先输入本人姓名')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            if not self.current_case_folder:
                self.label_14.setText('请先保存案件信息')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            if not os.path.exists(self.current_case_folder):
                self.label_14.setText('案本目录不存在')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            # 查找本人笔录文件
            person_files = [f for f in os.listdir(self.current_case_folder)
                            if "本人" in f and f.endswith('.docx')]

            if not person_files:
                self.label_14.setText('没找到本人笔录，请先保存本人笔录')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            # 使用第一个找到的本人笔录文件
            old_file_path = os.path.join(self.current_case_folder, person_files[0])

            # 检查文件是否存在且可读
            if not os.path.exists(old_file_path):
                self.label_14.setText('本人笔录文件不存在')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            try:
                # 直接读取文档，不需要遍历文件夹
                document = Document(old_file_path)
            except Exception as e:
                print(f"❌ 读取文档失败: {e}")
                self.label_14.setText('读取笔录文件失败，是否文件未关闭？')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")
                return

            # 提取信息逻辑
            thispcjh = []
            num_duanluo = len(document.paragraphs)

            for i in range(num_duanluo):
                str1 = document.paragraphs[i].text

                # 查找自我介绍
                if "请介绍一下你的姓名" in str1 and i + 1 < num_duanluo:
                    intro_text = document.paragraphs[i + 1].text
                    if intro_text.startswith("答："):
                        thispcjh.append(intro_text[2:].strip())

                # 查找事故描述
                elif "详细的描述" in str1 and i + 1 < num_duanluo:
                    accident_text = document.paragraphs[i + 1].text
                    if accident_text.startswith("答："):
                        processed_text = accident_text[2:].replace('我们', '他们').replace('我', file)
                        thispcjh.append(processed_text)

                # 查找医院信息
                elif "你受伤后去的哪个医" in str1 and i + 1 < num_duanluo:
                    hospital_text = document.paragraphs[i + 1].text
                    if hospital_text.startswith("答："):
                        processed_text = hospital_text[2:].replace('我们', '他们').replace('我', file)
                        thispcjh.append(processed_text)

            # 合并受伤经过
            if thispcjh:
                self.dict['受伤经过'] = '。'.join(thispcjh)
            else:
                self.dict['受伤经过'] = "详见谈话笔录"

            # 生成审批表
            try:
                template_path = os.path.join(self.TEMPLATE_PATH, '文书模板', '2022版工伤认定审批表.docx')
                if not os.path.exists(template_path):
                    self.label_14.setText('审批表模板不存在')
                    self.label_14.setStyleSheet("""QLabel{color:red;}""")
                    return

                word = DocxTemplate(template_path)
                word.render(self.dict)

                # 生成文件名
                file_name = f"{file}案件审批表.docx"
                file_path = os.path.join(self.current_case_folder, file_name)
                word.save(file_path)

                # 打开文件
                if self.open_file_with_default_app(file_path):
                    self.label_14.setText('审批表生成成功')
                    self.label_14.setStyleSheet("""QLabel{color:green;}""")
                else:
                    self.label_14.setText('审批表生成成功，但打开失败')
                    self.label_14.setStyleSheet("""QLabel{color:orange;}""")

            except Exception as e:
                print(f"❌ 生成审批表失败: {e}")
                self.label_14.setText('生成审批表失败')
                self.label_14.setStyleSheet("""QLabel{color:red;}""")

        except Exception as e:
            print(f"❌ 审批表功能异常: {e}")
            self.label_14.setText('程序异常，请检查日志')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")

    def worker_wt(self):
        """
        生成受伤职工委托书并保存（修改版，使用统一文件夹）
        """
        file = self.dict["本人姓名"]

        if not self.current_case_folder:
            self.label_14.setText('请先保存案件信息')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        if not os.path.exists(self.current_case_folder):
            self.label_14.setText('案本目录不存在')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        word = DocxTemplate(os.path.join(self.TEMPLATE_PATH, '文书模板', '受伤职工委托书.docx'))
        word.render(self.dict)

        # 文件名不包含案本号
        file_name = f"{file}职工委托书.docx"
        word.save(os.path.join(self.current_case_folder, file_name))
        target_path = os.path.join(self.current_case_folder, file_name)

        if not self.open_file_with_default_app(target_path):
            self.label_14.setText('文件打开失败')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")

    def generate_case_number(self):
        """自动生成案本号"""
        date_str = datetime.datetime.now().strftime("%Y%m%d")

        # 确定案件类型缩写
        if self.death_case_checkbox.isChecked():
            case_type = "GW"  # 工亡
        else:
            case_type = "GS"  # 工伤

        # 生成序号
        case_number = f"{date_str}-{case_type}-{self._daily_counter:03d}"

        # 更新计数器
        self._daily_counter += 1
        self.save_counter()

        # 存储到字典中
        self.dict['案本号'] = case_number
        print(f"✅ 已生成案本号: {case_number}")

        return case_number

    def work_save(self):
        """
        保存当前案件信息（修改版，目录名包含案本号）
        """
        # 生成案本号
        case_number = self.generate_case_number()

        # 获取案件配置
        is_death_case, is_personal = self.get_current_case_config()

        # 更新字典
        self.dict['案件性质'] = "工亡案件" if is_death_case else "工伤案件"
        self.dict['申请类型'] = "个人申请" if is_personal else "单位申请"

        # 个人申请的特殊处理
        if is_personal:
            self.handle_personal_application()

        # 工亡案件的特殊处理
        if is_death_case:
            self.handle_death_case()

        # 先更新公司相关信息到字典
        self.company()
        self.sync_employer_to_dict()
        self.c_plant(None)

        # 获取本人姓名（用于文件夹路径）
        file_save = self.lineEdit_2.text()
        if not file_save:
            self.label_14.setText('请输入本人姓名')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        # 获取当前角色信息
        if self.radioButton.isChecked():
            role_name = self.dict.get('本人姓名', '')
            role_type = "本人"
        elif self.radioButton_2.isChecked():
            role_name = self.dict.get('证人姓名', '')
            role_type = "证人"
            self.dict["本人姓名"] = file_save
        elif self.radioButton_3.isChecked():
            role_name = self.dict.get('法人姓名', '')
            role_type = "法人"
            self.dict["本人姓名"] = file_save
        else:
            self.label_14.setText('请选择角色类型')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        if not role_name:
            self.label_14.setText(f'请输入{role_type}姓名')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        number = self.comboBox.currentIndex()
        has_construction_company = bool(self.construction_company.currentText())
        has_constuction_plant = bool(self.constuction_plant.currentText())

        # 获取模板路径（传递 case_type 参数）
        self.open_file_path = self.get_template_path(role_type, number, has_construction_company, has_constuction_plant)
        # 检查模板文件是否存在
        if not os.path.exists(self.open_file_path):
            self.label_14.setText('模板文件不存在，请检查配置')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

        # 检查本人姓名是否发生变化
        if file_save != self.current_person_name:
            # 本人姓名发生变化，创建新文件夹
            self.current_person_name = file_save
            self.current_case_folder = self.get_case_folder_path(file_save)
            if not os.path.exists(self.current_case_folder):
                os.makedirs(self.current_case_folder)
            print(f"✅ 创建新案件文件夹: {self.current_case_folder}")
        elif not self.current_case_folder:
            # 第一次保存，创建文件夹
            self.current_case_folder = self.get_case_folder_path(file_save)
            if not os.path.exists(self.current_case_folder):
                os.makedirs(self.current_case_folder)
            print(f"✅ 创建案件文件夹: {self.current_case_folder}")

        # 生成文件名
        base_name = os.path.basename(self.open_file_path).replace('.docx', '')
        file_name = f"{base_name}（{role_type}）{role_name}.docx"
        target_path = os.path.join(self.current_case_folder, file_name)

        try:
            from docxtpl import DocxTemplate

            # 所有案件都需要处理模板（插入自我介绍）
            print("✅ 所有案件都需要处理模板")
            temp_template_path = self.insert_self_introduction_and_questions(number, role_type)
            template_path = temp_template_path

            # 加载模板
            doc = DocxTemplate(template_path)

            # 合并所有数据（包含案本号）
            content_config = self.get_content_config(role_type, number, has_construction_company, has_constuction_plant)
            all_data = {**self.dict, **content_config}

            # 渲染模板
            doc.render(all_data)

            # 保存文件
            doc.save(target_path)

            # 清理临时文件
            try:
                os.remove(template_path)
                print("✅ 已删除临时模板文件")
            except Exception as e:
                print(f"⚠️ 删除临时文件失败: {e}")

            self.label_14.setText(f'文件保存成功，案本号: {case_number}')
            self.label_14.setStyleSheet("""QLabel{color:green;}""")

            # 打开文件
            if not self.open_file_with_default_app(target_path):
                self.label_14.setText('文件保存成功，但打开失败')
                self.label_14.setStyleSheet("""QLabel{color:orange;}""")

        except Exception as e:
            print(f"❌ 文件保存失败: {e}")
            self.label_14.setText('文件保存失败')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")

    def is_special_case(self):
        """
        判断是否为需要特殊处理的案件
        :return: True需要特殊处理，False使用固定模板
        """
        is_death_case, is_personal = self.get_current_case_config()
        return is_death_case or is_personal

    def get_current_case_config(self):
        """
        获取当前选择的案件配置
        :return: (is_death_case, is_personal)
        """
        try:
            is_death_case = self.death_case_checkbox.isChecked()
            is_personal = self.personal_application_checkbox.isChecked()
            return is_death_case, is_personal
        except:
            # 如果复选框未找到，默认都是False
            return False, False

    def replace_paragraph_with_dict(self, paragraph, data_dict):
        """
        用字典数据替换段落中的变量 - 修复版
        """
        for key, value in data_dict.items():
            if value is None:
                value = ""  # 避免None值

            # 处理两种格式的占位符：{{key}} 和 {key}
            placeholder_double = f"{{{{{key}}}}}"
            placeholder_single = f"{{{key}}}"

            # 检查段落中是否有占位符
            if placeholder_double in paragraph.text or placeholder_single in paragraph.text:
                for run in paragraph.runs:
                    if placeholder_double in run.text:
                        run.text = run.text.replace(placeholder_double, str(value))
                        print(f"替换: {placeholder_double} -> {value}")
                    if placeholder_single in run.text:
                        run.text = run.text.replace(placeholder_single, str(value))
                        print(f"替换: {placeholder_single} -> {value}")

    def replace_paragraph_with_config(self, paragraph, content_config):
        """
        用配置数据替换段落中的占位符 - 修复版
        """
        for key, value in content_config.items():
            if value is None:
                value = ""  # 避免None值

            if key in paragraph.text:
                for run in paragraph.runs:
                    if key in run.text:
                        run.text = run.text.replace(key, str(value))
                        print(f"替换: {key} -> {value}")

    def open_file_with_default_app(self, file_path):
        """用默认程序打开文件，依次尝试 WPS、Word，最后使用系统默认程序"""
        try:
            # 首先尝试使用 WPS 打开
            if self.WPS_PATH and os.path.exists(self.WPS_PATH):
                try:
                    subprocess.Popen([self.WPS_PATH, file_path])
                    print("使用 WPS 打开文件")
                    return True
                except Exception as e:
                    print(f"使用 WPS 打开失败: {e}")
                    # WPS 打开失败，继续尝试 Word

            # 尝试使用 Microsoft Word 打开
            try:
                # 尝试通过 COM 接口打开 Word
                word_app = win32com.client.Dispatch("Word.Application")
                word_app.Visible = True
                word_app.Documents.Open(file_path)
                print("使用 Microsoft Word 打开文件")
                return True
            except Exception as e:
                print(f"使用 Microsoft Word 打开失败: {e}")
                # Word 打开失败，继续尝试系统默认程序

            # 最后尝试使用系统默认程序打开
            try:
                os.startfile(file_path)
                print("使用系统默认程序打开文件")
                return True
            except Exception as e:
                print(f"使用系统默认程序打开失败: {e}")

            # 所有方法都失败
            self.label_14.setText('文件打开失败，请手动打开')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return False

        except Exception as e:
            print(f"打开文件时发生未知错误: {e}")
            self.label_14.setText('文件打开失败')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return False

    def init_comboboxes(self):
        """
        初始化所有组合框。
        """
        self.init_combobox(self.company_pane, self.items_list)
        self.init_combobox(self.construction_company, self.items_list1)
        self.init_combobox(self.constuction_plant, self.items_list2)

        # 确保初始状态为空
        self.company_pane.setCurrentIndex(-1)
        self.construction_company.setCurrentIndex(-1)
        self.constuction_plant.setCurrentIndex(-1)

    def company(self):
        """
        直接从界面更新字典中的公司名称信息。
        """
        company_name = self.company_pane.currentText().strip()
        self.dict['公司名称'] = company_name  # 仍然更新字典，但get_self_introduction不再依赖它
        if company_name:
            print(f"✅ 已设置公司名称: {company_name}")
        else:
            print("⚠️ 公司名称为空")

    def sync_employer_to_dict(self):
        """直接从界面将用人单位组合框的值同步到字典"""
        employer_name = self.construction_company.currentText().strip()
        self.dict['用人单位'] = employer_name  # 仍然更新字典，但get_self_introduction不再依赖它
        if employer_name:
            print(f"✅ 已设置用人单位: {employer_name}")
        else:
            print("⚠️ 用人单位为空")

    def c_plant(self, text):
        """
        直接从界面更新字典中的工地名称信息。
        """
        site_name = self.constuction_plant.currentText().strip()
        self.dict['工地名称'] = site_name  # 仍然更新字典，但get_self_introduction不再依赖它
        if site_name:
            print(f"✅ 已设置工地名称: {site_name}")
        else:
            print("⚠️ 工地名称为空")

    def id_clicked(self):
        """
        读取身份证信息并更新界面。
        :raises Exception: 如果身份证读取失败。
        """
        try:
            print("开始读取身份证信息...")
            dll = windll.LoadLibrary("./sdtapi.dll")
            port = c_int32(1001)
            ifopen = c_int32(1)
            pucManaInfo = create_string_buffer(4)
            pucManaMsg = create_string_buffer(8)
            dll.SDT_StartFindIDCard(port, pucManaInfo, ifopen)
            dll.SDT_SelectIDCard(port, pucManaMsg, ifopen)
            pucCHMsg = create_unicode_buffer(256)
            pucPHMsg = create_string_buffer(1024)
            puiCHMsgLen = c_uint(0)
            puiPHMsgLen = c_uint(0)
            ret = dll.SDT_ReadBaseMsg(port, pucCHMsg, byref(puiCHMsgLen), pucPHMsg,
                                      byref(puiPHMsgLen), ifopen)
            if ret == 65:
                print("身份证未放或不正常")
                return
            dll.SDT_ClosePort(port)
            self.dict["当前时期"] = datetime.datetime.now().strftime("%Y年%m月%d日%H时%M分")

            role = "本人" if self.radioButton.isChecked() else "证人" if self.radioButton_2.isChecked() else "法人"
            print(f"当前角色: {role}, 开始处理身份证信息...")
            self.process_id(pucCHMsg, role)
            print("身份证信息处理完成")
        except Exception as e:
            print(f"读取身份证信息时出错: {str(e)}")

    def process_id(self, pucCHMsg, role):
        """
        处理身份证信息并更新字典和界面。
        :param pucCHMsg: 身份证信息。
        :param role: 角色名称（本人、证人、法人）。
        """
        try:
            print(f"🔍 原始身份证信息: {pucCHMsg.value}")
            print(f"🔍 信息类型: {type(pucCHMsg.value)}")
            print(f"🔍 信息长度: {len(pucCHMsg.value)}")

            # 提取姓名（前15个字符）
            name = pucCHMsg.value[0:15].strip()
            print(f"🔍 提取的姓名: '{name}'")
            self.dict[f"{role}姓名"] = name
            self.name_pane.setText(name)

            # 提取身份证号（位置61-79）
            if len(pucCHMsg.value) >= 79:
                id_numer = pucCHMsg.value[61:79].strip()
                print(f"🔍 提取的身份证号: '{id_numer}'")
                self.dict[f"{role}身份证号"] = id_numer
                self.idnumer_pane.setText(id_numer)
            else:
                print("⚠️ 身份证信息长度不足，无法提取身份证号")
                print(f"⚠️ 实际长度: {len(pucCHMsg.value)}, 需要至少79字符")

            # 提取出生日期（位置18-26）
            if len(pucCHMsg.value) >= 26:
                birthday = pucCHMsg.value[18:26].strip()
                print(f"🔍 提取的出生日期: '{birthday}'")
                self.dict[f"{role}出生年月日"] = birthday
            else:
                print("⚠️ 身份证信息长度不足，无法提取出生日期")

            # 提取地址（位置26-61）
            if len(pucCHMsg.value) >= 61:
                address = pucCHMsg.value[26:61].strip()
                print(f"🔍 提取的地址: '{address}'")
                self.dict[f"{role}身份证地址"] = address
                self.textEdit.setText(address)
            else:
                print("⚠️ 身份证信息长度不足，无法提取地址")

            # 统一处理性别和年龄
            self.process_id_info(role)  # 处理性别
            self.calculate_age_from_id(role)  # 处理年龄

            # 更新其他信息
            self.dict[f"{role}手机号"] = self.lineEdit_4.text()
            self.dict[f"{role}岗位"] = self.lineEdit_5.text()

            print(f"✅ {role}信息处理完成")
            self.discriminate()

        except Exception as e:
            print(f"❌ 处理身份证信息时出错: {str(e)}")
            import traceback
            traceback.print_exc()

    def update_role_info(self, role):
        """
        更新角色信息。
        :param role: 角色名称（本人、证人、法人）。
        """
        if role == "本人":
            self.dict["本人姓名"] = self.name_pane.text()
            self.lineEdit_2.setText(self.dict["本人姓名"])
        elif role == "证人":
            self.dict["证人姓名"] = self.name_pane.text()
        elif role == "法人":
            self.dict["法人姓名"] = self.name_pane.text()  # 新增这行
            self.dict["法人职务"] = self.lineEdit_5.text()  # 假设职务使用岗位输入框

        self.dict[f"{role}身份证号"] = self.idnumer_pane.text()
        self.dict["当前时期"] = datetime.datetime.now().strftime("%Y年%m月%d日%H时%M分")
        self.dict[f"{role}身份证地址"] = self.textEdit.toPlainText()
        self.dict[f"{role}手机号"] = self.lineEdit_4.text()

        if role != "法人":  # 法人使用专门的职务字段
            self.dict[f"{role}岗位"] = self.lineEdit_5.text()
        else:
            self.dict["法人职务"] = self.lineEdit_5.text()  # 法人职务

        # 确保性别也被更新（从界面读取）
        gender_text = self.lineEdit.text().strip()
        if gender_text:
            self.dict[f"{role}性别"] = gender_text

        # 确保年龄也被更新（从界面读取）
        age_text = self.age_pane.text().strip()
        if age_text:
            self.dict[f"{role}年龄"] = age_text

        if role == "本人":
            self.pushButton_11.setEnabled(True)
            self.pushButton_12.setEnabled(True)

    def work_tlak(self):
        """
        根据当前角色更新信息并保存案件。
        """
        if self.radioButton.isChecked():
            self.update_role_info("本人")
        elif self.radioButton_2.isChecked():
            self.update_role_info("证人")
        elif self.radioButton_3.isChecked():
            self.update_role_info("法人")

        self.discriminate()
        self.work_save()

    def get_template_path(self, role, case_type, has_construction_company, has_constuction_plant):
        """
        根据角色和案件类型返回对应的模板（包含工亡案件逻辑）
        """
        template_base_path = os.path.join(self.TEMPLATE_PATH, "谈话模板")

        # 首先检查是否为工亡案件或个人申请案件
        is_death_case, is_personal = self.get_current_case_config()

        # 如果是工亡案件，使用工亡案件模板
        if is_death_case:
            if is_personal:
                template_name = f"{role}谈话笔录（个人申请工亡案件）.docx"
            else:
                template_name = f"{role}谈话笔录（工亡案件）.docx"
        else:
            # 普通工伤案件，根据案件类型选择模板
            case_type_templates = {
                0: "本人谈话笔录（普通案件）.docx",
                1: "本人谈话笔录（工作前后案件）.docx",
                2: "本人谈话笔录（暴力伤害案件）.docx",
                3: "本人谈话笔录（患职业病案件）.docx",
                4: "本人谈话笔录（因工外出案件）.docx",
                5: "本人谈话笔录（上下班时案件）.docx"
            }

            witness_case_templates = {
                0: "证人谈话笔录（普通案件）.docx",
                1: "证人谈话笔录（工作前后案件）.docx",
                2: "证人谈话笔录（暴力伤害案件）.docx",
                3: "证人谈话笔录（患职业病案件）.docx",
                4: "证人谈话笔录（因工外出案件）.docx",
                5: "证人谈话笔录（上下班时案件）.docx"
            }

            legal_person_templates = {
                0: "法人谈话笔录（普通案件）.docx",
                1: "法人谈话笔录（工作前后案件）.docx",
                2: "法人谈话笔录（暴力伤害案件）.docx",
                3: "法人谈话笔录（患职业病案件）.docx",
                4: "法人谈话笔录（因工外出案件）.docx",
                5: "法人谈话笔录（上下班时案件）.docx"
            }

            role_templates = {
                "本人": case_type_templates.get(case_type, "本人谈话笔录（普通案件）.docx"),
                "证人": witness_case_templates.get(case_type, "证人谈话笔录（普通案件）.docx"),
                "法人": legal_person_templates.get(case_type, "法人谈话笔录（普通案件）.docx")
            }

            template_name = role_templates.get(role, "本人谈话笔录（普通案件）.docx")

        template_path = os.path.join(template_base_path, template_name)

        # 检查文件是否存在，如果不存在则使用默认模板
        if not os.path.exists(template_path):
            print(f"⚠️ 模板文件不存在: {template_path}")

            # 使用普通案件模板作为备用
            if role == "证人":
                default_template = os.path.join(template_base_path, "证人谈话笔录（普通案件）.docx")
            elif role == "法人":
                default_template = os.path.join(template_base_path, "法人谈话笔录（普通案件）.docx")
            else:
                default_template = os.path.join(template_base_path, "本人谈话笔录（普通案件）.docx")

            if os.path.exists(default_template):
                template_path = default_template
                print(f"✅ 使用备用模板: {default_template}")
            else:
                raise FileNotFoundError(f"模板文件不存在: {template_path}")

        print(f"🔍 选择的模板: {template_name}")
        print(f"🔍 模板路径: {template_path}")

        return template_path

    def get_content_config(self, role, case_type, has_construction_company, has_constuction_plant):
        """
        获取动态内容配置
        :param role: 角色类型（本人/证人/法人）
        :param case_type: 案件类型索引 (0-5)
        :param has_construction_company: 是否有用工单位
        :param has_constuction_plant: 是否有工地名称
        :return: 配置字典
        """
        # 案件类型描述
        case_descriptions = {
            0: "工伤保险条例第十四条第一款（普通案件）",
            1: "工伤保险条例第十四条第二款（工作前后案件）",
            2: "工伤保险条例第十四条第三款（暴力伤害案件）",
            3: "工伤保险条例第十四条第四款（患职业病案件）",
            4: "工伤保险条例第十四条第五款（因工外出案件）",
            5: "工伤保险条例第十四条第六款（上下班时案件）"
        }

        # 调查重点配置
        investigation_focus = {
            "本人": {
                0: "重点调查事故发生的具体经过、工作时间、工作地点、工作内容、操作规范性等情况",
                1: "重点调查工作前后的准备和收尾工作与事故发生的关联性、操作程序",
                2: "重点调查暴力伤害的发生原因、施暴者身份、与工作的关联性、因果关系",
                3: "重点调查职业病接触史、防护措施、诊断过程、症状表现",
                4: "重点调查外出事由、工作内容、事故与外出工作的关联性、审批程序",
                5: "重点调查上下班路线、时间、交通方式、事故地点与常规路线的关联性"
            },
            "证人": {
                0: "重点证实事故发生经过、现场情况、目击过程、操作规范性",
                1: "重点证实工作前后准备情况、操作程序、安全措施",
                2: "重点证实施暴过程、现场情况、因果关系、纠纷缘由",
                3: "重点证实职业危害接触情况、防护措施、症状表现",
                4: "重点证实外出事由、工作内容、事故情况、审批程序",
                5: "重点证实上下班路线、时间、事故经过、交通方式"
            },
            "法人": {
                0: "重点调查用工关系、公司管理制度、安全培训、责任划分情况",
                1: "重点调查工作安排、操作规范、事故预防措施、安全管理",
                2: "重点调查安全管理体系、纠纷处理机制、预防措施",
                3: "重点调查职业危害防护制度、体检安排、防护措施",
                4: "重点调查外出审批程序、管理责任、安全保障",
                5: "重点调查考勤制度、通勤管理、路线合理性"
            }
        }

        # 问题列表配置
        question_templates = {
            "本人": {
                0: [
                    "请详细介绍事故发生当天的具体情况",
                    "事故发生前你正在进行什么工作",
                    "事故发生的具体时间和地点",
                    "现场是否有其他人员在岗",
                    "公司是否进行过安全培训",
                    "是否使用了安全防护设备"
                ],
                1: [
                    "工作前进行了哪些准备工作",
                    "工作后进行了哪些收尾工作",
                    "事故发生在工作前还是工作后",
                    "准备工作与事故发生的关联性",
                    "公司对准备工作有什么规定"
                ],
                2: [
                    "请描述暴力伤害发生的具体经过",
                    "施暴者是什么人？与工作有什么关系",
                    "伤害发生的原因是什么",
                    "事前是否有过矛盾纠纷",
                    "公司是否知道相关情况"
                ],
                3: [
                    "你接触了哪些职业危害因素",
                    "接触这些危害因素有多长时间",
                    "公司提供了哪些防护措施",
                    "什么时候开始出现症状",
                    "是否进行过职业健康检查"
                ],
                4: [
                    "外出的具体事由是什么",
                    "外出是否经过公司批准",
                    "外出期间进行了哪些工作",
                    "事故发生的具体地点",
                    "外出期间的安全保障"
                ],
                5: [
                    "请描述上下班的常规路线",
                    "事故发生的具体地点是否在常规路线上",
                    "事故发生时的交通方式",
                    "上下班的具体时间",
                    "事故与上下班的关联性"
                ]
            },
            "证人": {
                0: [
                    "请描述你看到的事故发生经过",
                    "事故发生时的现场环境如何",
                    "受伤人员当时在进行什么操作",
                    "现场有哪些其他人员在岗",
                    "公司是否提供安全防护设备"
                ],
                1: [
                    "事故发生前受伤人员在做什么准备工作",
                    "事故发生后受伤人员在做什么收尾工作",
                    "事故发生在工作前还是工作后",
                    "准备工作与事故发生的关联性",
                    "操作是否符合安全规范"
                ],
                2: [
                    "请描述暴力伤害发生的具体经过",
                    "施暴者是什么身份",
                    "伤害发生前双方有什么争执",
                    "现场还有哪些人在场",
                    "公司是否知道相关人员之间的矛盾"
                ],
                3: [
                    "受伤人员接触了哪些职业危害因素",
                    "接触这些危害因素有多长时间",
                    "公司提供了哪些防护措施",
                    "受伤人员什么时候开始出现症状",
                    "公司是否定期进行健康检查"
                ],
                4: [
                    "受伤人员外出的具体事由是什么",
                    "外出是否经过公司批准",
                    "外出期间受伤人员进行了哪些工作",
                    "事故与外出工作有什么关联",
                    "外出期间的安全保障措施"
                ],
                5: [
                    "受伤人员上下班的常规路线是怎样的",
                    "事故发生的具体地点是否在常规路线上",
                    "事故发生时的交通方式",
                    "事故是否与上下班有必然联系",
                    "上下班时间的安排"
                ]
            },
            "法人": {
                0: [
                    "请介绍公司与受伤人员的用工关系",
                    "受伤人员的工作岗位和职责",
                    "公司有哪些安全管理制度",
                    "是否进行过安全培训和检查",
                    "事故发生后公司采取了哪些措施"
                ],
                1: [
                    "公司对工作前后准备工作的管理规定",
                    "受伤人员是否按照公司规定进行操作",
                    "公司是否提供了必要的安全防护设备",
                    "事故与工作前后的准备工作有什么关系",
                    "公司对此类事故有什么预防措施"
                ],
                2: [
                    "公司对安全管理有什么规定",
                    "是否知道相关人员之间的矛盾",
                    "公司有什么纠纷处理机制",
                    "事故发生后公司采取了什么措施",
                    "公司是否认可此次伤害与工作有关"
                ],
                3: [
                    "公司的职业危害防护措施有哪些",
                    "是否定期进行职业健康检查",
                    "受伤人员接触了哪些职业危害因素",
                    "公司是否提供了防护用品",
                    "公司对职业病诊断有什么态度"
                ],
                4: [
                    "公司对外出工作的管理规定",
                    "受伤人员外出是否经过批准",
                    "外出的事由是什么",
                    "公司对外出人员有什么安全保障措施",
                    "事故与外出工作有什么关系"
                ],
                5: [
                    "公司的考勤制度是怎样的",
                    "受伤人员的上下班路线是否合理",
                    "公司是否提供通勤交通工具",
                    "事故发生在什么时间",
                    "公司是否认可此次事故为上下班途中"
                ]
            }
        }

        # 调查结论模板
        investigation_conclusions = {
            "本人": {
                0: "经调查，受伤职工在工作时间、工作场所内，因工作原因受到事故伤害。",
                1: "经调查，受伤职工在工作前后从事与工作有关的预备性或收尾性工作受到事故伤害。",
                2: "经调查，受伤职工在工作时间、工作场所内，因履行工作职责受到暴力等意外伤害。",
                3: "经调查，受伤职工患职业病，符合职业病诊断标准。",
                4: "经调查，受伤职工因工外出期间，由于工作原因受到伤害。",
                5: "经调查，受伤职工在上下班途中，受到非本人主要责任的交通事故伤害。"
            },
            "证人": {
                0: "经证人证实，受伤职工在工作过程中发生事故伤害，事实清楚。",
                1: "经证人证实，受伤职工在工作前后从事相关工作受到事故伤害。",
                2: "经证人证实，受伤职工因履行工作职责受到暴力伤害。",
                3: "经证人证实，受伤职工接触职业危害因素并出现相应症状。",
                4: "经证人证实，受伤职工因工外出期间发生事故伤害。",
                5: "经证人证实，受伤职工在上下班途中发生交通事故伤害。"
            },
            "法人": {
                0: "公司确认受伤职工为正式职工，事故发生在工作时间和工作场所内。",
                1: "公司确认受伤职工在工作前后从事相关工作，符合工作安排。",
                2: "公司确认受伤职工因工作原因受到暴力伤害，愿意承担责任。",
                3: "公司确认受伤职工接触职业危害因素，配合职业病诊断。",
                4: "公司确认受伤职工因工外出，事故与外出工作有关。",
                5: "公司确认受伤职工上下班路线合理，事故发生在上下班途中。"
            }
        }

        # 获取当前日期和时间
        current_date = datetime.datetime.now().strftime("%Y年%m月%d日")
        current_time = datetime.datetime.now().strftime("%H时%M分")

        # 构建返回配置
        config = {
            "案件类型": case_descriptions.get(case_type, "工伤保险条例第十四条第一款（普通案件）"),
            "调查重点": investigation_focus.get(role, {}).get(case_type, "重点调查事故相关情况"),
            "问题列表": "\n".join(
                [f"{i + 1}. {q}" for i, q in enumerate(question_templates.get(role, {}).get(case_type, []))]),
            "调查结论": investigation_conclusions.get(role, {}).get(case_type, "经调查，事故情况属实。"),
            "用工情况": f"有用工单位：{self.construction_company.currentText()}" if has_construction_company else "无用工单位",
            "工地情况": f"在{self.constuction_plant.currentText()}工地" if has_constuction_plant else "无特定工地",
            "当前日期": current_date,
            "当前时间": current_time,
            "调查人员": "工伤认定调查人员",
            "记录人员": "谈话记录人员",
            "调查地点": "公司办公室",
            "_案件类型编号": case_type + 1,  # 内部使用，用于模板逻辑判断
            "_角色类型": role  # 内部使用，用于模板逻辑判断
        }

        # 添加角色特定的配置
        if role == "本人":
            config.update({
                "本人确认": "以上内容属实，本人确认。",
                "本人签字": "________________",
                "签字日期": current_date
            })
        elif role == "证人":
            config.update({
                "证人确认": "以上证言属实，本人确认。",
                "证人签字": "________________",
                "签字日期": current_date
            })
        elif role == "法人":
            config.update({
                "公司确认": "以上内容属实，公司确认。",
                "公司盖章": "[公司公章]",
                "法人签字": "________________",
                "签字日期": current_date
            })

        print(f"📊 生成{role}配置 - 案件类型: {case_type}, 用工单位: {has_construction_company}, 工地: {has_constuction_plant}")
        return config

    def replace_in_paragraph(self, paragraph, content_config):
        """
        在段落中进行内容替换
        """
        for key, value in content_config.items():
            if key in paragraph.text:
                # 保持原有的格式
                for run in paragraph.runs:
                    if key in run.text:
                        run.text = run.text.replace(key, value)

    def discriminate(self):
        """
        根据用户选择的案件类型、角色、用工单位和工地名称生成模板文件路径。
        """
        number = self.comboBox.currentIndex()  # 获取案件类型索引
        role = "本人" if self.radioButton.isChecked() else "证人" if self.radioButton_2.isChecked() else "法人"
        has_construction_company = bool(self.construction_company.currentText())  # 是否有用工单位
        has_constuction_plant = bool(self.constuction_plant.currentText())  # 是否有工地名称

        # 获取模板路径（传递 case_type 参数）
        self.open_file_path = self.get_template_path(role, number, has_construction_company, has_constuction_plant)
        # 检查文件是否存在
        if not os.path.exists(self.open_file_path):
            print(f"文件不存在: {self.open_file_path}")
            self.label_14.setText('未找到模板文件，请检查配置')
            self.label_14.setStyleSheet("""QLabel{color:red;}""")
            return

    def process_id_info(self, role):
        """处理身份证信息并更新性别显示"""
        id_key = f"{role}身份证号"
        gender_key = f"{role}性别"

        idcard = self.dict.get(id_key, "")
        if not idcard:
            return

        # 更新性别显示
        if len(idcard) == 18:
            sex = idcard[16]  # 第17位数字
            gender = "女" if int(sex) % 2 == 0 else "男"
            self.lineEdit.setText(gender)  # 确保这是显示性别的文本框
            self.dict[gender_key] = gender
        elif len(idcard) == 15:
            sex = idcard[14]  # 15位身份证的最后一位
            gender = "女" if int(sex) % 2 == 0 else "男"
            self.lineEdit.setText(gender)
            self.dict[gender_key] = gender

    def id_finish(self):
        """
        根据当前角色处理身份证信息。
        """
        if self.radioButton.isChecked():
            self.process_id_info("本人")
        elif self.radioButton_2.isChecked():
            self.process_id_info("证人")
        elif self.radioButton_3.isChecked():
            self.process_id_info("法人")

    def birthday(self):
        """
        根据当前角色计算年龄。
        """
        if self.radioButton.isChecked():
            self.calculate_age_from_id("本人")
        elif self.radioButton_2.isChecked():
            self.calculate_age_from_id("证人")
        elif self.radioButton_3.isChecked():
            self.calculate_age_from_id("法人")

    def get_self_introduction(self):
        """
        根据当前选择的角色生成自我介绍语句
        返回：自我介绍字符串
        """
        # 获取当前选择的角色
        if self.radioButton.isChecked():  # 本人角色
            return self.get_person_introduction("本人")
        elif self.radioButton_2.isChecked():  # 证人角色
            return self.get_witness_introduction()
        elif self.radioButton_3.isChecked():  # 法人角色
            return self.get_legal_person_introduction()
        else:
            # 默认返回本人自我介绍
            return self.get_person_introduction("本人")

    def get_person_introduction(self, role="本人"):
        """
        生成本人自我介绍语句
        :param role: 角色类型（本人/法人）
        :return: 自我介绍字符串
        """
        # 直接从界面读取数据
        company = self.company_pane.currentText().strip()
        employer = self.construction_company.currentText().strip()
        site = self.constuction_plant.currentText().strip()

        # 从字典获取个人信息
        name = self.dict.get('本人姓名', '')
        position = self.dict.get('本人岗位', '')
        id_address = self.dict.get('本人身份证地址', '')

        print(f"🔍 {role}自我介绍调试 - 公司: '{company}', 单位: '{employer}', 工地: '{site}'")

        # 情况1：只有公司名称
        if company and not employer and not site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，从事{position}工作。"
            print(f"✅ {role}使用情况1：只有公司名称")

        # 情况2：有公司名称和用人单位
        elif company and employer and not site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{employer}工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{employer}工作，从事{position}工作。"
            print(f"✅ {role}使用情况2：公司名称 + 用人单位")

        # 情况3：有公司名称、用人单位和工地名称
        elif company and employer and site:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{employer}承建{site}工地工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{employer}承建{site}工地工作，从事{position}工作。"
            print(f"✅ {role}使用情况3：公司名称 + 用人单位 + 工地名称")

        # 情况4：有公司名称和工地名称（没有用人单位）
        elif company and site and not employer:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的职工，被指派到{site}工地工作，从事{position}工作。"
            else:
                result = f"答：我是{name}，系{company}的职工，被指派到{site}工地工作，从事{position}工作。"
            print(f"✅ {role}使用情况4：公司名称 + 工地名称")

        # 默认情况（没有公司信息）
        else:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，从事{position}工作。"
            else:
                result = f"答：我是{name}，从事{position}工作。"
            print(f"✅ {role}使用默认情况：没有公司信息")

        print(f"✅ 最终{role}自我介绍: {result}")
        return result

    def get_legal_person_introduction(self):
        """
        生成法人自我介绍语句
        返回：法人自我介绍字符串
        """
        # 直接从界面读取公司信息
        company = self.company_pane.currentText().strip()

        # 从字典获取法人个人信息
        name = self.dict.get('法人姓名', '')
        position = self.dict.get('法人职务', '负责人')  # 默认值
        id_address = self.dict.get('法人身份证地址', '')  # 获取法人身份证地址

        print(f"🔍 法人自我介绍调试 - 公司: '{company}', 姓名: '{name}', 职务: '{position}'")

        # 情况1：有公司名称和法人姓名
        if company and name and position:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的{position}，负责公司的全面管理工作。"
            else:
                result = f"答：我是{name}，系{company}的{position}，负责公司的全面管理工作。"
            print("✅ 法人使用情况1：完整信息")

        # 情况2：有公司名称和法人姓名，但无职务
        elif company and name and not position:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系{company}的负责人，负责公司的管理工作。"
            else:
                result = f"答：我是{name}，系{company}的负责人，负责公司的管理工作。"
            print("✅ 法人使用情况2：无职务信息")

        # 情况3：只有公司名称
        elif company and not name:
            if id_address:
                result = f"答：我住在{id_address}，是{company}的负责人，负责公司的管理工作。"
            else:
                result = f"答：我是{company}的负责人，负责公司的管理工作。"
            print("✅ 法人使用情况3：只有公司名称")

        # 情况4：只有法人姓名
        elif name and not company:
            if id_address:
                result = f"答：我是{name}，身份证地址为{id_address}，系公司的负责人，负责管理工作。"
            else:
                result = f"答：我是{name}，系公司的负责人，负责管理工作。"
            print("✅ 法人使用情况4：只有法人姓名")

        # 默认情况（没有信息）
        else:
            if id_address:
                result = f"答：我身份证地址为{id_address}，是公司负责人。"
            else:
                result = "答：我是公司负责人。"
            print("✅ 法人使用默认情况：没有信息")

        print(f"✅ 最终法人自我介绍: {result}")
        return result

    def new_case(self):
        """
        开始新案件，重置案件文件夹信息
        """
        self.current_case_folder = None
        self.current_person_name = ""
        self.clear_fields()
        self.lineEdit_2.clear()
        self.label_14.setText('已开始新案件')
        self.label_14.setStyleSheet("""QLabel{color:green;}""")
        print("✅ 已开始新案件")

if __name__ == "__main__":
    import sys
    app = QApplication(sys.argv)
    window = tanhua_pane()
    window.show()
    sys.exit(app.exec_())