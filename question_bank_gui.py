import pandas as pd
import random
import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext, filedialog
from typing import List, Dict, Optional
from datetime import datetime
import threading

# QuestionBank类保持不变
class QuestionBank:
    def __init__(self):
        self.questions = []  # 存储所有题目
        self.case_questions = []  # 专门存储案例题（包含多个子题）
        self.current_questions = []  # 当前出题列表
        self.current_index = 0  # 当前题目索引
        self.current_subquestion_index = 0  # 当前案例题的子题索引
        
    def load_excel_files(self, folder_path: str):
        """加载指定文件夹下的所有Excel文件"""
        excel_files = [f for f in os.listdir(folder_path) if f.endswith(('.xlsx', '.xls'))]
        self.questions = []
        self.case_questions = []
        if not excel_files:
            print(f"在文件夹 {folder_path} 中未找到Excel文件")
            return False
        
        total_questions = 0
        total_case_subquestions = 0
        
        for excel_file in excel_files:
            file_path = os.path.join(folder_path, excel_file)
            print(f"正在加载: {excel_file}")
            
            try:
                # 读取Excel文件
                df = pd.read_excel(file_path)
                
                # 处理案例题
                current_case_material = ""
                current_case_subquestions = []
                collecting_case = False
                
                for idx, row in df.iterrows():
                    # 检查是否是案例题的题干材料行
                    is_case_material_row = False
                    
                    # 判断逻辑：题型是案例题，且A-I列都为空
                    if row['题型'] == '案例题':
                        # 检查所有选项列是否都为空或NaN
                        options_empty = True
                        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']:
                            if col in row and pd.notna(row[col]) and str(row[col]).strip():
                                options_empty = False
                                break
                        
                        # 如果答案列为空，也认为是材料行
                        answer_empty = pd.isna(row.get('答案', '')) or str(row.get('答案', '')).strip() == ''
                        
                        if options_empty and answer_empty:
                            is_case_material_row = True
                    
                    if is_case_material_row:
                        # 如果之前正在收集一个案例题，先保存它
                        if collecting_case and current_case_material and current_case_subquestions:
                            case_question = {
                                '题型': '案例题',
                                '题干': current_case_material,
                                '子题': current_case_subquestions.copy(),
                                '来源文件': excel_file,
                                '难易度': '',  # 案例题整体的难度
                                '知识类别': '',  # 案例题整体的类别
                                '是否保命题': '',  # 案例题整体的保命题标记
                            }
                            self.case_questions.append(case_question)
                            total_case_subquestions += len(current_case_subquestions)
                        
                        # 开始新的案例题收集
                        current_case_material = row['题干'] if pd.notna(row.get('题干')) else ""
                        current_case_subquestions = []
                        collecting_case = True
                        continue
                    
                    # 如果是案例题的子题（在收集案例题的过程中）
                    if collecting_case and row['题型'] == '案例题':
                        # 创建子题
                        subquestion = {
                            '题干': row['题干'] if pd.notna(row.get('题干')) else "",
                            '选项': {
                                'A': row.get('A', ''),
                                'B': row.get('B', ''),
                                'C': row.get('C', ''),
                                'D': row.get('D', ''),
                                'E': row.get('E', ''),
                                'F': row.get('F', ''),
                                'G': row.get('G', ''),
                                'H': row.get('H', ''),
                                'I': row.get('I', '')
                            },
                            '答案': str(row.get('答案', '')).strip(),
                            '出自规范': row.get('出自规范', ''),
                            '难易度': row.get('难易度', ''),
                            '知识类别': row.get('知识类别', ''),
                            '是否保命题': str(row.get('是否保命题', '')).strip()
                        }
                        current_case_subquestions.append(subquestion)
                        continue
                    
                    # 如果不是案例题，或者是案例题材料行之后的普通行
                    if not collecting_case or row['题型'] != '案例题':
                        # 保存上一个案例题（如果有）
                        if collecting_case and current_case_material and current_case_subquestions:
                            case_question = {
                                '题型': '案例题',
                                '题干': current_case_material,
                                '子题': current_case_subquestions.copy(),
                                '来源文件': excel_file,
                                '难易度': '',  # 案例题整体的难度
                                '知识类别': '',  # 案例题整体的类别
                                '是否保命题': '',  # 案例题整体的保命题标记
                            }
                            self.case_questions.append(case_question)
                            total_case_subquestions += len(current_case_subquestions)
                            collecting_case = False
                        
                        # 处理普通题目
                        if row['题型'] != '案例题':  # 确保不是案例题材料行
                            question = {
                                '题型': row['题型'],
                                '题干': row['题干'] if pd.notna(row.get('题干')) else "",
                                '选项': {
                                    'A': row.get('A', ''),
                                    'B': row.get('B', ''),
                                    'C': row.get('C', ''),
                                    'D': row.get('D', ''),
                                    'E': row.get('E', ''),
                                    'F': row.get('F', ''),
                                    'G': row.get('G', ''),
                                    'H': row.get('H', ''),
                                    'I': row.get('I', '')
                                },
                                '答案': str(row.get('答案', '')).strip(),
                                '出自规范': row.get('出自规范', ''),
                                '来源文件': excel_file,
                                '难易度': row.get('难易度', ''),
                                '知识类别': row.get('知识类别', ''),
                                '是否保命题': str(row.get('是否保命题', '')).strip()
                            }
                            self.questions.append(question)
                            total_questions += 1
            
                # 处理文件末尾的案例题
                if collecting_case and current_case_material and current_case_subquestions:
                    case_question = {
                        '题型': '案例题',
                        '题干': current_case_material,
                        '子题': current_case_subquestions.copy(),
                        '来源文件': excel_file,
                        '难易度': '',  # 案例题整体的难度
                        '知识类别': '',  # 案例题整体的类别
                        '是否保命题': '',  # 案例题整体的保命题标记
                    }
                    self.case_questions.append(case_question)
                    total_case_subquestions += len(current_case_subquestions)
                
            except Exception as e:
                print(f"加载文件 {excel_file} 时出错: {e}")
                import traceback
                traceback.print_exc()
        
        print(f"\n加载完成！")
        print(f"普通题目: {len(self.questions)} 道")
        print(f"案例题: {len(self.case_questions)} 个（包含 {total_case_subquestions} 个子题）")
        print(f"总题目数: {len(self.questions) + total_case_subquestions} 道")
        
        # 统计保命题数量
        important_questions = self.filter_questions(important=True)
        print(f"保命题数量: {len(important_questions)} 道")
        
        return True
    
    def filter_questions(self, question_type: str = None, difficulty: str = None, 
                        knowledge_category: str = None, source_file: str = None,
                        important: bool = None):
        """根据条件筛选题目"""
        filtered = []
        
        # 筛选普通题目
        for q in self.questions:
            if question_type and q['题型'] != question_type:
                continue
            if difficulty and q['难易度'] != difficulty:
                continue
            if knowledge_category and q['知识类别'] != knowledge_category:
                continue
            if source_file and q['来源文件'] != source_file:
                continue
            if important is not None:
                # 检查是否保命题
                is_important = self._is_important_question(q['是否保命题'])
                if important and not is_important:
                    continue
                if not important and is_important:
                    continue
            filtered.append(q)
        
        # 筛选案例题
        if not question_type or question_type == '案例题':
            for case in self.case_questions:
                if source_file and case['来源文件'] != source_file:
                    continue
                
                # 对于案例题，我们需要展开其子题
                for sub_idx, subq in enumerate(case['子题']):
                    if difficulty and subq['难易度'] != difficulty:
                        continue
                    if knowledge_category and subq['知识类别'] != knowledge_category:
                        continue
                    if important is not None:
                        # 检查是否保命题
                        is_important = self._is_important_question(subq['是否保命题'])
                        if important and not is_important:
                            continue
                        if not important and is_important:
                            continue
                    
                    # 创建展开的题目
                    expanded_question = {
                        '题型': '案例题',
                        '案例材料': case['题干'],
                        '案例序号': len([f for f in filtered if f.get('案例材料')]) + 1,
                        '子题序号': sub_idx + 1,
                        '题干': subq['题干'],
                        '选项': subq['选项'],
                        '答案': subq['答案'],
                        '出自规范': subq['出自规范'],
                        '来源文件': case['来源文件'],
                        '难易度': subq['难易度'],
                        '知识类别': subq['知识类别'],
                        '是否保命题': subq['是否保命题'],
                        'is_case_subquestion': True,
                        'case_id': id(case)  # 用于标识属于同一个案例
                    }
                    filtered.append(expanded_question)
        
        return filtered
    
    def _is_important_question(self, important_field: str) -> bool:
        """判断是否为保命题"""
        if not important_field:
            return False
        
        important_field = str(important_field).strip().upper()
        # 支持多种标记方式：是、yes、y、1、√等
        important_indicators = ['是', 'YES', 'Y', '1', '√', 'TRUE', 'T', '保命题']
        
        for indicator in important_indicators:
            if indicator in important_field:
                return True
        
        return False
    
    def setup_practice_session(self, questions: List[Dict], random_order: bool = True):
        """设置练习会话"""
        if not questions:
            print("没有符合条件的题目")
            return False
        
        self.current_questions = questions.copy()
        
        # 对随机排序进行特殊处理，确保同一案例的子题连续出现
        if random_order:
            # 先分离案例题子题和普通题目
            case_subquestions = []
            regular_questions = []
            
            for q in self.current_questions:
                if q.get('is_case_subquestion', False):
                    case_subquestions.append(q)
                else:
                    regular_questions.append(q)
            
            # 打乱普通题目
            random.shuffle(regular_questions)
            
            # 对案例题子题进行分组和打乱
            case_groups = {}
            for q in case_subquestions:
                case_id = q.get('case_id')
                if case_id not in case_groups:
                    case_groups[case_id] = []
                case_groups[case_id].append(q)
            
            # 打乱案例组的顺序，但保持每个案例内子题的顺序
            case_groups_list = list(case_groups.values())
            random.shuffle(case_groups_list)
            
            # 重新组合
            self.current_questions = regular_questions
            for group in case_groups_list:
                # 按子题序号排序，确保同一个案例的子题按顺序出现
                group.sort(key=lambda x: x.get('子题序号', 0))
                self.current_questions.extend(group)
        
        self.current_index = 0
        self.current_subquestion_index = 0
        return True
    
    def get_next_question(self) -> Optional[Dict]:
        """获取下一道题目"""
        if self.current_index >= len(self.current_questions):
            return None
        
        question = self.current_questions[self.current_index]
        self.current_index += 1
        return question
    
    def get_question_by_index(self, index: int) -> Optional[Dict]:
        """根据索引获取题目"""
        if 0 <= index < len(self.current_questions):
            return self.current_questions[index]
        return None
    
    def display_question(self, question: Dict, question_num: int, total_questions: int):
        """显示题目"""
        print("\n" + "="*60)
        print(f"题目 {question_num}/{total_questions}")
        print(f"题型: {question['题型']} | 难度: {question['难易度']} | 类别: {question['知识类别']}")
        print(f"来源: {question['来源文件']}")
        
        # 显示保命题标记
        if self._is_important_question(question.get('是否保命题', '')):
            print(f"⭐ 保命题")
        
        # 如果是案例题的子题，显示案例材料
        if question.get('is_case_subquestion', False):
            print(f"案例题第 {question.get('案例序号', 0)} 题 - 子题 {question.get('子题序号', 0)}")
            print("-"*60)
            print(f"【案例材料】")
            print(f"{question['案例材料']}")
            print("-"*60)
        
        print("-"*60)
        
        # 显示题干
        print(f"\n{question['题干']}\n")
        
        # 显示选项（如果有）
        options = question['选项']
        has_options = False
        for key, value in options.items():
            if pd.notna(value) and str(value).strip():
                print(f"{key}. {value}")
                has_options = True
    
    def check_answer(self, user_answer: str, correct_answer: str, question_type: str) -> bool:
        """检查答案"""
        user_answer = user_answer.strip().upper()
        correct_answer = correct_answer.upper()
        
        if question_type == '多选题':
            # 对多选题答案进行排序比较（如"AB"和"BA"应该被认为是相同的）
            return sorted(user_answer) == sorted(correct_answer)
        else:
            return user_answer == correct_answer
    
    def practice_session(self):
        """进行练习会话"""
        correct_count = 0
        total_questions = len(self.current_questions)
        
        print(f"\n开始练习，共 {total_questions} 道题目")
        print("输入 'quit' 退出练习，输入 'skip' 跳过当前题目\n")
        
        current_case_id = None  # 跟踪当前案例ID，避免重复显示案例材料
        
        while self.current_index <= len(self.current_questions):
            if self.current_index == len(self.current_questions):
                break
                
            question = self.get_next_question()
            if not question:
                break
            
            # 检查是否需要显示新的案例材料
            if question.get('is_case_subquestion', False):
                if current_case_id != question.get('case_id'):
                    current_case_id = question.get('case_id')
                # 否则继续使用当前案例
            
            self.display_question(question, self.current_index, total_questions)
            
            # 获取用户答案
            while True:
                user_input = input("\n请输入答案: ").strip()
                
                if user_input.lower() == 'quit':
                    print("退出练习")
                    return
                elif user_input.lower() == 'skip':
                    print("跳过此题")
                    break
                
                if not user_input:
                    print("请输入答案！")
                    continue
                
                # 检查答案
                is_correct = self.check_answer(user_input, question['答案'], question['题型'])
                
                # 显示结果
                print("\n" + "="*60)
                if is_correct:
                    print("✅ 回答正确！")
                    correct_count += 1
                else:
                    print("❌ 回答错误")
                    print(f"正确答案: {question['答案']}")
                
                # 显示解析
                if pd.notna(question['出自规范']) and str(question['出自规范']).strip():
                    print(f"\n📚 出自规范/解析:")
                    print(f"{question['出自规范']}")
                
                print(f"当前正确率: {correct_count}/{self.current_index} ({correct_count/max(1, self.current_index)*100:.1f}%)")
                break
        
        # 练习结束
        print("\n" + "="*60)
        print("练习结束！")
        print(f"总题数: {total_questions}")
        print(f"答对题数: {correct_count}")
        print(f"正确率: {correct_count/max(1, total_questions)*100:.1f}%")
        
        # 统计保命题的练习情况
        important_correct = 0
        important_total = 0
        for q in self.current_questions:
            if self._is_important_question(q.get('是否保命题', '')):
                important_total += 1
        
        if important_total > 0:
            print(f"\n保命题统计: {important_total} 道")
            print("="*60)
        
    def get_statistics(self):
        """获取题库统计信息"""
        stats = {
            'total_regular_questions': len(self.questions),
            'total_cases': len(self.case_questions),
            'total_case_subquestions': sum(len(case['子题']) for case in self.case_questions),
            'total_all_questions': len(self.questions) + sum(len(case['子题']) for case in self.case_questions),
            
            'question_types': {},
            'difficulties': {},
            'knowledge_categories': {},
            'source_files': {},
            'important_questions': 0,  # 保命题数量
        }
        
        # 统计普通题目
        for q in self.questions:
            # 题型统计
            qtype = q['题型']
            stats['question_types'][qtype] = stats['question_types'].get(qtype, 0) + 1
            
            # 难度统计
            diff = q['难易度'] or '未分类'
            stats['difficulties'][diff] = stats['difficulties'].get(diff, 0) + 1
            
            # 知识类别统计
            cat = q['知识类别'] or '未分类'
            stats['knowledge_categories'][cat] = stats['knowledge_categories'].get(cat, 0) + 1
            
            # 来源文件统计
            source = q['来源文件']
            stats['source_files'][source] = stats['source_files'].get(source, 0) + 1
            
            # 保命题统计
            if self._is_important_question(q['是否保命题']):
                stats['important_questions'] += 1
        
        # 统计案例题子题
        for case in self.case_questions:
            # 来源文件统计
            source = case['来源文件']
            stats['source_files'][source] = stats['source_files'].get(source, 0) + len(case['子题'])
            
            # 案例题题型统计
            stats['question_types']['案例题'] = stats['question_types'].get('案例题', 0) + len(case['子题'])
            
            # 统计子题的难度和类别
            for subq in case['子题']:
                diff = subq['难易度'] or '未分类'
                stats['difficulties'][diff] = stats['difficulties'].get(diff, 0) + 1
                
                cat = subq['知识类别'] or '未分类'
                stats['knowledge_categories'][cat] = stats['knowledge_categories'].get(cat, 0) + 1
                
                # 保命题统计
                if self._is_important_question(subq['是否保命题']):
                    stats['important_questions'] += 1
        
        return stats

class ExamPracticeGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("考试刷题系统")
        self.root.geometry("1300x900")
        
        # 设置图标
        try:
            self.root.iconbitmap('icon.ico')
        except:
            pass
        
        # 初始化题库
        self.bank = QuestionBank()
        self.current_question_index = 0
        self.total_questions = 0
        self.correct_count = 0
        self.selected_options = set()
        self.practice_started = False
        self.user_answers = {}
        self.single_choice_var = None  # 新增：用于单选题的变量
        
        # 创建样式
        self.setup_styles()
        
        # 创建主框架
        self.setup_ui()
        
        # 自动加载题库
        self.auto_load_questions()
    
    def setup_styles(self):
        """设置样式"""
        style = ttk.Style()
        style.theme_use('clam')
        self.root.configure(bg='#f0f0f0')
        style.configure('Title.TLabel', font=('Arial', 12, 'bold'))
        style.configure('Status.TLabel', font=('Arial', 9))
        style.configure('Question.TLabel', font=('Arial', 10))
    
    def setup_ui(self):
        """设置用户界面"""
        # 创建主框架
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 配置网格权重
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(0, weight=1)
        
        # 左侧筛选面板
        self.setup_filter_panel(main_frame)
        
        # 右侧主区域
        self.setup_main_panel(main_frame)
        
        # 底部状态栏
        self.setup_status_bar()
    
    def setup_filter_panel(self, parent):
        """设置筛选面板"""
        filter_frame = ttk.LabelFrame(parent, text="筛选设置", padding="8")
        filter_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 10))
        
        # 快速筛选按钮
        ttk.Label(filter_frame, text="快速筛选：", style='Title.TLabel').grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 5))
        
        self.filter_type = tk.StringVar(value="all")
        
        filter_buttons = [
            ("全部题目", "all"),
            ("仅保命题", "important"),
            ("仅案例题", "case_only"),
            ("普通题目", "regular_only")
        ]
        
        for i, (text, value) in enumerate(filter_buttons):
            btn = ttk.Radiobutton(filter_frame, text=text, variable=self.filter_type, 
                                 value=value, command=self.on_filter_change)
            btn.grid(row=i+1, column=0, sticky=tk.W, pady=2, padx=2)
        
        # 随机出题
        self.random_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(filter_frame, text="随机出题", variable=self.random_var).grid(
            row=len(filter_buttons)+1, column=0, columnspan=2, sticky=tk.W, pady=2, padx=2)
        
        # 开始练习按钮
        ttk.Button(filter_frame, text="开始练习", command=self.start_practice, width=20).grid(
            row=len(filter_buttons)+2, column=0, columnspan=2, pady=(10, 0), sticky=tk.W+tk.E)
        
        # 加载题库按钮
        ttk.Button(filter_frame, text="重新加载题库", command=self.reload_questions, width=20).grid(
            row=len(filter_buttons)+3, column=0, columnspan=2, pady=(5, 0), sticky=tk.W+tk.E)
        
        # 查看统计按钮
        ttk.Button(filter_frame, text="查看统计", command=self.show_statistics, width=20).grid(
            row=len(filter_buttons)+4, column=0, columnspan=2, pady=(5, 0), sticky=tk.W+tk.E)
    
    def setup_main_panel(self, parent):
        """设置主面板"""
        main_frame = ttk.Frame(parent)
        main_frame.grid(row=0, column=1, sticky=(tk.W, tk.E, tk.N, tk.S))
        main_frame.columnconfigure(0, weight=1)
        main_frame.rowconfigure(1, weight=1)
        main_frame.rowconfigure(3, weight=3)
        
        # 顶部状态栏
        status_frame = ttk.Frame(main_frame)
        status_frame.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        self.progress_label = ttk.Label(status_frame, text="准备开始练习", style='Status.TLabel')
        self.progress_label.pack(side=tk.LEFT)
        
        # 创建进度条
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(main_frame, variable=self.progress_var, maximum=100, length=300)
        self.progress_bar.grid(row=0, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # 题目显示区域
        question_frame = ttk.LabelFrame(main_frame, text="当前题目", padding="10")
        question_frame.grid(row=1, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        question_frame.columnconfigure(0, weight=1)
        question_frame.rowconfigure(0, weight=1)
        
        # 创建滚动文本框显示题目
        self.question_text = scrolledtext.ScrolledText(question_frame, wrap=tk.WORD, height=8,
                                                      font=('Arial', 10), state='disabled')
        self.question_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 选项区域
        self.options_frame = ttk.LabelFrame(main_frame, text="请选择答案：", padding="8")
        self.options_frame.grid(row=2, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        self.options_frame.columnconfigure(0, weight=1)
        
        self.option_vars = {}
        self.option_buttons = []
        
        # 控制按钮区域（保持按钮在一起）
        control_frame = ttk.Frame(main_frame)
        control_frame.grid(row=3, column=0, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # 上一题按钮
        self.prev_button = ttk.Button(control_frame, text="上一题", command=self.prev_question, state='disabled', width=10)
        self.prev_button.pack(side=tk.LEFT, padx=(0, 10))
        
        # 提交答案按钮
        self.submit_button = ttk.Button(control_frame, text="提交答案", command=self.submit_answer, state='disabled', width=15)
        self.submit_button.pack(side=tk.LEFT, padx=(0, 10))
        
        # 下一题按钮
        self.next_button = ttk.Button(control_frame, text="下一题", command=self.next_question, state='disabled', width=10)
        self.next_button.pack(side=tk.LEFT)
        
        # 结果显示区域
        result_frame = ttk.LabelFrame(main_frame, text="答题结果与解析", padding="10")
        result_frame.grid(row=4, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        result_frame.columnconfigure(0, weight=1)
        result_frame.rowconfigure(0, weight=1)
        
        # 创建文本框显示结果和解析
        self.result_text = scrolledtext.ScrolledText(result_frame, wrap=tk.WORD, height=15,
                                                    font=('Arial', 10), state='disabled')
        self.result_text.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # 底部统计信息
        stats_frame = ttk.Frame(main_frame)
        stats_frame.grid(row=5, column=0, sticky=(tk.W, tk.E), pady=(10, 0))
        
        self.stats_label = ttk.Label(stats_frame, text="正确率: 0% | 已答: 0/0 | 正确: 0 | 错误: 0", style='Status.TLabel')
        self.stats_label.pack()
    
    def setup_status_bar(self):
        """设置状态栏"""
        self.status_bar = ttk.Label(self.root, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.grid(row=1, column=0, sticky=(tk.W, tk.E))
    
    def auto_load_questions(self):
        """自动加载题库"""
        self.status_bar.config(text="正在自动加载题库...")
        
        possible_paths = [
            '.',
            './excel_files',
            os.path.join(os.path.dirname(__file__), 'excel_files'),
            os.path.join(os.path.dirname(__file__), '题库'),
        ]
        
        loaded = False
        for folder_path in possible_paths:
            if os.path.exists(folder_path):
                if self.bank.load_excel_files(folder_path):
                    self.status_bar.config(text=f"题库加载成功，路径: {folder_path}")
                    loaded = True
                    break
        
        if not loaded:
            self.status_bar.config(text="警告：未找到Excel文件，题库为空")
            messagebox.showwarning("警告", "未找到Excel文件，题库为空。请将Excel文件放在程序所在目录或excel_files文件夹中。")
    
    def on_filter_change(self):
        """筛选类型变化"""
        pass
    
    def start_practice(self):
        """开始练习"""
        filter_type = self.filter_type.get()
        random_order = self.random_var.get()
        
        questions = []
        
        if filter_type == 'all':
            questions = self.bank.filter_questions()
        elif filter_type == 'important':
            questions = self.bank.filter_questions(important=True)
        elif filter_type == 'case_only':
            questions = self.bank.filter_questions(question_type='案例题')
        elif filter_type == 'regular_only':
            all_questions = []
            for q in self.bank.questions:
                if q['题型'] != '案例题':
                    all_questions.append(q)
            questions = all_questions
        
        if not questions:
            messagebox.showinfo("提示", "没有找到符合条件的题目")
            return
        
        if self.bank.setup_practice_session(questions, random_order):
            self.current_question_index = 0
            self.total_questions = len(questions)
            self.correct_count = 0
            self.practice_started = True
            self.user_answers.clear()
            
            # 启用按钮
            self.submit_button.config(state='normal')
            self.prev_button.config(state='normal')
            self.next_button.config(state='normal')
            
            # 显示第一题
            self.show_question()
            
            # 更新统计
            self.update_stats()
        else:
            messagebox.showerror("错误", "练习设置失败")
    
    def show_question(self):
        """显示当前题目"""
        if not self.practice_started:
            return
        
        question = self.bank.get_question_by_index(self.current_question_index)
        if not question:
            return
        
        # 清空选项
        self.clear_options()
        self.selected_options.clear()
        
        # 重置单选题变量
        self.single_choice_var = tk.StringVar(value="")
        
        # 更新题目文本
        self.question_text.config(state='normal')
        self.question_text.delete(1.0, tk.END)
        
        # 构建题目文本
        question_text = f"第 {self.current_question_index + 1} 题 / 共 {self.total_questions} 题\n"
        question_text += f"题型: {question.get('题型', '未知题型')} | "
        question_text += f"难度: {question.get('难易度', '未分类')} | "
        question_text += f"类别: {question.get('知识类别', '未分类')}\n"
        question_text += f"来源: {question.get('来源文件', '未知')}"
        
        # 如果是保命题
        if self.bank._is_important_question(question.get('是否保命题', '')):
            question_text += " | ⭐ 保命题"
        
        question_text += "\n" + "=" * 60 + "\n\n"
        
        # 如果是案例题
        if question.get('is_case_subquestion', False):
            question_text += f"【案例材料】\n"
            question_text += f"{question.get('案例材料', '')}\n"
            question_text += "-" * 40 + "\n"
            question_text += f"案例题第 {question.get('案例序号', 0)} 题 - 子题 {question.get('子题序号', 0)}\n\n"
        
        # 题干
        question_text += f"{question.get('题干', '')}\n\n"
        
        self.question_text.insert(1.0, question_text)
        self.question_text.config(state='disabled')
        
        # 显示选项
        options = question.get('选项', {})
        
        for key in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']:
            value = options.get(key, '')
            if pd.notna(value) and str(value).strip():
                self.add_option(key, str(value).strip(), question.get('题型') == '多选题' or '多选题' in question.get('题干', ''))
        
        # 恢复之前的选择（如果有）
        if str(self.current_question_index) in self.user_answers:
            user_answer = self.user_answers[str(self.current_question_index)]
            if question.get('题型') == '多选题':
                for option in user_answer:
                    if option in self.option_vars:
                        self.option_vars[option].set(True)
                        self.selected_options.add(option)
            else:
                # 单选题
                if user_answer in self.option_vars:
                    self.single_choice_var.set(user_answer)
        
        # 更新进度
        progress = ((self.current_question_index + 1) / self.total_questions) * 100
        self.progress_var.set(progress)
        self.progress_label.config(text=f"第 {self.current_question_index + 1} 题 / 共 {self.total_questions} 题")
        
        # 清空结果区域
        self.result_text.config(state='normal')
        self.result_text.delete(1.0, tk.END)
        self.result_text.config(state='disabled')
        
        # 启用提交按钮
        self.submit_button.config(state='normal')
    
    def clear_options(self):
        """清空选项"""
        for widget in self.options_frame.winfo_children():
            widget.destroy()
        self.option_vars.clear()
        self.option_buttons.clear()
        self.single_choice_var = tk.StringVar(value="")
    
    def add_option(self, key, text, is_multiple_choice=False):
        """添加选项"""
        if is_multiple_choice:
            # 多选题使用复选框
            var = tk.BooleanVar()
            btn = ttk.Checkbutton(self.options_frame, text=f"{key}. {text}", 
                                 variable=var, command=lambda k=key, v=var: self.on_checkbox_change(k, v))
            self.option_vars[key] = var
        else:
            # 单选题使用单选按钮，所有单选按钮共享同一个变量
            btn = ttk.Radiobutton(self.options_frame, text=f"{key}. {text}", 
                                 variable=self.single_choice_var, value=key)
            # 记录选项值，但不存储变量（因为共用同一个变量）
        
        btn.pack(anchor=tk.W, padx=5, pady=2, fill=tk.X)
        self.option_buttons.append(btn)
    
    def on_checkbox_change(self, key, var):
        """复选框变化处理"""
        if var.get():
            self.selected_options.add(key)
        else:
            self.selected_options.discard(key)
    
    def submit_answer(self):
        """提交答案"""
        if not self.practice_started:
            return
        
        question = self.bank.get_question_by_index(self.current_question_index)
        if not question:
            return
        
        # 获取用户答案
        user_answer = ""
        question_type = question.get('题型', '单选题')
        
        if question_type == '多选题' or '多选题' in question.get('题干', ''):
            user_answer = ','.join(sorted(self.selected_options))
        else:
            # 单选题 - 直接从单选按钮变量获取
            user_answer = self.single_choice_var.get()
        
        if not user_answer:
            messagebox.showwarning("警告", "请选择答案")
            return
        
        # 保存用户答案
        self.user_answers[str(self.current_question_index)] = user_answer
        
        # 检查答案
        is_correct = self.bank.check_answer(user_answer, question['答案'], question_type)
        
        # 更新统计
        if is_correct:
            self.correct_count += 1
        
        # 显示详细结果
        self.show_detailed_result(is_correct, user_answer, question)
        
        # 更新统计信息
        self.update_stats()
        
        # 禁用提交按钮
        self.submit_button.config(state='disabled')
    
    def show_detailed_result(self, is_correct, user_answer, question):
        """显示详细结果"""
        self.result_text.config(state='normal')
        self.result_text.delete(1.0, tk.END)
        
        # 显示答题结果
        result_header = "=" * 70 + "\n"
        if is_correct:
            result_header += "✅ 回答正确！\n"
        else:
            result_header += "❌ 回答错误\n"
        result_header += "=" * 70 + "\n\n"
        
        self.result_text.insert(1.0, result_header)
        self.result_text.tag_configure("correct", foreground="green", font=('Arial', 11, 'bold'))
        self.result_text.tag_configure("wrong", foreground="red", font=('Arial', 11, 'bold'))
        
        if is_correct:
            self.result_text.tag_add("correct", "2.0", "2.0 lineend")
        else:
            self.result_text.tag_add("wrong", "2.0", "2.0 lineend")
        
        # 显示答案对比
        answer_info = f"📊 答案对比：\n"
        answer_info += f"   您的答案：{user_answer}\n"
        answer_info += f"   正确答案：{question['答案']}\n\n"
        self.result_text.insert(tk.END, answer_info)
        
        # 显示详细解析（如果有）
        explanation = question.get('出自规范', '')
        if explanation and str(explanation).strip():
            explanation_text = f"📚 详细解析：\n"
            explanation_text += f"{'='*40}\n"
            explanation_text += f"{explanation}\n"
            explanation_text += f"{'='*40}\n\n"
            self.result_text.insert(tk.END, explanation_text)
        else:
            self.result_text.insert(tk.END, "📚 解析：暂无详细解析\n\n")
        
        # 显示统计信息
        answered = len([k for k in self.user_answers.keys() if int(k) <= self.current_question_index])
        wrong = answered - self.correct_count
        accuracy = (self.correct_count / answered * 100) if answered > 0 else 0
        
        stats_text = f"📈 当前统计：\n"
        stats_text += f"   正确率：{accuracy:.1f}% "
        stats_text += f"   已答题目：{answered}/{self.total_questions} "
        stats_text += f"   正确数量：{self.correct_count} "
        stats_text += f"   错误数量：{wrong} "
        
        if self.bank._is_important_question(question.get('是否保命题', '')):
            # 计算保命题统计
            important_total = 0
            important_correct = 0
            for i in range(self.current_question_index + 1):
                q = self.bank.get_question_by_index(i)
                if q and self.bank._is_important_question(q.get('是否保命题', '')):
                    important_total += 1
                    if str(i) in self.user_answers:
                        user_ans = self.user_answers[str(i)]
                        if self.bank.check_answer(user_ans, q['答案'], q['题型']):
                            important_correct += 1
            
            if important_total > 0:
                important_accuracy = (important_correct / important_total * 100) if important_total > 0 else 0
                stats_text += f"   ⭐ 保命题：{important_correct}/{important_total} ({important_accuracy:.1f}%)\n"
        
        stats_text += "=" * 70 + "\n"
        self.result_text.insert(tk.END, stats_text)
        
        self.result_text.config(state='disabled')
    
    def next_question(self):
        """下一题"""
        if not self.practice_started:
            return
        
        if self.current_question_index < self.total_questions - 1:
            self.current_question_index += 1
            self.show_question()
        else:
            messagebox.showinfo("提示", "已经是最后一题了！")
    
    def prev_question(self):
        """上一题"""
        if not self.practice_started:
            return
        
        if self.current_question_index > 0:
            self.current_question_index -= 1
            self.show_question()
    
    def update_stats(self):
        """更新统计信息"""
        answered = len([k for k in self.user_answers.keys() if int(k) <= self.current_question_index])
        wrong = answered - self.correct_count
        accuracy = (self.correct_count / answered * 100) if answered > 0 else 0
        
        stats_text = f"正确率: {accuracy:.1f}% | "
        stats_text += f"已答: {answered}/{self.total_questions} | "
        stats_text += f"正确: {self.correct_count} | "
        stats_text += f"错误: {wrong}"
        
        self.stats_label.config(text=stats_text)
    
    def reload_questions(self):
        """重新加载题库"""
        folder_path = filedialog.askdirectory(title="选择包含Excel文件的文件夹")
        if not folder_path:
            return
        
        self.status_bar.config(text="正在加载题库...")
        
        def load_in_thread():
            success = self.bank.load_excel_files(folder_path)
            if success:
                self.root.after(0, lambda: self.status_bar.config(text=f"题库加载成功，路径: {folder_path}"))
                self.root.after(0, lambda: messagebox.showinfo("成功", "题库重新加载成功！"))
            else:
                self.root.after(0, lambda: self.status_bar.config(text="题库加载失败"))
                self.root.after(0, lambda: messagebox.showerror("错误", "题库加载失败，请检查文件夹路径和文件格式"))
        
        thread = threading.Thread(target=load_in_thread)
        thread.daemon = True
        thread.start()
    
    def show_statistics(self):
        """显示统计信息"""
        stats = self.bank.get_statistics()
        
        stats_window = tk.Toplevel(self.root)
        stats_window.title("题库统计信息")
        stats_window.geometry("600x500")
        
        text_widget = scrolledtext.ScrolledText(stats_window, wrap=tk.WORD, font=('Arial', 10))
        text_widget.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        stats_text = "=" * 60 + "\n"
        stats_text += "题库统计信息\n"
        stats_text += "=" * 60 + "\n\n"
        
        stats_text += "📊 总体统计:\n"
        stats_text += f"普通题目: {stats['total_regular_questions']} 道\n"
        stats_text += f"案例题: {stats['total_cases']} 个\n"
        stats_text += f"案例题子题: {stats['total_case_subquestions']} 道\n"
        stats_text += f"总题目数: {stats['total_all_questions']} 道\n"
        stats_text += f"⭐ 保命题: {stats['important_questions']} 道\n\n"
        
        stats_text += "📝 按题型统计:\n"
        for qtype, count in sorted(stats['question_types'].items()):
            stats_text += f"  {qtype}: {count}题\n"
        
        stats_text += "\n🎯 按难度统计:\n"
        for diff, count in sorted(stats['difficulties'].items()):
            if diff and diff != '未分类':
                stats_text += f"  {diff}: {count}题\n"
        
        stats_text += "\n📚 按知识类别统计:\n"
        for cat, count in sorted(stats['knowledge_categories'].items()):
            if cat and cat != '未分类':
                stats_text += f"  {cat}: {count}题\n"
        
        stats_text += "\n📁 按来源文件统计:\n"
        for source, count in sorted(stats['source_files'].items()):
            if source:
                stats_text += f"  {source}: {count}题\n"
        
        stats_text += "=" * 60 + "\n"
        
        text_widget.insert(1.0, stats_text)
        text_widget.config(state='disabled')
        
        ttk.Button(stats_window, text="关闭", command=stats_window.destroy).pack(pady=10)


def main():
    """主函数"""
    root = tk.Tk()
    app = ExamPracticeGUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()