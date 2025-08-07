#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word文档标题层级转Excel表格工具
使用python-docx和openpyxl处理Word和Excel文件
按照分组逻辑：将相关标题和内容放入同一单元格
"""

import os
import sys
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import re


class WordToExcelConverter:
    def __init__(self):
        self.wb = Workbook()
        self.ws = self.wb.active
        self.ws.title = "内容"
        self.current_row = 1
        
        # 设置样式
        self.header_font = Font(bold=True, size=11)
        self.content_font = Font(size=10)
        self.header_fill = PatternFill(start_color="E0E0E0", end_color="E0E0E0", fill_type="solid")
        self.border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        # 存储所有标题和内容
        self.all_items = []
        self.cell_groups = []
        
    def get_heading_level(self, paragraph):
        """获取段落的标题级别"""
        # 检查Word标准标题样式
        if paragraph.style.name.startswith('Heading'):
            # 提取数字，如Heading 1 -> 1
            match = re.search(r'Heading (\d+)', paragraph.style.name)
            if match:
                return int(match.group(1))
        
        # 检查普通段落形式的编号标题
        text = paragraph.text.strip()
        if text:
            # 匹配多级编号格式：数字.数字.数字...（至少两级）
            number_match = re.match(r'^(\d+\.\d+(?:\.\d+)*)\s*', text)
            if number_match:
                # 根据编号层级确定级别
                return len(number_match.group(1).split('.'))
            
            # 匹配一级编号格式：数字.（但排除正文中的列表项）
            if re.match(r'^\d+\.\s+[^\d]', text):
                title_part = re.sub(r'^\d+\.\s+', '', text)
                if len(title_part) > 5:  # 标题内容至少5个字符
                    return 1  # 一级标题
        
        return 0
    
    def is_heading(self, paragraph):
        """判断是否为标题段落"""
        # 检查Word标准标题样式
        if paragraph.style.name.startswith('Heading'):
            return True
        
        # 检查普通段落形式的编号标题
        text = paragraph.text.strip()
        if text:
            # 匹配多级编号格式：数字.数字.数字...（至少两级）
            if re.match(r'^\d+\.\d+(?:\.\d+)*\s*', text):
                return True
            
            # 匹配一级编号格式：数字.（但排除正文中的列表项）
            # 检查是否以数字.开头，且后面有足够的文本内容
            if re.match(r'^\d+\.\s+', text):
                # 进一步检查：如果是一级编号，确保不是正文中的列表项
                # 正文中的列表项通常比较短，而标题通常较长
                title_part = re.sub(r'^\d+\.\s+', '', text)
                if len(title_part) > 3:  # 降低长度要求，标题内容至少3个字符
                    return True
        
        return False
    
    def clean_text(self, text):
        """清理文本内容"""
        if text is None:
            return ""
        return text.strip()
    
    def extract_title_number(self, text):
        """从标题文本中提取编号"""
        # 匹配多级编号标题（如：3.1.1.1.1 数据源识别）
        match = re.match(r'^(\d+\.\d+(?:\.\d+)*)\s*', text)
        if match:
            return match.group(1)
        
        # 匹配一级编号标题（如：2. 总体设计）
        # 但排除正文中的列表项
        if re.match(r'^\d+\.\s+', text):
            title_part = re.sub(r'^\d+\.\s+', '', text)
            if len(title_part) > 3:  # 降低长度要求，标题内容至少3个字符
                list_match = re.match(r'^(\d+)\.\s*', text)
                if list_match:
                    return list_match.group(1)
        
        return ""
    
    def extract_title_text(self, text):
        """从标题文本中提取标题内容（去除编号）"""
        # 匹配多级编号标题（如：3.1.1.1.1 数据源识别）
        match = re.match(r'^\d+\.\d+(?:\.\d+)*\s*(.+)', text)
        if match:
            return match.group(1).strip()
        
        # 匹配一级编号标题（如：2. 总体设计）
        if re.match(r'^\d+\.\s+', text):
            title_part = re.sub(r'^\d+\.\s+', '', text)
            if len(title_part) > 3:  # 降低长度要求，标题内容至少3个字符
                list_match = re.match(r'^\d+\.\s*(.+)', text)
                if list_match:
                    return list_match.group(1).strip()
        
        return text
    
    def get_title_level(self, title_number):
        """根据标题编号获取层级"""
        if not title_number:
            return 0
        return len(title_number.split('.'))
    
    def get_parent_number(self, title_number):
        """获取父级编号"""
        if not title_number or '.' not in title_number:
            return ""
        parts = title_number.split('.')
        return '.'.join(parts[:-1])
    
    def group_titles(self):
        """按照层级分支分组标题"""
        groups = []
        
        # 首先找出所有最低层级的标题（叶子节点）
        leaf_nodes = set()
        for item in self.all_items:
            title_number = item['number']
            if title_number:
                # 检查是否有其他标题以当前标题为前缀（即是否有子标题）
                has_children = False
                for other_item in self.all_items:
                    other_number = other_item['number']
                    if other_number and other_number != title_number and other_number.startswith(title_number + '.'):
                        has_children = True
                        break
                
                if not has_children:
                    leaf_nodes.add(title_number)
        
        print(f"叶子节点: {leaf_nodes}")
        
        # 为每个叶子节点创建分组
        processed_numbers = set()
        parent_titles_used = set()  # 跟踪已使用的父级标题
        
        for leaf_title in sorted(leaf_nodes):
            if leaf_title in processed_numbers:
                continue
            
            # 收集该叶子节点及其所有父级标题
            path_titles = []
            current_title = leaf_title
            
            # 向上查找所有父级标题，构建完整路径
            while current_title:
                # 找到当前标题对应的item
                for item in self.all_items:
                    if item['number'] == current_title:
                        # 检查是否是父级标题且已经使用过
                        if current_title in parent_titles_used and current_title != leaf_title:
                            # 跳过已使用的父级标题
                            break
                        else:
                            path_titles.append(item)
                            processed_numbers.add(current_title)
                            # 标记父级标题为已使用
                            if current_title != leaf_title:
                                parent_titles_used.add(current_title)
                        break
                
                # 获取父级标题
                if '.' in current_title:
                    current_title = '.'.join(current_title.split('.')[:-1])
                else:
                    current_title = None
            
            # 按照层级顺序排序（从根到叶子）
            path_titles.sort(key=lambda x: (len(x['number'].split('.')), x['number']))
            
            if path_titles:
                groups.append(path_titles)
        
        # 处理没有编号的标题（但不包括文档名称）
        for item in self.all_items:
            if not item['number'] and item['title']:
                # 只处理有标题但没有编号的项目，跳过可能是文档名称的项目
                groups.append([item])
        
        return groups
    
    def format_cell_content(self, group):
        """格式化单元格内容"""
        content_lines = []
        
        # 按照层级顺序排序（从根到叶子）
        sorted_group = sorted(group, key=lambda x: (len(x['number'].split('.')), x['number']))
        
        for item in sorted_group:
            # 添加标题（带缩进）
            indent = "  " * (item['level'] - 1)
            
            # 如果有编号，显示编号标题；否则显示普通标题
            if item['number']:
                title_line = f"{indent}{item['number']} {item['title']}"
            else:
                title_line = f"{indent}{item['title']}"
            
            content_lines.append(title_line)
            
            # 添加内容（如果有）
            if item['content']:
                content_indent = "  " * item['level']
                content_lines.append(f"{content_indent}{item['content']}")
        
        return "\n".join(content_lines)
    
    def process_document(self, doc_path):
        """处理Word文档"""
        try:
            doc = Document(doc_path)
            
            # 设置表头
            self.ws.cell(row=1, column=1, value="文档结构")
            
            # 设置表头样式
            header_cell = self.ws.cell(row=1, column=1)
            header_cell.font = Font(bold=True, size=12)
            header_cell.fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            header_cell.border = self.border
            
            self.current_row = 2
            
            current_content = []
            current_level = 0
            current_title = ""
            
            # 收集所有标题和内容
            for paragraph in doc.paragraphs:
                text = self.clean_text(paragraph.text)
                if not text:
                    continue
                
                if self.is_heading(paragraph):
                    # 如果有之前的内容，先保存
                    if current_title:
                        title_number = self.extract_title_number(current_title)
                        title_text = self.extract_title_text(current_title)
                        self.all_items.append({
                            'number': title_number,
                            'title': title_text,
                            'content': "\n".join(current_content) if current_content else "",
                            'level': current_level
                        })
                    
                    # 开始新的标题
                    current_level = self.get_heading_level(paragraph)
                    current_title = text
                    current_content = []
                else:
                    # 普通段落，添加到当前内容
                    current_content.append(text)
            
            # 处理最后一个标题的内容
            if current_title:
                title_number = self.extract_title_number(current_title)
                title_text = self.extract_title_text(current_title)
                self.all_items.append({
                    'number': title_number,
                    'title': title_text,
                    'content': "\n".join(current_content) if current_content else "",
                    'level': current_level
                })
            
            # 按逻辑分组
            groups = self.group_titles()
            
            # 将分组内容添加到Excel
            for group in groups:
                cell_content = self.format_cell_content(group)
                cell = self.ws.cell(row=self.current_row, column=1, value=cell_content)
                
                # 设置样式
                cell.font = self.content_font
                cell.border = self.border
                cell.alignment = Alignment(wrap_text=True, vertical='top', horizontal='left')
                
                self.current_row += 1
            
            # 调整列宽
            self.ws.column_dimensions['A'].width = 100
            
            return True
            
        except Exception as e:
            print(f"处理文档时出错: {e}")
            return False
    
    def save_excel(self, output_path):
        """保存Excel文件"""
        try:
            self.wb.save(output_path)
            print(f"Excel文件已保存到: {output_path}")
            return True
        except Exception as e:
            print(f"保存Excel文件时出错: {e}")
            return False


def main():
    """主函数"""
    print("Word文档标题层级转Excel表格工具")
    print("=" * 50)
    
    # 获取输入文件路径
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    else:
        input_file = input("请输入Word文档路径: ").strip()
    
    # 检查文件是否存在
    if not os.path.exists(input_file):
        print(f"错误: 文件 '{input_file}' 不存在")
        return
    
    # 检查文件扩展名
    if not input_file.lower().endswith(('.docx', '.doc')):
        print("错误: 请提供Word文档文件 (.docx 或 .doc)")
        return
    
    # 生成输出文件路径
    output_file = os.path.splitext(input_file)[0] + "_结构表.xlsx"
    
    # 创建转换器并处理文档
    converter = WordToExcelConverter()
    
    print(f"正在处理文档: {input_file}")
    if converter.process_document(input_file):
        # 如果输出文件已存在，先删除
        if os.path.exists(output_file):
            try:
                os.remove(output_file)
                print(f"已删除旧文件: {output_file}")
            except Exception as e:
                print(f"删除旧文件时出错: {e}")
                return
        
        # 保存新文件
        if converter.save_excel(output_file):
            print(f"转换完成! 新文件已保存: {output_file}")
        else:
            print("保存Excel文件失败")
    else:
        print("处理Word文档失败")


if __name__ == "__main__":
    main() 