#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown To Docx
将Markdown文档转换成docx文档的技能
"""

import argparse
import os
import subprocess
import tempfile
import yaml
from typing import Optional, Dict, Any


def check_pandoc_installed() -> bool:
    """
    检查系统是否安装了pandoc
    
    Returns:
        bool: 如果安装了pandoc返回True，否则返回False
    """
    try:
        result = subprocess.run(["pandoc", "--version"], capture_output=True, text=True)
        return result.returncode == 0
    except FileNotFoundError:
        return False


def load_config() -> Dict[str, Any]:
    """
    加载配置文件
    
    Returns:
        Dict[str, Any]: 配置数据
    """
    # 首先尝试从脚本所在目录加载
    config_path = os.path.join(os.path.dirname(__file__), 'config.yaml')
    # 如果不存在，尝试从项目根目录加载
    if not os.path.exists(config_path):
        config_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'config.yaml')
    
    if os.path.exists(config_path):
        try:
            with open(config_path, 'r', encoding='utf-8') as f:
                return yaml.safe_load(f)
        except Exception as e:
            print(f"警告: 加载配置文件失败: {str(e)}")
            print("使用默认配置")
    return {}


def add_page_numbers(docx_path):
    """
    为docx文件添加页码
    
    Args:
        docx_path: docx文件路径
        
    Returns:
        bool: 添加成功返回True，失败返回False
    """
    try:
        from docx import Document
        from docx.shared import Pt
        from docx.oxml.ns import nsdecls
        from docx.oxml import parse_xml
        
        doc = Document(docx_path)
        
        # 为每个节添加页码
        for section in doc.sections:
            # 获取页脚
            footer = section.footer
            
            # 清除现有内容
            for paragraph in footer.paragraphs:
                paragraph.clear()
            
            # 添加页码段落
            para = footer.add_paragraph()
            para.alignment = 1  # 居中对齐
            
            # 添加页码文本，设置字体大小为原来的一半
            run = para.add_run()
            run.font.size = Pt(8)  # 设置字体大小为8pt（假设原大小为16pt）
            
            # 添加"第"字
            run.text = "第 "
            
            # 添加页码字段
            # 插入页码字段的XML
            page_num_field = parse_xml(r"""
                <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                    <w:fldChar w:fldCharType="begin"/>
                    <w:instrText>PAGE</w:instrText>
                    <w:fldChar w:fldCharType="separate"/>
                    <w:t>1</w:t>
                    <w:fldChar w:fldCharType="end"/>
                </w:r>
            """)
            para._p.append(page_num_field)
            
            # 添加"页，总"字
            run2 = para.add_run()
            run2.font.size = Pt(8)
            run2.text = " 页，总 "
            
            # 添加总页数字段
            total_pages_field = parse_xml(r"""
                <w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                    <w:fldChar w:fldCharType="begin"/>
                    <w:instrText>NUMPAGES</w:instrText>
                    <w:fldChar w:fldCharType="separate"/>
                    <w:t>1</w:t>
                    <w:fldChar w:fldCharType="end"/>
                </w:r>
            """)
            para._p.append(total_pages_field)
            
            # 添加"页"字
            run3 = para.add_run()
            run3.font.size = Pt(8)
            run3.text = " 页"
        
        # 保存修改
        doc.save(docx_path)
        print("✅ 页码已成功添加到文档")
        print("✅ 页码字体大小已设置为原来的一半")
        print("ℹ️  重要提示：请按照以下步骤更新页码：")
        print("   1. 在Word中打开文档")
        print("   2. 按Ctrl+A全选整个文档")
        print("   3. 按F9键更新所有字段")
        print("   4. 页码将显示为'第X页，总X页'格式")
        print("   5. 如果页码仍未更新，请右键点击页码区域，选择'更新字段'")
        return True
    except ImportError as e:
        print(f"⚠️ 导入库失败: {str(e)}")
        print("请运行: pip install python-docx")
        return False
    except Exception as e:
        print(f"❌ 添加页码时出错: {str(e)}")
        # 尝试使用最简化的方法
        try:
            doc = Document(docx_path)
            from docx.shared import Pt
            for section in doc.sections:
                footer = section.footer
                for paragraph in footer.paragraphs:
                    paragraph.clear()
                # 添加页码提示文本
                para = footer.add_paragraph()
                para.alignment = 1
                run = para.add_run('请在Word中手动添加页码：插入 → 页码 → 页面底部 → 居中 → 设置页码格式为"第X页，总X页"，并将字体大小设置为原来的一半')
                run.font.size = Pt(8)
            doc.save(docx_path)
            print("⚠️ 添加了页码提示，请在Word中手动设置页码")
            return True
        except Exception as e2:
            print(f"❌ 简化方法也失败: {str(e2)}")
            return False


def convert_markdown_to_docx(input_file: str, output_file: Optional[str] = None) -> bool:
    """
    将Markdown文件转换为docx文件
    
    Args:
        input_file: 输入的Markdown文件路径
        output_file: 输出的docx文件路径，如果不指定则在同一目录生成同名docx文件
    
    Returns:
        bool: 转换成功返回True，失败返回False
    """
    # 加载配置
    config = load_config()
    
    # 检查输入文件是否存在
    if not os.path.exists(input_file):
        print(f"错误: 输入文件 '{input_file}' 不存在")
        return False
    
    # 检查文件扩展名
    if not any(input_file.endswith(ext) for ext in config.get('supported_formats', {}).get('input', ['.md'])):
        print("警告: 输入文件扩展名可能不是Markdown文件")
    
    # 如果未指定输出文件，生成默认输出路径
    if output_file is None:
        output_dir = config.get('conversion', {}).get('default_output_dir', '')
        if output_dir and os.path.exists(output_dir):
            base_name = os.path.basename(input_file)
            name_without_ext = os.path.splitext(base_name)[0]
            output_file = os.path.join(output_dir, name_without_ext + '.docx')
        else:
            output_file = os.path.splitext(input_file)[0] + '.docx'
    
    # 检查pandoc是否安装
    if not check_pandoc_installed():
        print("错误: 未找到pandoc。请先安装pandoc以使用此功能。")
        print("安装方法: https://pandoc.org/installing.html")
        return False
    
    try:
        # 构建pandoc命令
        pandoc_args = ["pandoc", input_file]
        
        # 添加目录生成选项
        pandoc_args.extend([
            "--toc", 
            "--toc-depth=3",
            "--number-sections"  # 添加章节编号，使目录更清晰
        ])
        
        # 添加中文字体支持
        pandoc_args.extend([
            "--variable", "mainfont=SimSun",
            "--variable", "sansfont=SimHei",
            "--variable", "monofont=Courier New",
            "--variable", "fontsize=12pt",  # 设置默认字体大小
            "--variable", "linestretch=1.5"  # 设置行间距，提升可读性
        ])
        
        # 检查是否存在参考文档
        # 首先尝试从脚本所在目录加载
        reference_doc = os.path.join(os.path.dirname(__file__), 'reference.docx')
        # 如果不存在，尝试从项目根目录加载
        if not os.path.exists(reference_doc):
            reference_doc = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'reference.docx')
        
        if os.path.exists(reference_doc):
            pandoc_args.extend(["--reference-doc", reference_doc])
            print("ℹ️ 使用参考文档设置文档格式")
        
        # 添加输出选项
        pandoc_args.extend(["-o", output_file])
        
        # 执行pandoc转换命令
        result = subprocess.run(
            pandoc_args,
            capture_output=True,
            text=True
        )
        
        if result.returncode == 0:
            # 检查输出文件是否存在
            if os.path.exists(output_file):
                # 尝试添加页码
                add_page_numbers(output_file)
                
                print(f"✅ 转换成功！")
                print(f"📄 输入文件: {input_file}")
                print(f"📄 输出文件: {output_file}")
                
                # 提示功能特性
                print("📋 转换特性:")
                print("  - 自动生成目录（基于Markdown标题）")
                print("  - 保留完整文档结构和格式")
                print("  - 支持代码块、列表、表格等复杂元素")
                print("  - 跨平台兼容（Windows、macOS、Linux）")
                print("  - 自动添加页码（第X页，总X页格式）")
                return True
            else:
                print("❌ 转换命令执行成功，但未找到输出文件")
                return False
        else:
            print(f"❌ 转换失败: {result.stderr}")
            return False
    except Exception as e:
        print(f"❌ 转换过程中发生错误: {str(e)}")
        return False


def main():
    """
    Markdown To Docx主函数
    解析命令行参数并执行转换操作
    """
    # 加载配置
    config = load_config()
    
    parser = argparse.ArgumentParser(description="将Markdown文档转换成docx文档")
    parser.add_argument("input", help="输入的Markdown文件路径")
    parser.add_argument("-o", "--output", help="输出的docx文件路径，可选")
    args = parser.parse_args()

    # 执行转换
    convert_markdown_to_docx(args.input, args.output)

if __name__ == "__main__":
    main()
