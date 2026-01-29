---
name: "markdown-to-docx"
description: "将Markdown文档转换成docx文档的技能，使用pandoc实现高质量转换"
---
# Markdown To Docx

## 功能介绍

此技能使用pandoc将Markdown文档转换成docx文档，支持以下特性：

- 支持标准Markdown语法
- 保留文档结构和格式
- 自动生成目录（如果Markdown中有标题）
- 在docx文档底部居中位置自动添加页码，页码样式：“第X页，总X页”
- 支持代码块、列表、表格等复杂元素
- 跨平台支持（Windows、macOS、Linux）

## 适用场景

- 需要将Markdown文档分享给使用Word的同事或客户
- 准备正式文档，需要docx格式以方便他人编辑
- 学术写作，需要将Markdown转换为Word格式提交
- 团队协作，部分成员偏好使用Word而非Markdown
- 生成需要打印或演示的正式文档

## 使用方法

### 前置条件

- 需要安装pandoc：https://pandoc.org/installing.html
- Python 3.6+

### 命令行使用

```bash
# 基本用法（默认输出同名docx文件）
python markdown_to_docx.py input.md

# 指定输出文件路径
python markdown_to_docx.py input.md -o output.docx
```

### 示例

#### 示例1：基本转换

```bash
# 将README.md转换为README.docx
python markdown_to_docx.py README.md
```

#### 示例2：指定输出路径

```bash
# 将文档转换到指定目录
python markdown_to_docx.py docs/guide.md -o output/guide.docx
```

#### 示例3：批量转换

```bash
# Windows PowerShell批量转换
Get-ChildItem *.md | ForEach-Object { python markdown_to_docx.py $_.FullName }

# Linux/macOS批量转换
for file in *.md; do python markdown_to_docx.py "$file"; done
```

## 最佳实践

1. **文件命名**：使用有意义的文件名，避免使用特殊字符
2. **Markdown规范**：使用标准Markdown语法，确保良好的文档结构
3. **标题层级**：合理使用标题层级（#、##、###），转换后会自动生成目录
4. **代码块**：使用 ``语言``标记代码块，转换后会保留代码格式
5. **表格**：使用Markdown表格语法，转换后会成为Word表格
6. **图片处理**：确保图片路径正确，转换后会嵌入到docx文件中
7. **预览检查**：转换后检查docx文件，确保格式符合预期
8. **备份原文件**：始终保留原始Markdown文件，作为文档的主版本
9. **字体样式设置**：对生成的docx文件进行全面的字体样式配置，确保符合专业文档格式要求。具体设置包括：字体选择为系统默认字体；字体粗细根据文本层级和重要性进行差异化设置；字号大小严格保持与原始Markdown文件中的字号一致，确保内容的视觉层级关系不变。所有字体样式设置需保证文档整体排版协调统一，提升可读性和专业外观。

## 常见问题

### 转换失败

- 检查pandoc是否正确安装：`pandoc --version`
- 检查输入文件路径是否正确
- 检查文件权限是否足够

### 格式问题

- 对于复杂格式，可能需要手动调整docx文件
- 某些Markdown扩展语法可能不被完全支持

### 图片不显示

- 确保图片路径是相对路径或绝对路径
- 确保图片文件存在
- 对于网络图片，可能需要先下载到本地

## 依赖项

- **pandoc**：核心转换工具，必须安装
- **Python 3.6+**：运行脚本
- **os, subprocess, tempfile**：Python标准库，无需额外安装
