#!/usr/bin/env python
# -*- coding: utf-8 -*-

from flask import Flask, request, jsonify, send_file, send_from_directory
import pandas as pd
from docx import Document
import io
import os
import re
import zipfile
import uuid
import json

# 初始化 Flask 应用
app = Flask(__name__)

@app.route('/')
def serve_index():
    """提供 index.html 静态文件"""
    return send_from_directory('.', 'index.html')

@app.route('/api/process', methods=['POST'])
def process_files():
    """
    接收上传的模板和数据文件，解析后返回变量和数据列。
    """
    if 'template' not in request.files or 'data' not in request.files:
        return jsonify({"error": "模板文件或数据文件未上传"}), 400

    template_file = request.files['template']
    data_file = request.files['data']

    if template_file.filename == '' or data_file.filename == '':
        return jsonify({"error": "文件名不能为空"}), 400

    try:
        template_file.seek(0)
        template_doc = Document(io.BytesIO(template_file.read()))
        variables = set()
        
        # 统一从段落和表格中提取变量
        text_sources = [p.text for p in template_doc.paragraphs]
        for table in template_doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    text_sources.append(cell.text)
        
        for text in text_sources:
            found = re.findall(r"{{(.*?)}}", text)
            variables.update(found)
        
        data_file.seek(0)
        if data_file.filename.endswith('.xlsx'):
            df = pd.read_excel(io.BytesIO(data_file.read()), engine='openpyxl')
        elif data_file.filename.endswith('.csv'):
            df = pd.read_csv(io.BytesIO(data_file.read()))
        else:
            return jsonify({"error": "不支持的数据文件格式，请上传 .xlsx 或 .csv"}), 400
        
        return jsonify({
            "message": "文件解析成功",
            "template_variables": list(variables),
            "data_columns": list(df.columns),
            "data_row_count": len(df)
        })

    except Exception as e:
        print(f"处理文件时发生错误: {e}")
        return jsonify({"error": f"处理文件时发生内部错误: {e}"}), 500

def replace_placeholder_in_paragraph(paragraph, placeholder, value):
    """
    在段落中替换占位符，处理跨run的情况。
    """
    # 如果占位符不在段落文本中，直接返回
    if placeholder not in paragraph.text:
        return
    
    # 合并所有run的文本
    full_text = paragraph.text
    
    # 如果没有找到占位符，返回
    if placeholder not in full_text:
        return
    
    # 执行替换
    new_text = full_text.replace(placeholder, value)
    
    # 清空所有run的文本
    for run in paragraph.runs:
        run.text = ''
    
    # 将新文本放入第一个run（如果存在），否则创建新run
    if paragraph.runs:
        paragraph.runs[0].text = new_text
    else:
        paragraph.add_run(new_text)

@app.route('/api/preview', methods=['POST'])
def preview_file():
    """接收模板、数据和映射关系，用第一行数据生成预览。"""
    if not all(k in request.files for k in ['template', 'data']):
        return jsonify({"error": "预览需要模板和数据文件"}), 400
    if 'mappings' not in request.form:
        return jsonify({"error": "未提供变量映射关系"}), 400

    template_file = request.files['template']
    data_file = request.files['data']
    try:
        mappings = json.loads(request.form['mappings'])
    except json.JSONDecodeError:
        return jsonify({"error": "无效的映射关系格式"}), 400

    try:
        data_file.seek(0)
        if data_file.filename.endswith('.xlsx'):
            df = pd.read_excel(io.BytesIO(data_file.read()), engine='openpyxl')
        else:
            df = pd.read_csv(io.BytesIO(data_file.read()))
        
        if df.empty:
            return jsonify({"preview_text": "数据文件为空，无法预览。"})

        first_row = df.iloc[0]
        template_file.seek(0)
        doc = Document(io.BytesIO(template_file.read()))

        # 执行替换
        for var, col in mappings.items():
            placeholder = f'{{{{{var}}}}}'
            value = str(first_row.get(col, ''))
            
            # 在段落中替换
            for p in doc.paragraphs:
                replace_placeholder_in_paragraph(p, placeholder, value)
            
            # 在表格中替换
            for table in doc.tables:
                for r in table.rows:
                    for cell in r.cells:
                        for p in cell.paragraphs:
                            replace_placeholder_in_paragraph(p, placeholder, value)
        
        # 提取所有文本内容
        full_text = "\n".join([p.text for p in doc.paragraphs])
        return jsonify({"preview_text": full_text})

    except Exception as e:
        return jsonify({"error": f"生成预览时发生错误: {e}"}), 500

@app.route('/api/generate', methods=['POST'])
def generate_files():
    """
    接收模板、数据和映射关系，生成所有文档并打包成 ZIP 返回。
    """
    if not all(k in request.files for k in ['template', 'data']):
        return jsonify({"error": "模板或数据文件缺失"}), 400
    if 'mappings' not in request.form:
        return jsonify({"error": "未提供变量映射关系"}), 400

    template_file = request.files['template']
    data_file = request.files['data']
    try:
        mappings = json.loads(request.form['mappings'])
    except json.JSONDecodeError:
        return jsonify({"error": "无效的映射关系格式"}), 400

    try:
        data_file.seek(0)
        if data_file.filename.endswith('.xlsx'):
            df = pd.read_excel(io.BytesIO(data_file.read()), engine='openpyxl')
        else:
            df = pd.read_csv(io.BytesIO(data_file.read()))
        df.fillna('', inplace=True) # 将空值替换为空字符串

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_f:
            for index, row in df.iterrows():
                template_file.seek(0)
                doc = Document(io.BytesIO(template_file.read()))

                # 执行替换 (使用新的健壮方法)
                for var, col in mappings.items():
                    placeholder = f'{{{{{var}}}}}'
                    value = str(row.get(col, ''))

                    # 在段落中替换
                    for p in doc.paragraphs:
                        replace_placeholder_in_paragraph(p, placeholder, value)
                    
                    # 在表格中替换
                    for table in doc.tables:
                        for r in table.rows:
                            for cell in r.cells:
                                for p in cell.paragraphs:
                                    replace_placeholder_in_paragraph(p, placeholder, value)
                
                # 保存单份文档到内存
                doc_buffer = io.BytesIO()
                doc.save(doc_buffer)
                doc_buffer.seek(0)

                # 决定文件名
                try:
                    first_col_name = list(mappings.values())[0]
                    base_name = str(row.get(first_col_name, ''))
                    output_filename = f"{base_name or f'文档_{index + 1}'}.docx"
                except (IndexError, KeyError):
                    output_filename = f"文档_{index + 1}.docx"
                
                output_filename = re.sub(r'[\\/*?:\"<>|]', "_", output_filename)
                
                zip_f.writestr(output_filename, doc_buffer.read())

        zip_buffer.seek(0)
        
        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name='生成的法律文书.zip',
            mimetype='application/zip'
        )

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({"error": f"生成文件时发生内部错误: {str(e)}"}), 500


# 启动 Flask 应用
if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5000, debug=True)
