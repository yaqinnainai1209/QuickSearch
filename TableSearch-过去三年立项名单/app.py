#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF/Excel 表格关键词检索工具 - Flask后端
"""

import os
import json
import uuid
import datetime
from flask import Flask, render_template, request, jsonify, send_file
from werkzeug.utils import secure_filename
import pandas as pd
import pdfplumber

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max file size
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['CACHE_FOLDER'] = 'cache'
app.config['EXPORT_FOLDER'] = 'exports'

# 确保目录存在
for folder in [app.config['UPLOAD_FOLDER'], app.config['CACHE_FOLDER'], app.config['EXPORT_FOLDER']]:
    os.makedirs(folder, exist_ok=True)

# 允许的文件扩展名
ALLOWED_EXTENSIONS = {'pdf', 'xlsx', 'xls'}

# 字段标准化映射
FIELD_MAPPING = {
    '序号': '序号',
    '编号': '序号',
    '课题名称': '课题名称',
    '项目名称': '课题名称',
    '名称': '课题名称',
    '姓名': '姓名',
    '申请人': '姓名',
    '作者': '姓名',
    '工作单位': '工作单位',
    '单位': '工作单位',
    '学校名称': '工作单位',
    '项目类别': '项目类别',
    '类别': '项目类别',
    '所在学科': '所在学科',
    '学科': '所在学科',
    '学科门类': '所在学科',
}

# 标准化列名
STANDARD_COLUMNS = ['序号', '课题名称', '姓名', '工作单位', '项目类别', '所在学科', '文件来源']


def allowed_file(filename):
    """检查文件扩展名是否允许"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def normalize_columns(columns):
    """标准化列名"""
    normalized = []
    for col in columns:
        col_str = str(col).strip()
        normalized_col = FIELD_MAPPING.get(col_str, col_str)
        normalized.append(normalized_col)
    return normalized


def process_pdf(filepath, filename):
    """处理PDF文件，提取表格数据"""
    cache_file = os.path.join(app.config['CACHE_FOLDER'], f"{filename}.json")

    # 如果已有缓存，直接返回
    if os.path.exists(cache_file):
        with open(cache_file, 'r', encoding='utf-8') as f:
            return json.load(f)

    data = []

    try:
        with pdfplumber.open(filepath) as pdf:
            for page_num, page in enumerate(pdf.pages, 1):
                tables = page.extract_tables()

                for table in tables:
                    if not table:
                        continue

                    # 尝试检测表头行
                    header_row = None
                    data_start = 0

                    for i, row in enumerate(table):
                        row_str = ' '.join([str(cell) if cell else '' for cell in row])
                        # 检查是否包含常见列名关键词
                        if any(keyword in row_str for keyword in ['序号', '课题', '姓名', '单位', '项目', '学科']):
                            header_row = row
                            data_start = i + 1
                            break

                    if header_row:
                        headers = normalize_columns(header_row)
                        # 标准化已有列名
                        header_mapping = {}
                        for orig, norm in zip(header_row, headers):
                            header_mapping[str(orig).strip()] = norm
                    else:
                        headers = STANDARD_COLUMNS
                        header_mapping = {col: col for col in STANDARD_COLUMNS}

                    # 处理数据行
                    for row in table[data_start:]:
                        if not row or not any(row):
                            continue

                        row_data = {}
                        for i, cell in enumerate(row):
                            if i < len(headers):
                                col_name = headers[i]
                            else:
                                col_name = f"列{i+1}"

                            row_data[col_name] = str(cell) if cell else ''

                        # 映射到标准列名
                        normalized_row = {}
                        for key, value in row_data.items():
                            std_key = header_mapping.get(key, key)
                            if std_key in STANDARD_COLUMNS:
                                normalized_row[std_key] = value

                        # 添加文件来源
                        normalized_row['文件来源'] = filename

                        # 确保所有标准列都存在
                        for col in STANDARD_COLUMNS:
                            if col not in normalized_row:
                                normalized_row[col] = ''

                        if any(normalized_row.values()):
                            data.append(normalized_row)

    except Exception as e:
        print(f"PDF处理错误: {e}")
        return {'error': f'PDF提取困难: {str(e)}', 'data': []}

    # 保存缓存
    result = {'filename': filename, 'data': data}
    with open(cache_file, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    return result


def process_excel(filepath, filename):
    """处理Excel文件"""
    cache_file = os.path.join(app.config['CACHE_FOLDER'], f"{filename}.json")

    # 如果已有缓存，直接返回
    if os.path.exists(cache_file):
        with open(cache_file, 'r', encoding='utf-8') as f:
            return json.load(f)

    try:
        # 读取Excel
        df = pd.read_excel(filepath, header=None)

        # 查找表头行 - 需要同时包含多个关键词才认为是表头
        header_row = None
        data_start = 0

        for i in range(min(15, len(df))):
            row = df.iloc[i].tolist()
            row_str = ' '.join([str(cell) if pd.notna(cell) else '' for cell in row])

            # 表头行应该包含至少2个明确的列名关键词
            header_keywords = ['序号', '姓名', '课题', '项目名称', '工作单位', '学校名称', '学科门类', '项目类别', '申请人']
            matches = sum(1 for keyword in header_keywords if keyword in row_str)

            # 检查第一列是否是序号数字
            first_col = str(row[0]).strip() if pd.notna(row[0]) else ''

            if matches >= 2 or first_col == '序号':
                header_row = row
                data_start = i + 1
                break

        if header_row:
            # 标准化列名
            headers = normalize_columns(header_row)
            header_mapping = {}
            for orig, norm in zip(header_row, headers):
                header_mapping[str(orig).strip() if pd.notna(orig) else ''] = norm
        else:
            headers = STANDARD_COLUMNS[:len(df.columns)]
            header_mapping = {col: col for col in headers}

        # 处理数据行
        data = []
        for idx in range(data_start, len(df)):
            row = df.iloc[idx]
            row_data = {}

            for i, cell in enumerate(row):
                if i < len(headers):
                    col_name = headers[i]
                else:
                    col_name = f"列{i+1}"

                cell_value = cell if pd.notna(cell) else ''
                row_data[col_name] = str(cell_value) if cell_value else ''

            # 映射到标准列名
            normalized_row = {}
            original_cols = df.columns.tolist() if header_row else []

            for key, value in row_data.items():
                std_key = header_mapping.get(key, key)
                if std_key in STANDARD_COLUMNS:
                    normalized_row[std_key] = value

            # 添加文件来源
            normalized_row['文件来源'] = filename

            # 确保所有标准列都存在
            for col in STANDARD_COLUMNS:
                if col not in normalized_row:
                    normalized_row[col] = ''

            if any(normalized_row.values()):
                data.append(normalized_row)

        # 保存缓存
        result = {'filename': filename, 'data': data}
        with open(cache_file, 'w', encoding='utf-8') as f:
            json.dump(result, f, ensure_ascii=False, indent=2)

        return result

    except Exception as e:
        print(f"Excel处理错误: {e}")
        return {'error': str(e), 'data': []}


def get_all_cached_data():
    """获取所有缓存的数据"""
    all_data = []

    for filename in os.listdir(app.config['CACHE_FOLDER']):
        if filename.endswith('.json'):
            filepath = os.path.join(app.config['CACHE_FOLDER'], filename)
            try:
                with open(filepath, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    if 'data' in data:
                        all_data.extend(data['data'])
            except Exception as e:
                print(f"读取缓存错误 {filename}: {e}")

    return all_data


@app.route('/')
def index():
    """主页"""
    return render_template('index.html')


@app.route('/api/upload', methods=['POST'])
def upload_file():
    """文件上传接口"""
    if 'files[]' not in request.files:
        return jsonify({'success': False, 'message': '没有选择文件'})

    files = request.files.getlist('files[]')

    if len(files) > 20:
        return jsonify({'success': False, 'message': '最多只能上传20个文件'})

    processed_files = []
    errors = []

    for file in files:
        if file.filename == '':
            continue

        if not allowed_file(file.filename):
            errors.append(f'{file.filename}: 不支持的格式')
            continue

        # 保存文件
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        # 处理文件
        ext = filename.rsplit('.', 1)[1].lower()

        try:
            if ext == 'pdf':
                result = process_pdf(filepath, filename)
            else:
                result = process_excel(filepath, filename)

            if 'error' in result:
                errors.append(f'{filename}: {result["error"]}')
            else:
                processed_files.append({
                    'name': filename,
                    'rows': len(result.get('data', []))
                })

        except Exception as e:
            errors.append(f'{filename}: 处理失败 - {str(e)}')

    return jsonify({
        'success': True,
        'processed': processed_files,
        'errors': errors,
        'total_files': len(processed_files)
    })


@app.route('/api/search', methods=['POST'])
def search():
    """关键词检索接口"""
    data = request.get_json()
    keyword = data.get('keyword', '').strip()

    if not keyword:
        return jsonify({'success': False, 'message': '请输入关键词'})

    # 获取所有缓存数据
    all_data = get_all_cached_data()

    if not all_data:
        return jsonify({'success': False, 'message': '请先上传文件', 'results': []})

    # 模糊匹配
    results = []
    keyword_lower = keyword.lower()

    for row in all_data:
        match = False
        for value in row.values():
            if value and keyword_lower in str(value).lower():
                match = True
                break

        if match:
            results.append(row)

    return jsonify({
        'success': True,
        'keyword': keyword,
        'count': len(results),
        'results': results
    })


@app.route('/api/export', methods=['POST'])
def export():
    """导出接口"""
    data = request.get_json()
    results = data.get('results', [])

    if not results:
        return jsonify({'success': False, 'message': '没有可导出的数据'})

    # 创建DataFrame
    df = pd.DataFrame(results)

    # 确保列顺序
    for col in STANDARD_COLUMNS:
        if col not in df.columns:
            df[col] = ''

    df = df[STANDARD_COLUMNS]

    # 生成文件名
    timestamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'搜索结果_{timestamp}.xlsx'
    filepath = os.path.join(app.config['EXPORT_FOLDER'], filename)

    # 保存Excel
    df.to_excel(filepath, index=False, engine='openpyxl')

    return jsonify({
        'success': True,
        'filename': filename,
        'url': f'/download/{filename}'
    })


@app.route('/download/<filename>')
def download_file(filename):
    """文件下载"""
    filepath = os.path.join(app.config['EXPORT_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(filepath, as_attachment=True)
    return jsonify({'success': False, 'message': '文件不存在'})


@app.route('/api/cache', methods=['GET'])
def list_cache():
    """列出缓存的文件"""
    files = []
    for filename in os.listdir(app.config['CACHE_FOLDER']):
        if filename.endswith('.json'):
            filepath = os.path.join(app.config['CACHE_FOLDER'], filename)
            with open(filepath, 'r', encoding='utf-8') as f:
                data = json.load(f)
                files.append({
                    'name': data.get('filename', filename),
                    'rows': len(data.get('data', []))
                })

    return jsonify({'success': True, 'files': files})


@app.route('/api/clear', methods=['POST'])
def clear_cache():
    """清空缓存"""
    try:
        # 清空缓存目录
        for filename in os.listdir(app.config['CACHE_FOLDER']):
            if filename.endswith('.json'):
                os.remove(os.path.join(app.config['CACHE_FOLDER'], filename))

        # 清空上传目录
        for filename in os.listdir(app.config['UPLOAD_FOLDER']):
            os.remove(os.path.join(app.config['UPLOAD_FOLDER'], filename))

        return jsonify({'success': True, 'message': '缓存已清空'})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})


if __name__ == '__main__':
    print("=" * 50)
    print("PDF/Excel 表格关键词检索工具")
    print("=" * 50)
    print("访问地址: http://localhost:5001")
    print("=" * 50)
    app.run(debug=True, host='0.0.0.0', port=5001)
