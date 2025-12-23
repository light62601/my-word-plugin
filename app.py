import os
import re
import uuid
import json
import shutil
from datetime import datetime
from flask import Flask, request, jsonify, send_file
from flask_cors import CORS
from docxtpl import DocxTemplate
from docx import Document
import tempfile

# 初始化Flask应用
app = Flask(__name__)
CORS(app)  # 允许跨域请求

# ============ 配置部分 ============
# Vercel是无服务器环境，不能持久化存储文件
# 我们使用临时目录，但请注意文件在函数执行后可能会被清理
TEMP_DIR = tempfile.gettempdir()
UPLOAD_FOLDER = os.path.join(TEMP_DIR, 'word_plugin_templates')
OUTPUT_FOLDER = os.path.join(TEMP_DIR, 'word_plugin_generated')

# 确保临时目录存在
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# 允许的文件扩展名
ALLOWED_EXTENSIONS = {'docx'}

# ============ 工具函数 ============
def allowed_file(filename):
    """检查文件扩展名是否允许"""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def extract_placeholders_from_docx(docx_path):
    """从Word模板中提取所有{{占位符}}"""
    placeholders = set()
    
    try:
        # 方法1: 使用python-docx提取段落和表格中的文本
        doc = Document(docx_path)
        
        # 提取段落中的占位符
        for paragraph in doc.paragraphs:
            matches = re.findall(r'\{\{(\w+)\}\}', paragraph.text)
            placeholders.update(matches)
        
        # 提取表格中的占位符
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        matches = re.findall(r'\{\{(\w+)\}\}', paragraph.text)
                        placeholders.update(matches)
        
        return sorted(list(placeholders))
    except Exception as e:
        print(f"提取占位符时出错: {str(e)}")
        return []

def cleanup_old_files(max_age_hours=24):
    """清理旧文件，避免存储空间占用（适用于长期运行的服务器）"""
    try:
        current_time = datetime.now().timestamp()
        for folder in [UPLOAD_FOLDER, OUTPUT_FOLDER]:
            if os.path.exists(folder):
                for filename in os.listdir(folder):
                    filepath = os.path.join(folder, filename)
                    if os.path.isfile(filepath):
                        file_age = current_time - os.path.getmtime(filepath)
                        if file_age > max_age_hours * 3600:  # 转换为秒
                            os.remove(filepath)
                            print(f"已清理旧文件: {filename}")
    except Exception as e:
        print(f"清理文件时出错: {str(e)}")

# ============ API路由 ============
@app.route('/health', methods=['GET'])
def health_check():
    """健康检查端点 - 部署后首先访问这个地址测试"""
    return jsonify({
        'status': 'healthy',
        'service': 'Word Template Plugin Backend',
        'version': '1.0.0',
        'timestamp': datetime.now().isoformat(),
        'environment': 'Vercel Serverless'
    })

@app.route('/')
def home():
    """首页"""
    return jsonify({
        'message': 'Word模板填充插件后端服务',
        'endpoints': {
            'health': '/health (GET)',
            'analyze_template': '/analyze-template (POST)',
            'generate_document': '/generate-document (POST)'
        },
        'usage': '请通过Coze插件调用本服务'
    })

@app.route('/analyze-template', methods=['POST'])
def analyze_template():
    """分析模板文件，提取占位符"""
    print("收到模板分析请求")
    
    # 检查是否有文件上传
    if 'file' not in request.files:
        print("错误: 未上传文件")
        return jsonify({'error': '未上传文件', 'success': False}), 400
    
    file = request.files['file']
    
    # 检查文件名
    if file.filename == '':
        print("错误: 未选择文件")
        return jsonify({'error': '未选择文件', 'success': False}), 400
    
    # 检查文件类型
    if not allowed_file(file.filename):
        print(f"错误: 不支持的文件类型 {file.filename}")
        return jsonify({'error': '仅支持.docx格式', 'success': False}), 400
    
    # 保存临时文件
    file_id = str(uuid.uuid4())[:8]  # 使用短ID
    original_filename = file.filename
    safe_filename = f"{file_id}_{original_filename.replace(' ', '_')}"
    template_path = os.path.join(UPLOAD_FOLDER, safe_filename)
    
    try:
        print(f"保存文件到: {template_path}")
        file.save(template_path)
        
        # 提取占位符
        placeholders = extract_placeholders_from_docx(template_path)
        print(f"提取到占位符: {placeholders}")
        
        return jsonify({
            'success': True,
            'file_id': file_id,
            'filename': original_filename,
            'placeholders': placeholders,
            'count': len(placeholders),
            'message': f'发现 {len(placeholders)} 个占位符'
        })
        
    except Exception as e:
        print(f"分析模板时出错: {str(e)}")
        # 清理可能已保存的文件
        if os.path.exists(template_path):
            os.remove(template_path)
        return jsonify({'error': f'分析模板失败: {str(e)}', 'success': False}), 500

@app.route('/generate-document', methods=['POST'])
def generate_document():
    """生成填充后的文档"""
    print("收到文档生成请求")
    
    # 检查请求数据
    if not request.is_json:
        print("错误: 请求不是JSON格式")
        return jsonify({'error': '请求必须是JSON格式', 'success': False}), 400
    
    data = request.get_json()
    print(f"请求数据: {json.dumps(data, ensure_ascii=False)[:500]}...")
    
    # 检查必要字段
    required_fields = ['file_id', 'filename', 'data']
    for field in required_fields:
        if field not in data:
            print(f"错误: 缺少必要字段 {field}")
            return jsonify({'error': f'缺少必要字段: {field}', 'success': False}), 400
    
    file_id = data['file_id']
    original_filename = data['filename']
    placeholder_data = data['data']
    
    # 构建模板文件路径
    safe_filename = f"{file_id}_{original_filename.replace(' ', '_')}"
    template_path = os.path.join(UPLOAD_FOLDER, safe_filename)
    
    if not os.path.exists(template_path):
        print(f"错误: 模板文件不存在 {template_path}")
        # 尝试查找任何以该file_id开头的文件
        matching_files = [f for f in os.listdir(UPLOAD_FOLDER) if f.startswith(file_id)]
        if matching_files:
            template_path = os.path.join(UPLOAD_FOLDER, matching_files[0])
            print(f"找到替代文件: {template_path}")
        else:
            return jsonify({'error': '模板文件不存在或已过期', 'success': False}), 404
    
    try:
        # 加载模板
        print(f"加载模板: {template_path}")
        doc = DocxTemplate(template_path)
        
        # 准备上下文数据（确保所有值都是字符串）
        context = {}
        for key, value in placeholder_data.items():
            context[key] = str(value) if value is not None else ""
        
        print(f"填充数据: {context}")
        
        # 渲染模板
        doc.render(context)
        
        # 生成输出文件名
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_filename = f"generated_{timestamp}_{original_filename}"
        output_path = os.path.join(OUTPUT_FOLDER, output_filename)
        
        # 保存生成的文档
        doc.save(output_path)
        print(f"文档已保存到: {output_path}")
        
        # 清理旧文件（在Vercel环境下可能作用有限，但保留）
        cleanup_old_files(max_age_hours=1)  # Vercel中只保留1小时内的文件
        
        return jsonify({
            'success': True,
            'download_url': f'/download/{output_filename}',
            'filename': output_filename,
            'message': '文档生成成功',
            'generated_at': timestamp
        })
        
    except Exception as e:
        print(f"生成文档时出错: {str(e)}")
        return jsonify({'error': f'生成文档失败: {str(e)}', 'success': False}), 500

@app.route('/download/<filename>', methods=['GET'])
def download_file(filename):
    """下载生成的文件"""
    file_path = os.path.join(OUTPUT_FOLDER, filename)
    
    if not os.path.exists(file_path):
        # 尝试查找类似的文件
        matching_files = [f for f in os.listdir(OUTPUT_FOLDER) if filename in f]
        if matching_files:
            file_path = os.path.join(OUTPUT_FOLDER, matching_files[0])
            filename = matching_files[0]
        else:
            return jsonify({'error': '文件不存在或已过期', 'success': False}), 404
    
    try:
        print(f"下载文件: {filename}")
        return send_file(
            file_path,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )
    except Exception as e:
        print(f"下载文件时出错: {str(e)}")
        return jsonify({'error': f'下载失败: {str(e)}', 'success': False}), 500

# ============ Vercel适配部分 ============
# 这是使代码在Vercel上运行的关键部分
# 不要修改或删除以下代码

if __name__ == "__main__":
    # 本地运行时的启动方式
    print("本地启动Flask应用...")
    # 启动时清理旧文件
    cleanup_old_files(max_age_hours=1)
    
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
else:
    # Vercel服务器运行时需要的部分
    # 这行代码将Flask应用对象暴露给Vercel
    print("Vercel环境启动...")
    api = app  # Vercel会寻找名为'api'的对象