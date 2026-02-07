from flask import Flask, render_template, request, redirect, url_for, flash, session
import os
from werkzeug.utils import secure_filename
from datetime import datetime
import uuid
from PIL import Image
from io import BytesIO
from openpyxl import load_workbook, Workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.utils import get_column_letter

app = Flask(__name__)
app.secret_key = 'your-secret-key-here'  # 用于flash消息

# 配置
UPLOAD_FOLDER = 'uploads'
EXCEL_FILE = 'evaluation_results.xlsx'
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'}

# 评估维度配置
EVALUATION_DIMENSIONS = [
    '整体',
    '面部',
    '衣服',
    '光线',
    '噪点'
]

# 确保上传文件夹存在
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# 固定图片尺寸（像素）
FIXED_IMAGE_SIZE = (250, 250)

def resize_image(image_path, fixed_size=FIXED_IMAGE_SIZE):
    """缩小图片到固定尺寸"""
    try:
        img = Image.open(image_path)
        # 使用thumbnail保持宽高比，然后resize到固定尺寸
        img.thumbnail(fixed_size, Image.Resampling.LANCZOS)
        # 创建新图片，居中放置缩略图
        new_img = Image.new('RGB', fixed_size, (255, 255, 255))
        # 计算居中位置
        x_offset = (fixed_size[0] - img.size[0]) // 2
        y_offset = (fixed_size[1] - img.size[1]) // 2
        new_img.paste(img, (x_offset, y_offset))
        return new_img
    except Exception as e:
        print(f"图片处理错误: {e}")
        return None

def _excel_columns():
    """返回表头列名列表（与 Excel 列顺序一致）"""
    cols = ['图片']
    for d in EVALUATION_DIMENSIONS:
        cols.append(f'{d}_得分')
        cols.append(f'{d}_评价')
    cols.append('评估时间')
    return cols

def init_excel_file():
    """初始化Excel文件，如果不存在则创建（仅表头）"""
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        for col_idx, name in enumerate(_excel_columns(), start=1):
            ws.cell(row=1, column=col_idx, value=name)
        ws.column_dimensions['A'].width = 38
        wb.save(EXCEL_FILE)
        wb.close()

def save_evaluation(image_path, evaluations):
    """保存评估结果到Excel文件，用 openpyxl 追加行并插入图片，不覆盖已有内容"""
    init_excel_file()
    
    cols = _excel_columns()
    # 构建当前行数据（顺序与 cols 一致）
    row_values = ['']  # A列图片占位
    for d in EVALUATION_DIMENSIONS:
        row_values.append(evaluations.get(d, {}).get('score', ''))
        row_values.append(evaluations.get(d, {}).get('comment', ''))
    row_values.append(datetime.now().strftime('%Y-%m-%d %H:%M:%S'))
    
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    next_row = ws.max_row + 1
    
    # 写入本行各单元格（不含图片，图片用 add_image 写入）
    for col_idx, value in enumerate(row_values, start=1):
        ws.cell(row=next_row, column=col_idx, value=value)
    
    ws.column_dimensions['A'].width = 38
    ws.row_dimensions[next_row].height = 190
    
    # 写入缩略图到 A 列该行（临时文件需在 wb.save 之后再删，否则 openpyxl 保存时会找不到文件）
    temp_img_path = None
    resized_img = resize_image(image_path)
    if resized_img:
        try:
            temp_img_path = f'temp_{uuid.uuid4().hex}.png'
            resized_img.save(temp_img_path, 'PNG')
            img = OpenpyxlImage(temp_img_path)
            img.anchor = f'A{next_row}'
            ws.add_image(img)
        except Exception as e:
            print(f"嵌入图片到Excel时出错: {e}")
            if temp_img_path and os.path.exists(temp_img_path):
                os.remove(temp_img_path)
            temp_img_path = None
    
    wb.save(EXCEL_FILE)
    wb.close()
    
    if temp_img_path and os.path.exists(temp_img_path):
        try:
            os.remove(temp_img_path)
        except Exception:
            pass

@app.route('/')
def index():
    """首页：上传图片"""
    return render_template('upload.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """处理图片上传"""
    if 'file' not in request.files:
        flash('请选择要上传的图片')
        return redirect(url_for('index'))
    
    file = request.files['file']
    
    if file.filename == '':
        flash('请选择要上传的图片')
        return redirect(url_for('index'))
    
    if file and allowed_file(file.filename):
        # 生成唯一文件名
        filename = secure_filename(file.filename)
        unique_filename = f"{uuid.uuid4().hex}_{filename}"
        filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
        file.save(filepath)
        
        # 初始化评估session
        session['image_filename'] = unique_filename
        session['current_dimension'] = 0
        session['evaluations'] = {}
        
        # 重定向到第一个评估维度
        return redirect(url_for('evaluate', dimension_index=0))
    else:
        flash('不支持的文件格式，请上传图片文件（png, jpg, jpeg, gif, bmp, webp）')
        return redirect(url_for('index'))

@app.route('/evaluate')
def evaluate():
    """评估页面：显示图片和单个维度的评估表单"""
    dimension_index = request.args.get('dimension_index', type=int, default=0)
    
    # 从session获取图片信息
    image_filename = session.get('image_filename')
    if not image_filename:
        flash('请先上传图片')
        return redirect(url_for('index'))
    
    # 检查文件是否存在
    filepath = os.path.join(UPLOAD_FOLDER, image_filename)
    if not os.path.exists(filepath):
        flash('图片文件不存在')
        return redirect(url_for('index'))
    
    # 检查维度索引是否有效
    if dimension_index < 0 or dimension_index >= len(EVALUATION_DIMENSIONS):
        flash('无效的评估维度')
        return redirect(url_for('index'))
    
    current_dimension = EVALUATION_DIMENSIONS[dimension_index]
    
    # 获取已保存的评估数据（如果有）
    evaluations = session.get('evaluations', {})
    saved_score = evaluations.get(current_dimension, {}).get('score', '')
    saved_comment = evaluations.get(current_dimension, {}).get('comment', '')
    
    return render_template('evaluate.html', 
                         image_path=os.path.join('uploads', image_filename),
                         image_filename=image_filename,
                         current_dimension=current_dimension,
                         dimension_index=dimension_index,
                         total_dimensions=len(EVALUATION_DIMENSIONS),
                         saved_score=saved_score,
                         saved_comment=saved_comment)

@app.route('/submit_dimension', methods=['POST'])
def submit_dimension():
    """提交单个维度的评估结果"""
    image_filename = session.get('image_filename')
    if not image_filename:
        flash('图片路径无效')
        return redirect(url_for('index'))
    
    dimension_index = request.form.get('dimension_index', type=int)
    current_dimension = request.form.get('current_dimension')
    
    if dimension_index is None or not current_dimension:
        flash('评估信息无效')
        return redirect(url_for('index'))
    
    # 获取当前维度的评估结果
    score = request.form.get('score', '').strip()
    comment = request.form.get('comment', '').strip()
    
    # 保存到session
    if 'evaluations' not in session:
        session['evaluations'] = {}
    
    session['evaluations'][current_dimension] = {
        'score': score,
        'comment': comment
    }
    session.modified = True
    
    # 检查是否是最后一个维度
    if dimension_index + 1 >= len(EVALUATION_DIMENSIONS):
        # 所有维度评估完成，保存到Excel
        full_image_path = os.path.join(UPLOAD_FOLDER, image_filename)
        save_evaluation(full_image_path, session['evaluations'])
        
        # 删除原图（不需要存储原图）
        try:
            if os.path.exists(full_image_path):
                os.remove(full_image_path)
        except Exception as e:
            print(f"删除原图时出错: {e}")
        
        # 清理session
        session.pop('image_filename', None)
        session.pop('evaluations', None)
        session.pop('current_dimension', None)
        
        flash('所有维度评估完成，结果已保存！')
        return redirect(url_for('index'))
    else:
        # 跳转到下一个维度
        return redirect(url_for('evaluate', dimension_index=dimension_index + 1))

@app.route('/uploads/<path:filename>')
def serve_uploaded_file(filename):
    """提供上传图片的访问"""
    from flask import send_from_directory
    return send_from_directory(UPLOAD_FOLDER, filename)

if __name__ == '__main__':
    init_excel_file()
    app.run(debug=True, host='0.0.0.0', port=5000)
