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

# 图片类型
IMAGE_TYPE_PORTRAIT = '人像'
IMAGE_TYPE_LANDSCAPE = '风景'

# 人像评估维度（6 个）
PORTRAIT_DIMENSIONS = [
    '面部纹理',
    '面部锐度',
    '毛发质感',
    '服饰纹理',
    '中暗调噪点控制',
    '整体真实感',
]

# 风景/背景评估维度（5 个）
LANDSCAPE_DIMENSIONS = [
    '背景纹理连续性',
    '背景锐度',
    '背景噪点控制',
    '阴影区域细节',
    '背景整体层次感',
]

# Excel 表头顺序：人像维度 + 风景维度（统一表结构，按类型只填对应列）
ALL_DIMENSIONS_ORDERED = PORTRAIT_DIMENSIONS + LANDSCAPE_DIMENSIONS


def get_dimensions_for_type(image_type):
    """根据图片类型返回该类型的评估维度列表"""
    if image_type == IMAGE_TYPE_PORTRAIT:
        return PORTRAIT_DIMENSIONS
    if image_type == IMAGE_TYPE_LANDSCAPE:
        return LANDSCAPE_DIMENSIONS
    return PORTRAIT_DIMENSIONS  # 默认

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
    """返回表头列名列表：图片、类型、各维度得分/评价（人像+风景）、评估时间"""
    cols = ['图片', '类型']
    for d in ALL_DIMENSIONS_ORDERED:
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

def save_evaluation(image_path, evaluations, image_type):
    """保存评估结果到Excel文件，用 openpyxl 追加行并插入图片，不覆盖已有内容。image_type 为 人像 或 风景。"""
    init_excel_file()
    
    cols = _excel_columns()
    # 行数据顺序与表头一致：图片(空)、类型、各维度得分/评价、评估时间
    row_values = ['', image_type]
    for d in ALL_DIMENSIONS_ORDERED:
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
    
    image_type = request.form.get('image_type', '').strip()
    if image_type not in (IMAGE_TYPE_PORTRAIT, IMAGE_TYPE_LANDSCAPE):
        flash('请选择图片类型：人像 或 风景')
        return redirect(url_for('index'))
    
    if file and allowed_file(file.filename):
        # 生成唯一文件名
        filename = secure_filename(file.filename)
        unique_filename = f"{uuid.uuid4().hex}_{filename}"
        filepath = os.path.join(UPLOAD_FOLDER, unique_filename)
        file.save(filepath)
        
        # 初始化评估 session（含图片类型，决定评估维度）
        session['image_filename'] = unique_filename
        session['image_type'] = image_type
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
    
    # 从 session 获取图片信息与类型
    image_filename = session.get('image_filename')
    image_type = session.get('image_type')
    if not image_filename or not image_type:
        flash('请先上传图片并选择类型')
        return redirect(url_for('index'))
    
    dimensions = get_dimensions_for_type(image_type)
    
    # 检查文件是否存在
    filepath = os.path.join(UPLOAD_FOLDER, image_filename)
    if not os.path.exists(filepath):
        flash('图片文件不存在')
        return redirect(url_for('index'))
    
    # 检查维度索引是否有效
    if dimension_index < 0 or dimension_index >= len(dimensions):
        flash('无效的评估维度')
        return redirect(url_for('index'))
    
    current_dimension = dimensions[dimension_index]
    
    # 获取已保存的评估数据（如果有）
    evaluations = session.get('evaluations', {})
    saved_score = evaluations.get(current_dimension, {}).get('score', '')
    saved_comment = evaluations.get(current_dimension, {}).get('comment', '')
    
    return render_template('evaluate.html',
                         image_path=os.path.join('uploads', image_filename),
                         image_filename=image_filename,
                         image_type=image_type,
                         current_dimension=current_dimension,
                         dimension_index=dimension_index,
                         total_dimensions=len(dimensions),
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
    
    image_type = session.get('image_type')
    dimensions = get_dimensions_for_type(image_type) if image_type else []
    
    # 检查是否是最后一个维度
    if dimension_index + 1 >= len(dimensions):
        # 所有维度评估完成，保存到 Excel
        full_image_path = os.path.join(UPLOAD_FOLDER, image_filename)
        save_evaluation(full_image_path, session['evaluations'], image_type)
        
        # 删除原图（不需要存储原图）
        try:
            if os.path.exists(full_image_path):
                os.remove(full_image_path)
        except Exception as e:
            print(f"删除原图时出错: {e}")
        
        # 清理 session
        session.pop('image_filename', None)
        session.pop('image_type', None)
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
