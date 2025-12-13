from flask import Flask, render_template, request, send_file, jsonify
import os
import tempfile

# 处理ofdparser导入时的字体问题
try:
    from ofdtopdf.converter import ofd_to_pdf, pdf_to_word
except Exception as e:
    # 检查是否是字体相关错误
    if "simsun.ttc" in str(e) or "TTFError" in str(type(e).__name__):
        print("⚠️  字体文件simsun.ttc不存在，尝试使用备用方案...")
        # 尝试临时替换reportlab的字体注册
        import reportlab.pdfbase.pdfmetrics as pdfmetrics
        import reportlab.pdfbase.ttfonts as ttfonts
        
        # 保存原始的registerFont方法
        original_registerFont = pdfmetrics.registerFont
        
        # 定义新的registerFont方法，忽略simsun.ttc错误
        def safe_registerFont(font):
            if font.name == '宋体' and font.filename == 'simsun.ttc':
                print("⚠️  跳过宋体(simsun.ttc)字体注册，使用默认字体")
                return
            original_registerFont(font)
        
        # 替换方法
        pdfmetrics.registerFont = safe_registerFont
        
        # 重新导入
        from ofdtopdf.converter import ofd_to_pdf, pdf_to_word
        
        # 恢复原始方法
        pdfmetrics.registerFont = original_registerFont
    else:
        raise

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max upload size

# 创建临时目录用于存储上传和转换的文件
UPLOAD_FOLDER = tempfile.mkdtemp()
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/convert', methods=['POST'])
def convert():
    try:
        # 检查是否有文件上传
        if 'file' not in request.files:
            return jsonify({'error': '没有文件上传'}), 400
        
        file = request.files['file']
        
        # 检查文件名是否为空
        if file.filename == '':
            return jsonify({'error': '文件名不能为空'}), 400
        
        # 获取转换类型
        conversion_type = request.form.get('conversion_type', 'ofd2pdf')
        
        # 保存上传的文件
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], file.filename)
        file.save(input_path)
        
        # 根据转换类型执行转换
        if conversion_type == 'ofd2pdf':
            # OFD转PDF
            output_path = os.path.splitext(input_path)[0] + '.pdf'
            ofd_to_pdf(input_path, output_path)
        elif conversion_type == 'pdf2word':
            # PDF转Word
            output_path = os.path.splitext(input_path)[0] + '.docx'
            pdf_to_word(input_path, output_path)
        else:
            return jsonify({'error': '不支持的转换类型'}), 400
        
        # 检查输出文件是否存在
        if not os.path.exists(output_path):
            return jsonify({'error': '转换失败，未生成输出文件'}), 500
        
        # 发送转换后的文件
        return send_file(output_path, as_attachment=True, download_name=os.path.basename(output_path))
    
    except Exception as e:
        return jsonify({'error': f'转换失败: {str(e)}'}), 500
    
    finally:
        # 清理临时文件
        if 'input_path' in locals() and os.path.exists(input_path):
            try:
                os.remove(input_path)
            except:
                pass
        if 'output_path' in locals() and os.path.exists(output_path):
            try:
                os.remove(output_path)
            except:
                pass

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
