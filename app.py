from flask import Flask, render_template, request, send_file
from PIL import Image
from docx import Document
from pptx import Presentation
import os

app = Flask(__name__)

UPLOAD_FOLDER = 'uploads'
if not os.path.exists(UPLOAD_FOLDER):
    os.makedirs(UPLOAD_FOLDER)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/convert', methods=['POST'])
def convert():
    conversion_type = request.form['conversion_type']
    file = request.files['image']

    if file:
        filepath = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(filepath)

        if conversion_type == 'pdf':
            image = Image.open(filepath)
            pdf_path = filepath.rsplit('.', 1)[0] + '.pdf'
            image.save(pdf_path, 'PDF', resolution=100.0)
            return send_file(pdf_path, as_attachment=True)

        elif conversion_type == 'docx':
            doc = Document()
            doc.add_picture(filepath)
            doc_path = filepath.rsplit('.', 1)[0] + '.docx'
            doc.save(doc_path)
            return send_file(doc_path, as_attachment=True)

        elif conversion_type == 'pptx':
            ppt = Presentation()
            slide = ppt.slides.add_slide(ppt.slide_layouts[5])
            slide.shapes.add_picture(filepath, 0, 0)
            ppt_path = filepath.rsplit('.', 1)[0] + '.pptx'
            ppt.save(ppt_path)
            return send_file(ppt_path, as_attachment=True)

        elif conversion_type == 'png':
            image = Image.open(filepath)
            png_path = filepath.rsplit('.', 1)[0] + '.png'
            image.save(png_path, 'PNG')
            return send_file(png_path, as_attachment=True)

        elif conversion_type == 'jpg':
            image = Image.open(filepath).convert('RGB')
            jpg_path = filepath.rsplit('.', 1)[0] + '.jpg'
            image.save(jpg_path, 'JPEG')
            return send_file(jpg_path, as_attachment=True)

    return 'Error: No file uploaded!'

if __name__ == "__main__":
    app.run(debug=True)