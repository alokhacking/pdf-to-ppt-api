import os
import fitz  # PyMuPDF
from flask import Flask, request, send_file
from flask_cors import CORS
from pptx import Presentation
from pptx.util import Inches

app = Flask(__name__)
CORS(app)

@app.route('/convert', methods=['POST'])
def convert_pdf_to_pptx():
    if 'file' not in request.files:
        return "No file part", 400
    
    file = request.files['file']
    if file.filename == '':
        return "No selected file", 400

    pdf_path = "input.pdf"
    pptx_path = "output.pptx"
    file.save(pdf_path)

    try:
        doc = fitz.open(pdf_path)
        prs = Presentation()

        # Slide size setup (16:9 ratio)
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)

        for page in doc:
            # Render page to image (Higher quality)
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
            img_path = f"page_{page.number}.png"
            pix.save(img_path)

            # Add blank slide
            slide_layout = prs.slide_layouts[6] 
            slide = prs.slides.add_slide(slide_layout)

            # Fill slide with image
            slide.shapes.add_picture(img_path, 0, 0, width=prs.slide_width, height=prs.slide_height)
            
            # Remove temp image
            os.remove(img_path)

        doc.close()
        prs.save(pptx_path)
        
        return send_file(pptx_path, as_attachment=True)

    except Exception as e:
        return str(e), 500
    finally:
        if os.path.exists(pdf_path): os.remove(pdf_path)

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=10000)
