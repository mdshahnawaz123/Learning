import os
import io
from flask import Flask, render_template, request, redirect, url_for, send_from_directory, jsonify
from werkzeug.utils import secure_filename
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from pdfrw import PdfReader, PdfWriter, PageMerge

UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'pdf'}

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'pdf_file' not in request.files:
        return redirect(request.url)
    file = request.files['pdf_file']
    if file.filename == '':
        return redirect(request.url)
    if file and allowed_file(file.filename):
        filename = secure_filename(file.filename)
        file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename))
        return redirect(url_for('view_file', filename=filename))
    return 'File not allowed'

@app.route('/view/<filename>')
def view_file(filename):
    return render_template('view.html', filename=filename)

@app.route('/uploads/<filename>')
def serve_pdf(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/edit', methods=['POST'])
def edit_file():
    data = request.get_json()
    filename = data['filename']
    text = data['text']
    x = data['x']
    y = data['y']
    page_num = data['page'] - 1  # 0-indexed

    original_pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)

    try:
        # Create a new PDF with the text overlay
        packet = io.BytesIO()
        can = canvas.Canvas(packet, pagesize=letter)
        can.drawString(x, y, text)
        can.save()
        packet.seek(0)

        overlay_pdf = PdfReader(packet)
        original_pdf = PdfReader(original_pdf_path)

        # Get the page to be merged
        target_page = original_pdf.pages[page_num]

        # Merge the overlay
        merger = PageMerge(target_page)
        merger.add(overlay_pdf.pages[0]).render()

        # Write the result back to a new file
        writer = PdfWriter()
        writer.write(original_pdf_path, original_pdf)

        return jsonify({'success': True})

    except Exception as e:
        print(f"Error in /edit: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'error': str(e)})


if __name__ == '__main__':
    app.run(debug=True)
