import io
from flask import Flask, request, send_file, jsonify
from flask_cors import CORS
from docx import Document
from docx.shared import Mm
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
# from docx.enum.text import WD_LINE_SPACING # Uncomment if you want fine-grained line spacing rules

# --- Setup ---
app = Flask(__name__)
# Allow requests from your Flutter web app
CORS(app) 

# --- The Main API Route ---
@app.route("/process", methods=["POST"])
# --- Make sure to add this import at the top of your app.py ---


@app.route("/process", methods=["POST"])
def process_document():
    """
    This function handles the file upload and processing.
    """
    try:
        # 1. --- Get Data from the Request ---
        if 'file' not in request.files:
            return jsonify({"error": "No file part in the request"}), 400
        file = request.files['file']
        if file.filename == '':
            return jsonify({"error": "No file selected"}), 400

        data = request.form
        
        # 2. --- Load the Document ---
        doc = Document(file.stream)

        # 3. --- Apply All Page Settings ---
        for section in doc.sections:
            section.top_margin = Mm(float(data['top_margin']))
            section.bottom_margin = Mm(float(data['bottom_margin']))
            section.left_margin = Mm(float(data['left_margin']))
            section.right_margin = Mm(float(data['right_margin']))
            section.header_distance = Mm(float(data['header_margin']))
            section.footer_distance = Mm(float(data['footer_margin']))

        # 4. --- Apply Paragraph & Font Styles ---
        # Get the 'Normal' style (applies to most text)
        style = doc.styles['Normal']
        
        # --- NEW: Apply Font Style ---
        # Get the font name from the request, default to 'Calibri' if not provided
        font_name = data.get('font_style', 'Calibri')
        style.font.name = font_name

        # Get the paragraph format object
        paragraph_format = style.paragraph_format
        
        # --- NEW: Apply Text Alignment ---
        # Get the alignment from the request
        alignment = data.get('alignment', 'left')
        if alignment == 'justify':
            paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
        # You could add more here, e.g., 'left'
        # else:
        #     paragraph_format.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

        # --- Apply Line Spacing ---
        try:
            line_spacing = float(data['line_spacing'])
            paragraph_format.line_spacing = line_spacing
        except Exception as e:
            print(f"Could not apply line spacing: {e}")
            pass

        # 5. --- Save and Send File ---
        file_buffer = io.BytesIO()
        doc.save(file_buffer)
        file_buffer.seek(0)

        return send_file(
            file_buffer,
            as_attachment=True,
            download_name='formatted_document.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        return jsonify({"error": f"An error occurred: {str(e)}"}), 500
    """
    This function handles the file upload and processing.
    """
    try:
        # 1. --- Get Data from the Request ---
        
        # Check if the file part is in the request
        if 'file' not in request.files:
            return jsonify({"error": "No file part in the request"}), 400

        file = request.files['file']
        
        # Check if a file was actually selected
        if file.filename == '':
            return jsonify({"error": "No file selected"}), 400

        # Get the margin data from the form fields
        data = request.form
        
        # 2. --- Load the Document ---
        # We load the file from the user's upload stream into memory
        doc = Document(file.stream)

        # 3. --- Apply All Page Settings ---
        # We apply this to every "section" in the Word doc.
        # For most simple docs, there is only one section.
        for section in doc.sections:
            # Page Margins
            section.top_margin = Mm(float(data['top_margin']))
            section.bottom_margin = Mm(float(data['bottom_margin']))
            section.left_margin = Mm(float(data['left_margin']))
            section.right_margin = Mm(float(data['right_margin']))
            
            # Header & Footer Margins
            section.header_distance = Mm(float(data['header_margin']))
            section.footer_distance = Mm(float(data['footer_margin']))

        # 4. --- Apply Line Spacing ---
        # This is a bit more complex, as it's applied per-paragraph or per-style.
        # A good general approach is to change the 'Normal' style.
        try:
            line_spacing = float(data['line_spacing'])
            style = doc.styles['Normal']
            paragraph_format = style.paragraph_format
            paragraph_format.line_spacing = line_spacing 
            
            # Example for more control (uncomment if needed):
            # paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE 

        except Exception as e:
            print(f"Could not apply line spacing: {e}")
            # We don't stop the whole process, just skip this part
            pass

        # 5. --- Save the Modified File to a Memory Buffer ---
        file_buffer = io.BytesIO()
        doc.save(file_buffer)
        file_buffer.seek(0) # Move the "cursor" to the beginning of the buffer

        # 6. --- Send the File Back to the User ---
        return send_file(
            file_buffer,
            as_attachment=True,
            download_name='formatted_document.docx',
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        )

    except Exception as e:
        # If anything goes wrong, send a clear error message
        return jsonify({"error": f"An error occurred: {str(e)}"}), 500

# --- Run the Server ---
if __name__ == "__main__":
    # debug=True means the server will auto-reload when you save the file
    app.run(port=5000, debug=True)