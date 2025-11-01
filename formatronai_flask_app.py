"""
FormatronAI Flask Application - Backend
========================================
(Older, Stable Version - Upgraded with PDF & Reporting)

RUN: python formatronai_flask_app.py
"""

from dataclasses import asdict
import os
import json
import tempfile
import zipfile
import shutil
from pathlib import Path
from datetime import datetime
from typing import Dict, Any  # <-- NEW: Added for type hints
from docx2pdf import convert  # <-- NEW: Added for PDF conversion
from flask import Flask, request, render_template, send_file, flash, redirect, url_for, jsonify
from werkzeug.utils import secure_filename

# --- NEW: Windows COM Fix REMOVED ---
# This code is for Linux deployment and does not use pywin32
# --- End of Fix ---

# Import our ML system
import sys
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

# Try to import ML modules
ML_AVAILABLE = False
formatter_classes = None

try:
    from formatronai_ml import (
        ProductionFormatter,
        DatasetGenerator,
        DocumentTemplate,
        SectionFormatting
    )
    ML_AVAILABLE = True
    print("✅ ML modules imported successfully!")
except ImportError as e:
    ML_AVAILABLE = False
    error_msg = str(e)
    if "torch.signal" in error_msg:
        print(f"⚠️ Warning: PyTorch module error: {e}")
        print("   Your formatronai_ml.py uses 'torch.signal' which doesn't exist.")
        print("   Please remove or fix 'torch.signal' imports in formatronai_ml.py")
    else:
        print(f"⚠️ Warning: ML modules not found. Error: {e}")
    print("   Will use basic formatting.")
except Exception as e:
    ML_AVAILABLE = False
    print(f"⚠️ Warning: Error importing ML modules: {e}")
    print("   Will use basic formatting.")

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

app = Flask(__name__)
app.config['SECRET_KEY'] = 'formatronai-production-key-2024'
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024  # 100MB
app.config['UPLOAD_FOLDER'] = os.path.join(os.getcwd(), 'uploads')
app.config['OUTPUT_FOLDER'] = os.path.join(os.getcwd(), 'outputs')
app.config['MODEL_PATH'] = os.path.join(os.getcwd(), 'formatronai_system', 'models')
app.config['TEMPLATES_DIR'] = os.path.join(os.getcwd(), 'formatronai_system', 'dataset', 'templates')

# Ensure directories exist
for folder in [app.config['UPLOAD_FOLDER'], app.config['OUTPUT_FOLDER'],
               app.config['MODEL_PATH'], app.config['TEMPLATES_DIR']]:
    os.makedirs(folder, exist_ok=True)
    print(f"✅ Directory created/verified: {folder}")

# Initialize formatter (lazy loading)
formatter_instance = None

def get_formatter():
    """Get or initialize the formatter instance"""
    global formatter_instance

    if formatter_instance is None and ML_AVAILABLE:
        try:
            # Check if model file actually exists
            model_file = os.path.join(app.config['MODEL_PATH'], 'best_section_classifier.pth')
            if not os.path.exists(model_file):
                print(f"⚠️ ML model file not found at: {model_file}")
                print("   Run training first: python formatronai_ml.py --train")
                formatter_instance = False
                return formatter_instance

            print(f"📂 Loading ML model from: {model_file}")
            formatter_instance = ProductionFormatter(
                model_path=app.config['MODEL_PATH'],
                templates_dir=app.config['TEMPLATES_DIR']
            )
            print("✅ ML Formatter initialized successfully!")
        except FileNotFoundError as e:
            print(f"⚠️ Model file not found: {e}")
            print("   The model file exists but formatter cannot load it.")
            print("   Using basic formatting mode.")
            formatter_instance = False
        except Exception as e:
            print(f"⚠️ Could not initialize ML formatter: {e}")
            print("   Using basic formatting mode.")
            formatter_instance = False
    elif not ML_AVAILABLE:
        formatter_instance = False

    return formatter_instance

@app.route('/')
def index():
    """Home page with upload form"""
    formatter = get_formatter()
    available_templates = []

    if formatter and formatter is not False:
        try:
            available_templates = formatter.get_available_templates()
        except:
            pass

    # Add default templates if none exist
    if not available_templates:
        available_templates = ['IEEE_Standard', 'APA_7th_Edition', 'ACM_Template']

    return render_template(
        'index.html',
        ml_available=ML_AVAILABLE and formatter is not False,
        available_templates=available_templates
    )

# --- NEW: Helper function to create fallback reports ---
def _create_basic_report(template_name: str, ml_used: bool, status: str, error_msg: str = None) -> Dict[str, Any]:
    """NEW: Creates a fallback report when ML fails or isn't used."""
    report = {
        'ml_used': ml_used,
        'status': status,
        'template_name': template_name,
        'total_paragraphs_scanned': 0,
        'total_changes_made': 0,
        'change_summary': {},
        'detailed_log': []
    }
    if status == 'success_basic':
        report['detailed_log'].append({
            'paragraph_index': 0,
            'property_changed': 'info',
            'old_value': '',
            'new_value': 'Basic formatting applied as a fallback. No detailed report available.',
            'text_snippet': 'Document-wide'
        })
    elif status == 'error':
        report['detailed_log'].append({
            'paragraph_index': 0,
            'property_changed': 'error',
            'old_value': '',
            'new_value': error_msg or 'An unknown error occurred.',
            'text_snippet': 'System Error'
        })
    return report

@app.route('/process', methods=['POST'])
def process_documents():
    """
    Process and format documents
    NEW: Now creates .docx, .pdf, and .json and zips all three.
    """
    if 'paper_file' not in request.files:
        flash('Document file is required', 'error')
        return redirect(url_for('index'))

    paper_file = request.files['paper_file']
    mode = request.form.get('mode', 'template')

    if paper_file.filename == '':
        flash('Please select a document file', 'error')
        return redirect(url_for('index'))

    # Create a permanent temp directory in outputs folder
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    temp_dir = os.path.join(app.config['OUTPUT_FOLDER'], f'temp_{timestamp}')
    os.makedirs(temp_dir, exist_ok=True)

    # --- NEW: Initialize report variables ---
    report_dict = {}
    template_name_for_report = "Unknown"

    try:
        # Save paper file
        paper_filename = secure_filename(paper_file.filename)
        paper_path = os.path.join(temp_dir, paper_filename)
        paper_file.save(paper_path)
        print(f"✅ Saved input file: {paper_path}")

        formatter = get_formatter()
        base_filename = os.path.splitext(paper_filename)[0]

        # --- NEW: Define all output paths ---
        output_docx_filename = f"{base_filename}_formatted.docx"
        output_docx_path = os.path.join(temp_dir, output_docx_filename)
        output_pdf_filename = f"{base_filename}_formatted.pdf"
        output_pdf_path = os.path.join(temp_dir, output_pdf_filename)
        report_filename = "formatting_report.json"
        report_path = os.path.join(temp_dir, report_filename)

        if mode == 'template':
            # Use predefined template
            template_name = request.form.get('template_name', 'IEEE_Standard')
            template_name_for_report = template_name
            print(f"📋 Using template: {template_name}")

            if formatter and formatter is not False:
                try:
                    # --- NEW: Capture the returned report ---
                    report_dict = formatter.format_document(paper_path, template_name, output_docx_path)
                    flash(f'✅ Document formatted successfully using {template_name} template! {report_dict.get("total_changes_made")} changes made.', 'success')
                except Exception as e:
                    print(f"⚠️ ML formatting failed: {e}")
                    flash('ML model encountered an error. Using basic formatting.', 'error')
                    _basic_format(paper_path, output_docx_path, template_name)
                    # --- NEW: Create basic report on fallback ---
                    report_dict = _create_basic_report(template_name, True, 'success_basic', str(e))
            else:
                flash('ML model not available. Using basic formatting.', 'error')
                _basic_format(paper_path, output_docx_path, template_name)
                # --- NEW: Create basic report on fallback ---
                report_dict = _create_basic_report(template_name, False, 'success_basic')

        elif mode == 'custom':
            # Extract template from uploaded document
            if 'template_file' not in request.files:
                flash('Template file is required in custom mode', 'error')
                return redirect(url_for('index'))

            template_file = request.files['template_file']
            if template_file.filename == '':
                flash('Please select a template file', 'error')
                return redirect(url_for('index'))

            template_filename = secure_filename(template_file.filename)
            template_path = os.path.join(temp_dir, template_filename)
            template_file.save(template_path)
            print(f"✅ Saved template file: {template_path}")
            template_name_for_report = f"Custom: {template_filename}"

            if formatter and formatter is not False:
                try:
                    # --- NEW: Capture the returned report ---
                    report_dict = formatter.format_with_custom_template(paper_path, template_path, output_docx_path)
                    flash(f'✅ Document formatted successfully using custom template! {report_dict.get("total_changes_made")} changes made.', 'success')
                except Exception as e:
                    print(f"⚠️ Custom template formatting failed: {e}")
                    flash(f'Error with custom template: {str(e)}. Using basic extraction.', 'error')
                    _extract_and_format(paper_path, template_path, output_docx_path)
                    # --- NEW: Create basic report on fallback ---
                    report_dict = _create_basic_report(template_name_for_report, True, 'success_basic', str(e))
            else:
                _extract_and_format(paper_path, template_path, output_docx_path)
                flash('Template extracted and applied (basic mode)', 'success')
                # --- NEW: Create basic report on fallback ---
                report_dict = _create_basic_report(template_name_for_report, False, 'success_basic')

        # Verify output file was created
        if not os.path.exists(output_docx_path):
            if not report_dict: # Ensure report exists even if docx fails
                report_dict = _create_basic_report(template_name_for_report, ML_AVAILABLE, 'error', 'Output file was not created.')
            raise Exception("Output file was not created")

        print(f"✅ Output file created: {output_docx_path}")

        # --- NEW: Convert DOCX to PDF ---
        # This block is now safe for Linux because
        # the Dockerfile will install LibreOffice,
        # which docx2pdf will find and use.
        try:
            print(f"🔄 Converting {output_docx_filename} to PDF...")
            convert(output_docx_path, output_pdf_path)
            if not os.path.exists(output_pdf_path):
                raise Exception("PDF file was not created by converter.")
            print(f"✅ Output PDF created: {output_pdf_path}")
        except Exception as e:
            # This is the line that prints your error!
            print(f"⚠️ PDF Conversion Failed: {e}") 
            # If PDF fails, we'll still proceed, just won't be a PDF in the zip
            output_pdf_filename = None # Flag that PDF is not available

        # --- NEW: Create output package with DOCX, PDF, and JSON ---
        zip_filename = f"{base_filename}_formatted_package.zip"
        zip_path = os.path.join(temp_dir, zip_filename)

        with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
            # Add the formatted document
            zipf.write(output_docx_path, output_docx_filename)

            # Add the PDF if it was created
            if output_pdf_filename and os.path.exists(output_pdf_path):
                zipf.write(output_pdf_path, output_pdf_filename)

            # Add the detailed report JSON
            with open(report_path, 'w') as f:
                # Add timestamp and file info to the report
                report_dict['timestamp'] = datetime.now().isoformat()
                report_dict['input_file'] = paper_filename
                json.dump(report_dict, f, indent=2)

            # Add report to zip
            zipf.write(report_path, report_filename)

        print(f"✅ Package created with DOCX, PDF, and JSON: {zip_path}")

        # Send file and schedule cleanup
        return send_file(
            zip_path,
            as_attachment=True,
            download_name=zip_filename,
            mimetype='application/zip'
        )

    except Exception as e:
        print(f"❌ Error processing documents: {e}")
        import traceback
        traceback.print_exc()

        # --- NEW: Try to send back a zip with just an error report ---
        try:
            zip_filename = f"{secure_filename(paper_file.filename)}_ERROR.zip"
            zip_path = os.path.join(temp_dir, zip_filename)

            # Create an error report if one doesn't exist
            if not report_dict:
                report_dict = _create_basic_report(template_name_for_report, ML_AVAILABLE, 'error', str(e))

            report_path = os.path.join(temp_dir, 'formatting_report.json')
            with open(report_path, 'w') as f:
                json.dump(report_dict, f, indent=2)

            with zipfile.ZipFile(zip_path, 'w') as zipf:
                zipf.write(report_path, 'formatting_report.json')

            return send_file(
                zip_path,
                as_attachment=True,
                download_name=zip_filename,
                mimetype='application/zip'
            )
        except Exception as e_final:
            print(f"❌ Failed to send error report: {e_final}")
            flash(f'Fatal error processing documents: {str(e)}', 'error')
            return redirect(url_for('index'))

    finally:
        # Clean up temp directory after a delay (10 seconds - increased for slower systems)
        try:
            import threading
            def cleanup():
                import time
                time.sleep(10)  # Increased from 5 to 10 seconds
                try:
                    if os.path.exists(temp_dir):
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        print(f"🧹 Cleaned up temp directory: {temp_dir}")
                except Exception as e:
                    print(f"⚠️ Cleanup warning: {e}")

            cleanup_thread = threading.Thread(target=cleanup, daemon=True)
            cleanup_thread.start()
        except Exception as e:
            print(f"⚠️ Could not schedule cleanup: {e}")

def _basic_format(input_path: str, output_path: str, template_name: str):
    """Enhanced basic formatting without ML - actually applies proper formatting"""
    print(f"📝 Applying enhanced basic formatting with template: {template_name}")

    try:
        doc = Document(input_path)

        # IEEE Standard formatting
        if 'IEEE' in template_name:
            # Page setup
            section = doc.sections[0]
            section.top_margin = Inches(0.75)
            section.bottom_margin = Inches(1.0)
            section.left_margin = Inches(0.75)
            section.right_margin = Inches(0.75)

            # Format paragraphs with better heuristics
            for i, para in enumerate(doc.paragraphs):
                if not para.text.strip():
                    continue

                text = para.text.strip()
                text_lower = text.lower()

                # Title detection (first non-empty paragraph, short, all caps or title case)
                if i == 0 or (len(text) < 100 and (text.isupper() or text.istitle())):
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(24)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    print(f"   📌 Title: {text[:50]}...")

                # Abstract detection
                elif 'abstract' in text_lower and len(text) < 50:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(14)
                        run.font.bold = True
                        run.font.italic = True
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    print(f"   📋 Abstract heading: {text}")

                # Heading detection (short, starts with number or all caps)
                elif (len(text) < 80 and
                        (text[0].isdigit() or text.isupper() or
                         any(keyword in text_lower for keyword in ['introduction', 'conclusion', 'methodology', 'results', 'discussion', 'references']))):
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(14)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    print(f"   📑 Heading: {text[:50]}...")

                # Body text
                else:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)
                        run.font.bold = False
                    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # APA formatting
        elif 'APA' in template_name:
            section = doc.sections[0]
            section.top_margin = Inches(1.0)
            section.bottom_margin = Inches(1.0)
            section.left_margin = Inches(1.0)
            section.right_margin = Inches(1.0)

            for i, para in enumerate(doc.paragraphs):
                if not para.text.strip():
                    continue

                text = para.text.strip()
                text_lower = text.lower()

                # Title
                if i == 0 or (len(text) < 100 and text.istitle()):
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

                # Level 1 heading
                elif len(text) < 80 and (text.isupper() or text[0].isdigit()):
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER

                # Body
                else:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        # ACM formatting
        elif 'ACM' in template_name:
            section = doc.sections[0]
            section.top_margin = Inches(0.75)
            section.bottom_margin = Inches(1.0)
            section.left_margin = Inches(0.85)
            section.right_margin = Inches(0.85)

            for i, para in enumerate(doc.paragraphs):
                if not para.text.strip():
                    continue

                text = para.text.strip()

                # Title
                if i == 0:
                    for run in para.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(18)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT

                # Heading
                elif len(text) < 80 and (text.isupper() or text[0].isdigit()):
                    for run in para.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(12)
                        run.font.bold = True
                    para.alignment = WD_ALIGN_PARAGRAPH.LEFT

                # Body
                else:
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(10)
                    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        else:
            # Default formatting
            section = doc.sections[0]
            section.top_margin = Inches(1.0)
            section.bottom_margin = Inches(1.0)
            section.left_margin = Inches(1.0)
            section.right_margin = Inches(1.0)

            for para in doc.paragraphs:
                if para.text.strip():
                    for run in para.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)

        doc.save(output_path)
        print(f"✅ Enhanced basic formatting applied, saved to: {output_path}")

    except Exception as e:
        print(f"❌ Error in basic formatting: {e}")
        # Try minimal formatting as last resort
        try:
            doc = Document(input_path)
            for para in doc.paragraphs:
                for run in para.runs:
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(12)
            doc.save(output_path)
            print(f"⚠️ Applied minimal formatting only")
        except Exception as e2:
            print(f"❌ Could not apply any formatting: {e2}")
            raise

def _extract_and_format(input_path: str, template_path: str, output_path: str):
    """Extract template and format without ML"""
    print(f"📝 Extracting template and formatting")

    if not ML_AVAILABLE:
        _basic_format(input_path, output_path, "Basic")
        return

    try:
        # Use DatasetGenerator to extract template
        generator = DatasetGenerator()
        template = generator.extract_template_rules(template_path)
        print(f"✅ Template extracted: {template.name}")

        # Apply formatting manually
        doc = Document(input_path)
        section = doc.sections[0]

        section.top_margin = Inches(template.top_margin)
        section.bottom_margin = Inches(template.bottom_margin)
        section.left_margin = Inches(template.left_margin)
        section.right_margin = Inches(template.right_margin)

        # Get default 'body' format
        body_fmt = template.section_formats.get('body', SectionFormatting(section_type='body', font_name='Times New Roman', font_size=12))

        for para in doc.paragraphs:
            if not para.text.strip():
                continue

            # Simple heuristic detection
            section_type = 'body'
            text_lower = para.text.strip().lower()

            if len(para.text) < 60 and para.text[0].isupper():
                if 'abstract' in text_lower:
                    section_type = 'abstract'
                elif len(para.text.split()) <= 10:
                    section_type = 'heading1'

            fmt = template.section_formats.get(section_type, body_fmt)

            # Apply base style from body, then override
            final_fmt = SectionFormatting(section_type='body')
            final_fmt.merge(body_fmt)
            final_fmt.merge(fmt)

            for run in para.runs:
                if final_fmt.font_name: run.font.name = final_fmt.font_name
                if final_fmt.font_size: run.font.size = Pt(final_fmt.font_size)
                if final_fmt.bold is not None: run.font.bold = final_fmt.bold
                if final_fmt.italic is not None: run.font.italic = final_fmt.italic

        doc.save(output_path)
        print(f"✅ Custom template applied, saved to: {output_path}")

    except Exception as e:
        print(f"⚠️ Template extraction failed: {e}")
        _basic_format(input_path, output_path, "Basic")

@app.route('/api/templates', methods=['GET'])
def api_get_templates():
    """API endpoint to get available templates"""
    formatter = get_formatter()

    if formatter and formatter is not False:
        try:
            templates = formatter.get_available_templates()
        except:
            templates = ['IEEE_Standard', 'APA_7th_Edition']
    else:
        templates = ['IEEE_Standard', 'APA_7th_Edition', 'ACM_Template']

    return jsonify({
        'templates': templates,
        'ml_available': ML_AVAILABLE and formatter is not False
    })

@app.route('/api/extract', methods=['POST'])
def api_extract_template():
    """API endpoint to extract template from document"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']

    # Create temp directory in outputs folder
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    temp_dir = os.path.join(app.config['OUTPUT_FOLDER'], f'api_temp_{timestamp}')
    os.makedirs(temp_dir, exist_ok=True)

    try:
        temp_path = os.path.join(temp_dir, secure_filename(file.filename))
        file.save(temp_path)

        if not ML_AVAILABLE:
            return jsonify({'error': 'ML modules not available'}), 500

        generator = DatasetGenerator()
        template = generator.extract_template_rules(temp_path)

        # Convert to dict for JSON response
        template_dict = asdict(template)
        cleaned_sections = {}
        for sec_type, fmt in template_dict.get('section_formats', {}).items():
            cleaned_fmt = {k: v for k, v in fmt.items() if v is not None}
            cleaned_sections[sec_type] = cleaned_fmt
        template_dict['section_formats'] = cleaned_sections

        return jsonify(template_dict)

    except Exception as e:
        return jsonify({'error': str(e)}), 500

    finally:
        # Clean up
        try:
            if os.path.exists(temp_dir):
                shutil.rmtree(temp_dir, ignore_errors=True)
        except:
            pass

@app.errorhandler(413)
def too_large(e):
    flash('File is too large. Maximum size is 100MB.', 'error')
    return redirect(url_for('index'))

if __name__ == '__main__':
    print("""
╔══════════════════════════════════════════════════════════════╗
║                                                              ║
║      🤖 FORMATRONAI PRODUCTION SERVER (v5-Stable + Report) 🤖      ║
║                                                              ║
║  ML-Powered Document Formatting System                       ║
║  NEW: Generates detailed JSON reports + PDF output           ║
║                                                              ║
╚══════════════════════════════════════════════════════════════╝

FEATURES:
✅ Deep Learning section classification
✅ Intelligent template extraction (Style-First Hybrid)
✅ IEEE/ACM/APA predefined templates
✅ Custom template support
✅ Two-column layout support
✅ Complex formatting (headings, fonts, spacing)
✅ NEW: Detailed "before vs. after" JSON report generation
✅ NEW: DOCX to PDF conversion
✅ NEW: Packages .docx, .pdf, and .json into a single .zip

SETUP:
1. Install PDF support:
   pip install docx2pdf

2. Train the model first:
   python formatronai_ml.py --train

3. Extract templates from existing documents:
   python formatronai_ml.py --extract ieee_paper.docx

4. Start the server:
   python formatronai_flask_app.py

ENDPOINTS:
- GET  /                   - Web interface
- POST /process             - Format documents (returns zip with .docx, .pdf, and .json)
- GET  /api/templates       - List available templates
- POST /api/extract         - Extract template from document

Starting server on http://0.0.0.0:5000
""")

    # Check if model exists
    model_path = Path(app.config['MODEL_PATH']) / 'best_section_classifier.pth'
    print(f"\n🔍 Checking for ML model at: {model_path}")

    if model_path.exists():
        print("✅ ML model found! Using intelligent formatting & reporting.\n")
    else:
        print("\n⚠️  WARNING: ML model not found!")
        print("    Run training first: python formatronai_ml.py --train")
        print("    The system will use basic formatting as fallback.\n")

    # Verify directories
    print("📁 Directory Structure:")
    for key in ['UPLOAD_FOLDER', 'OUTPUT_FOLDER', 'MODEL_PATH', 'TEMPLATES_DIR']:
        path = app.config[key]
        exists = "✅" if os.path.exists(path) else "❌"
        print(f"   {exists} {key}: {path}")

    print("\n🚀 Starting Flask server...\n")
    # --- NEW: Run on 0.0.0.0 to be accessible on your network ---
    # Use PORT from environment or default to 5000
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=True, host='0.0.0.0', port=port)
