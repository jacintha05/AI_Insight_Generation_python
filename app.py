#!/usr/bin/env python3

"""
SIMPLE Flask API for Financial Report Generator - Render Deployment Ready
"""

import os
from flask import Flask, request, jsonify, make_response, send_file
from flask_cors import CORS
import tempfile
import logging
from werkzeug.utils import secure_filename
import time
from datetime import datetime
import requests
import io

# Load environment variables from .env file
try:
    from dotenv import load_dotenv
    load_dotenv()
    print("✅ Environment variables loaded from .env file")
except ImportError:
    print("⚠️ python-dotenv not installed. Using system environment variables only.")
    print("💡 Install with: pip install python-dotenv")

# Try to import your financial report generator
try:
    from financialreport import FinancialReportGenerator
    GENERATOR_AVAILABLE = True
except ImportError as e:
    print(f"Warning: Could not import financialreport: {e}")
    GENERATOR_AVAILABLE = False

app = Flask(__name__)
CORS(app)

# Simple logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# Configuration
UPLOAD_FOLDER = tempfile.gettempdir()
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}
MAX_FILE_SIZE = 16 * 1024 * 1024  # 16MB

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE

# Get API keys from environment variables
GEMINI_KEY = os.environ.get('GEMINI_API_KEY')
PDFCO_KEY = os.environ.get('PDFCO_API_KEY')

# Debug: Check if API keys are loaded
print(f"🔑 API Keys Status:")
print(f"   GEMINI_API_KEY: {'✅ Configured' if GEMINI_KEY else '❌ Missing'}")
print(f"   PDFCO_API_KEY: {'✅ Configured' if PDFCO_KEY else '❌ Missing'}")
if GEMINI_KEY:
    print(f"   GEMINI_KEY (first 20 chars): {GEMINI_KEY[:20]}...")
if PDFCO_KEY:
    print(f"   PDFCO_KEY (first 20 chars): {PDFCO_KEY[:20]}...")

# Global variable to store the latest report data
latest_report = {
    'html_content': None,
    'html_filepath': None,
    'pdf_url': None,
    'timestamp': None
}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def home():
    """Simple home page with health check"""
    try:
        # Test API status if generator is available
        api_status = {'gemini_working': False, 'gemini_configured': bool(GEMINI_KEY), 'pdfco_configured': bool(PDFCO_KEY)}
        
        if GENERATOR_AVAILABLE and GEMINI_KEY:
            try:
                generator = FinancialReportGenerator()
                api_status = generator.validate_api_keys()
            except Exception as e:
                logger.warning(f"API validation error: {e}")
        
        return jsonify({
            'status': 'healthy',
            'message': 'AI-Powered Financial Report Generator API is running on Render!',
            'time': time.strftime('%Y-%m-%d %H:%M:%S'),
            'generator_available': GENERATOR_AVAILABLE,
            'api_status': {
                'gemini_ai': 'working' if api_status['gemini_working'] else 'configured' if api_status['gemini_configured'] else 'not_configured',
                'pdf_service': 'configured' if api_status['pdfco_configured'] else 'not_configured'
            },
            'version': '2.0 - AI Enhanced',
            'endpoints': {
                'home': '/',
                'process': '/process',
                'api_status': '/api-status',
                'download_html': '/download/html',
                'download_pdf': '/download/pdf',
                'preview': '/preview/html'
            }
        })
    except Exception as e:
        return jsonify({
            'status': 'healthy',
            'message': 'Financial Report Generator API is running',
            'warning': f'API validation error: {str(e)}',
            'version': '2.0 - AI Enhanced',
            'time': time.strftime('%Y-%m-%d %H:%M:%S')
        })

@app.route('/api-status')
def api_status():
    """Check API configuration status"""
    try:
        if not GENERATOR_AVAILABLE:
            return jsonify({
                'success': False,
                'error': 'Generator module not available',
                'overall_status': 'error'
            }), 500
        
        generator = FinancialReportGenerator()
        status = generator.validate_api_keys()
        
        return jsonify({
            'success': True,
            'gemini_ai': {
                'configured': status['gemini_configured'],
                'working': status['gemini_working'],
                'status': 'ready' if status['gemini_working'] else 'needs_configuration'
            },
            'pdf_service': {
                'configured': status['pdfco_configured'],
                'status': 'ready' if status['pdfco_configured'] else 'needs_configuration'
            },
            'overall_status': 'ready' if (status['gemini_working'] and status['pdfco_configured']) else 'partial'
        })
    except Exception as e:
        return jsonify({
            'success': False,
            'error': str(e),
            'overall_status': 'error'
        }), 500

@app.route('/process', methods=['POST'])
def process_files():
    """Process uploaded Excel files and generate AI-powered report"""
    try:
        logger.info("Processing files...")

        # Check for required files
        required_files = ['balance_sheet', 'cash_flow', 'profit_loss']
        uploaded_files = {}

        for file_key in required_files:
            if file_key not in request.files:
                return jsonify({
                    'success': False,
                    'error': f'Missing file: {file_key}',
                    'required_files': required_files
                }), 400

            file = request.files[file_key]
            if file.filename == '':
                return jsonify({
                    'success': False,
                    'error': f'No file selected for {file_key}'
                }), 400

            if not allowed_file(file.filename):
                return jsonify({
                    'success': False,
                    'error': f'Invalid file type for {file_key}. Use .xlsx or .xls',
                    'allowed_extensions': list(ALLOWED_EXTENSIONS)
                }), 400

            # Save file
            filename = secure_filename(f"{file_key}_{file.filename}")
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(filepath)
            uploaded_files[file_key] = filepath

        logger.info(f"Files uploaded successfully: {list(uploaded_files.keys())}")

        # Check if we can use the real generator
        if not GENERATOR_AVAILABLE:
            cleanup_uploaded_files(uploaded_files)
            return jsonify({
                'success': False,
                'error': 'Generator module not available. Please check financialreport module installation.'
            }), 500

        # Check API keys - allow processing even without API keys but warn user
        if not GEMINI_KEY:
            logger.warning("GEMINI_API_KEY not configured - using fallback mode")
            # Continue processing but with limited functionality
        
        if not PDFCO_KEY:
            logger.warning("PDFCO_API_KEY not configured - PDF generation may be limited")

        # Initialize and process with generator
        logger.info("Initializing AI-powered generator...")
        generator = FinancialReportGenerator()
        
        # Validate API status
        api_status = generator.validate_api_keys()
        if not api_status['gemini_configured']:
            logger.warning("Gemini AI not configured - using fallback analysis")
        
        logger.info("Processing financial data with AI analysis...")
        html_content, pdf_url = generator.process_financial_report(uploaded_files)

        # Clean up uploaded files
        cleanup_uploaded_files(uploaded_files)

        # Save the HTML content for download
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        html_filename = f'financial_report_{timestamp}.html'
        html_filepath = os.path.join(app.config['UPLOAD_FOLDER'], html_filename)
        
        try:
            with open(html_filepath, 'w', encoding='utf-8') as f:
                f.write(html_content)
            logger.info(f"HTML report saved: {html_filepath}")
        except Exception as save_error:
            logger.error(f"Failed to save HTML file: {save_error}")
            return jsonify({
                'success': False,
                'error': 'Report generated but could not be saved for download'
            }), 500

        # Store report data globally for download endpoints
        global latest_report
        latest_report = {
            'html_content': html_content,
            'html_filepath': html_filepath,
            'html_filename': html_filename,
            'pdf_url': pdf_url,
            'timestamp': datetime.now()
        }

        return jsonify({
            'success': True,
            'message': 'AI-powered financial report generated successfully!',
            'result': {
                'status': 'success',
                'html_ready': True,
                'pdf_url': pdf_url if pdf_url else None,
                'download_info': {
                    'html_available': True,
                    'pdf_available': bool(pdf_url),
                    'html_filename': html_filename
                },
                'features': [
                    'CPA-level financial analysis',
                    'Executive insights and recommendations',
                    'Professional HTML formatting',
                    'PDF conversion' if pdf_url else 'HTML report (PDF conversion unavailable)'
                ],
                'api_status': {
                    'ai_analysis': 'enabled' if api_status['gemini_working'] else 'fallback_mode',
                    'pdf_generation': 'enabled' if pdf_url else 'unavailable'
                },
                'timestamp': time.strftime('%Y-%m-%d %H:%M:%S')
            },
            'timestamp': time.strftime('%Y-%m-%d %H:%M:%S')
        })

    except Exception as e:
        logger.error(f"Error: {str(e)}")
        
        # Clean up files on error
        if 'uploaded_files' in locals():
            cleanup_uploaded_files(uploaded_files)
        
        return jsonify({
            'success': False,
            'error': f'Processing failed: {str(e)}',
            'timestamp': time.strftime('%Y-%m-%d %H:%M:%S'),
            'troubleshooting': [
                'Verify Excel files are properly formatted',
                'Check API key configuration',
                'Ensure stable internet connection',
                'Try with smaller file sizes'
            ]
        }), 500

@app.route('/download/html')
def download_html():
    """Download the HTML report"""
    try:
        global latest_report
        
        if not latest_report.get('html_filepath') or not os.path.exists(latest_report['html_filepath']):
            return jsonify({'error': 'No HTML report available for download'}), 404
        
        return send_file(
            latest_report['html_filepath'],
            as_attachment=True,
            download_name=latest_report.get('html_filename', 'financial_report.html'),
            mimetype='text/html'
        )
    except Exception as e:
        logger.error(f"HTML download error: {e}")
        return jsonify({'error': f'Failed to download HTML report: {str(e)}'}), 500

@app.route('/download/pdf')
def download_pdf():
    """Download PDF report with fallback options"""
    try:
        global latest_report
        pdf_url = request.args.get('url') or latest_report.get('pdf_url')
        
        if not pdf_url:
            # Try WeasyPrint fallback if available
            try:
                import weasyprint
                
                if not latest_report.get('html_content'):
                    return jsonify({'error': 'No report content available for PDF conversion'}), 404
                
                logger.info("Using WeasyPrint for PDF generation")
                pdf_html = create_pdf_optimized_html(latest_report['html_content'])
                pdf_bytes = weasyprint.HTML(string=pdf_html).write_pdf()
                
                timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
                download_name = f'financial_report_{timestamp}.pdf'
                
                response = make_response(pdf_bytes)
                response.headers['Content-Type'] = 'application/pdf'
                response.headers['Content-Disposition'] = f'attachment; filename="{download_name}"'
                
                return response
                
            except ImportError:
                return jsonify({
                    'error': 'PDF conversion not available. Please install weasyprint: pip install weasyprint',
                    'html_available': True
                }), 404
            except Exception as weasy_error:
                logger.error(f"WeasyPrint conversion failed: {weasy_error}")
                return jsonify({'error': f'PDF conversion failed: {str(weasy_error)}'}), 500
        
        # Download PDF from URL
        logger.info(f"Downloading PDF from: {pdf_url}")
        response = requests.get(pdf_url, timeout=60, stream=True)
        response.raise_for_status()
        
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        download_name = f'financial_insights_report_{timestamp}.pdf'
        
        pdf_response = make_response(response.content)
        pdf_response.headers['Content-Type'] = 'application/pdf'
        pdf_response.headers['Content-Disposition'] = f'attachment; filename="{download_name}"'
        
        return pdf_response
        
    except Exception as e:
        logger.error(f"PDF download error: {e}")
        return jsonify({
            'error': f'Failed to download PDF report: {str(e)}',
            'html_available': True
        }), 500

@app.route('/preview/html')
def preview_html():
    """Preview the HTML report in browser"""
    try:
        global latest_report
        
        if not latest_report.get('html_content'):
            return "<h1>No report available</h1><p>Please generate a report first.</p>", 404
        
        return latest_report['html_content']
        
    except Exception as e:
        logger.error(f"HTML preview error: {e}")
        return f"<h1>Error</h1><p>Could not load report: {str(e)}</p>", 500

def create_pdf_optimized_html(html_content):
    """Create PDF-optimized HTML with better styling for WeasyPrint"""
    pdf_css = """
    <style>
        @page { size: A4; margin: 15mm; }
        body { font-family: 'Arial', sans-serif; font-size: 11px; line-height: 1.4; color: #000; background: #fff; }
        .report-container { max-width: none; margin: 0; padding: 0; }
        .main-title { font-size: 18px; font-weight: bold; color: #2c3e50; text-align: center; margin-bottom: 15px; }
        .section-header { background: #34495e; color: white; padding: 8px 12px; font-size: 13px; font-weight: bold; margin: 15px 0 8px 0; }
        table { width: 100%; border-collapse: collapse; font-size: 9px; margin: 8px 0; }
        th { background: #3498db; color: white; padding: 6px; text-align: left; font-weight: bold; }
        td { padding: 4px 6px; border-bottom: 1px solid #dee2e6; }
    </style>
    """
    
    if '<head>' in html_content:
        html_content = html_content.replace('<head>', f'<head>{pdf_css}')
    else:
        html_content = pdf_css + html_content
    
    return html_content

def cleanup_uploaded_files(uploaded_files):
    """Clean up uploaded temporary files"""
    for filepath in uploaded_files.values():
        try:
            if os.path.exists(filepath):
                os.remove(filepath)
                logger.info(f"Cleaned up temp file: {filepath}")
        except Exception as e:
            logger.warning(f"Could not remove temp file {filepath}: {e}")

# Error handlers
@app.errorhandler(413)
def too_large(e):
    return jsonify({
        'success': False,
        'error': f'File too large. Maximum size is {MAX_FILE_SIZE // (1024*1024)}MB per file.',
        'max_file_size_mb': MAX_FILE_SIZE // (1024*1024)
    }), 413

@app.errorhandler(400)
def bad_request(e):
    return jsonify({
        'success': False,
        'error': 'Bad request. Please check your file uploads and try again.'
    }), 400

@app.errorhandler(500)
def internal_error(e):
    return jsonify({
        'success': False,
        'error': 'Internal server error. Please try again later.'
    }), 500

if __name__ == '__main__':
    print("🚀 Starting AI-Powered Financial Report Generator API...")
    print("🤖 Features: CPA Advisory Analysis, Professional Reports, PDF Generation")
    print("📊 Ready for deployment on Render!")
    print("=" * 70)
    
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port)