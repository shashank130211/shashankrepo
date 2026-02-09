"""
Optional Flask Web Server
Provides HTTP endpoint to generate and download PPT on demand.
This is OPTIONAL - you can use main.py directly instead.

Usage:
    python app_server.py

Then visit: http://localhost:5000/generate
"""

import logging
import json
from pathlib import Path
from flask import Flask, send_file, jsonify, request
from main import PPTAutoGenerator

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 500 * 1024 * 1024  # 500MB max


@app.route('/', methods=['GET'])
def index():
    """Home page with instructions."""
    return jsonify({
        "message": "PowerPoint Automation Server",
        "endpoints": {
            "generate": "/generate - Generate PPT from current Excel data",
            "status": "/status - Check system status",
            "config": "/config - View current mapping configuration"
        },
        "usage": "GET http://localhost:5000/generate to download PPT"
    })


@app.route('/status', methods=['GET'])
def status():
    """Check system status."""
    try:
        engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")

        excel_file = Path(engine.mapping["metadata"]["excel_file"])
        template_file = Path(engine.mapping["metadata"]["template_file"])
        output_file = Path(engine.mapping["metadata"]["output_file"])

        return jsonify({
            "status": "healthy",
            "excel_exists": excel_file.exists(),
            "template_exists": template_file.exists(),
            "output_path": str(output_file),
            "mappings_count": len(engine.mapping.get("mappings", []))
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route('/config', methods=['GET'])
def config():
    """View current mapping configuration."""
    try:
        with open("mappings/ppt_mapping.json", 'r') as f:
            mapping = json.load(f)
        return jsonify(mapping)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route('/generate', methods=['GET', 'POST'])
def generate():
    """
    Generate PPT and return as download.

    GET /generate - Direct download
    POST /generate - With options (future enhancement)
    """
    try:
        logger.info("=" * 80)
        logger.info("PPT GENERATION REQUEST RECEIVED")
        logger.info("=" * 80)

        # Initialize automation engine
        engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")

        # Run automation
        success = engine.run()

        if not success:
            return jsonify({"error": "PPT generation failed"}), 500

        # Get output file
        output_file = engine.get_output_file()

        if not output_file.exists():
            return jsonify({"error": "Output file not created"}), 500

        logger.info(f"Sending file: {output_file}")

        # Return file as download
        return send_file(
            str(output_file),
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
            as_attachment=True,
            download_name=f"presentation_{Path(output_file).stem}.pptx"
        )

    except Exception as e:
        logger.error(f"Error generating PPT: {e}")
        return jsonify({"error": str(e)}), 500


@app.route('/generate-async', methods=['POST'])
def generate_async():
    """
    Queue PPT generation (for future async implementation).
    Returns a task ID instead of blocking.
    """
    try:
        # This is a placeholder for async implementation
        # Would use Celery or RQ in production

        engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")
        success = engine.run()

        if success:
            output_file = engine.get_output_file()
            return jsonify({
                "status": "success",
                "file": str(output_file),
                "message": "PPT generated successfully"
            })
        else:
            return jsonify({
                "status": "error",
                "message": "PPT generation failed"
            }), 500

    except Exception as e:
        logger.error(f"Error in async generation: {e}")
        return jsonify({"status": "error", "message": str(e)}), 500


@app.errorhandler(404)
def not_found(error):
    """Handle 404 errors."""
    return jsonify({
        "error": "Not found",
        "available_endpoints": ["/", "/status", "/config", "/generate"]
    }), 404


@app.errorhandler(500)
def internal_error(error):
    """Handle 500 errors."""
    return jsonify({
        "error": "Internal server error",
        "message": str(error)
    }), 500


if __name__ == '__main__':
    print("=" * 80)
    print("POWERPOINT AUTOMATION SERVER")
    print("=" * 80)
    print()
    print("Server running at: http://localhost:5000")
    print()
    print("Available endpoints:")
    print("  - GET  http://localhost:5000/              (This page)")
    print("  - GET  http://localhost:5000/status         (System status)")
    print("  - GET  http://localhost:5000/config         (View mapping config)")
    print("  - GET  http://localhost:5000/generate       (Generate & download PPT)")
    print()
    print("To generate PPT, visit:")
    print("  http://localhost:5000/generate")
    print()
    print("Press Ctrl+C to stop the server")
    print("=" * 80)
    print()

    app.run(
        host='127.0.0.1',
        port=5000,
        debug=False,
        threaded=True
    )
