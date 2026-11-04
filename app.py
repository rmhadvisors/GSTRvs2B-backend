"""
app.py

Flask application entry point for the GST Reconciliation backend.
Run with:  python app.py   (dev server on http://localhost:5000)
"""

from flask import Flask
from flask_cors import CORS

from routes.reconcile import reconcile_bp


def create_app():
    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB upload cap

    CORS(app)  # allow the React dev server to call this API

    app.register_blueprint(reconcile_bp)

    return app


app = create_app()

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5001)
