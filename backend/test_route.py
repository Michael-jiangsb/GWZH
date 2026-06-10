from flask import Flask, jsonify, send_from_directory
import os, sys

if getattr(sys, 'frozen', False):
    BASE_DIR = sys._MEIPASS
    FRONTEND_DIR = os.path.join(BASE_DIR, 'frontend')
    WORK_DIR = os.path.join(os.environ.get('TEMP', os.path.expanduser('~')), 'gw-formatter')
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    FRONTEND_DIR = os.path.join(BASE_DIR, '..', 'frontend')
    WORK_DIR = os.path.dirname(os.path.abspath(__file__))

os.makedirs(WORK_DIR, exist_ok=True)

app = Flask(__name__)

@app.after_request
def add_cors(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    return response

@app.route('/')
def index():
    return send_from_directory(FRONTEND_DIR, 'index.html')

@app.route('/<path:filename>')
def static_files(filename):
    filepath = os.path.join(FRONTEND_DIR, filename)
    if os.path.isfile(filepath):
        return send_from_directory(FRONTEND_DIR, filename)
    return jsonify({'error': 'Not found'}), 404

@app.route('/api/test')
def test():
    return jsonify({'ok': True})

@app.route('/api/defaults')
def defaults():
    return jsonify({'data': {'margin_top': 3.4}})

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5001, debug=False)
