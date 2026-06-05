import json
import os
from datetime import datetime
from flask import Flask, render_template, request, jsonify

app = Flask(__name__)
DATA_FILE = os.path.join(os.path.dirname(__file__), 'data', 'records.json')

def load():
    if not os.path.exists(DATA_FILE):
        return []
    with open(DATA_FILE, 'r', encoding='utf-8') as f:
        return json.load(f)

def save(records):
    os.makedirs(os.path.dirname(DATA_FILE), exist_ok=True)
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(records, f, ensure_ascii=False, indent=2)

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/records', methods=['GET'])
def get_records():
    records = load()
    return jsonify(records)

@app.route('/api/records', methods=['POST'])
def add_record():
    data = request.get_json()
    data['id'] = int(datetime.now().timestamp() * 1000)
    records = load()
    records.append(data)
    save(records)
    return jsonify({'ok': True, 'id': data['id']})

@app.route('/api/records/<int:rid>', methods=['DELETE'])
def delete_record(rid):
    records = load()
    records = [r for r in records if r['id'] != rid]
    save(records)
    return jsonify({'ok': True})

@app.route('/api/pb', methods=['GET'])
def get_pb():
    records = load()
    if not records:
        return jsonify({})
    pb = {}
    for cat in ['strength', 'endurance', 'power']:
        items = [r for r in records if r.get('type') == cat]
        if not items:
            continue
        if cat == 'strength':
            for exercise in ['squat', 'bench']:
                vals = [r for r in items if r.get('exercise') == exercise]
                if vals:
                    best = max(vals, key=lambda x: x.get('value', 0))
                    pb[f'{exercise}_pb'] = {'value': best['value'], 'date': best['date']}
        elif cat == 'endurance':
            best_e = max(items, key=lambda x: x.get('value', 0))
            pb['endurance_pb'] = {'value': best_e['value'], 'date': best_e['date']}
        elif cat == 'power':
            for dist in ['10m', '15m', '5+10m']:
                vals = [r for r in items if r.get('distance') == dist]
                if vals:
                    best = min(vals, key=lambda x: x.get('value', 0))
                    pb[f'power_{dist}_pb'] = {'value': best['value'], 'date': best['date']}
    return jsonify(pb)

if __name__ == '__main__':
    app.run(debug=False, port=5000)
