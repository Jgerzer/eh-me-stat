"""
app.py  –  Flask Web-App für PS Meran Statistik
Kein Login nötig — jeder kann hochladen und die Statistik sehen.
"""
import os
import io
from datetime import date, datetime
from flask import Flask, request, jsonify, render_template, redirect, url_for

from parser import parse_year, CAT_COLORS, ALL_CATS

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'ps-meran-2024')

# ── Datenspeicher (In-Memory) ─────────────────────────────────────────────────
DB = {
    'stats_2025':  [],
    'stats_2026':  [],
    'last_updated': None,
    'cutoff_2026': None,
    'info':        '',
}


@app.route('/')
def index():
    return render_template('stats.html')


@app.route('/data')
def data():
    return jsonify({
        'stats_2025':   DB['stats_2025'],
        'stats_2026':   DB['stats_2026'],
        'last_updated': DB['last_updated'],
        'cutoff_2026':  DB['cutoff_2026'],
        'cat_colors':   CAT_COLORS,
        'all_cats':     ALL_CATS,
    })


@app.route('/upload', methods=['GET', 'POST'])
def upload():
    error = success = None

    if request.method == 'POST':
        if 'excel' not in request.files:
            error = 'Keine Datei ausgewählt.'
        else:
            f = request.files['excel']
            if not f.filename.endswith(('.xlsx', '.xlsm')):
                error = 'Bitte eine .xlsx Datei hochladen.'
            else:
                excel_bytes = f.read()
                today = date.today()
                try:
                    stats_25, info_25 = parse_year(excel_bytes, 2025,
                                                   cutoff_date=date(2025, 12, 31))
                    stats_26, info_26 = parse_year(excel_bytes, 2026,
                                                   cutoff_date=today)
                    DB['stats_2025']   = stats_25
                    DB['stats_2026']   = stats_26
                    DB['last_updated'] = datetime.now().strftime('%d.%m.%Y %H:%M')
                    DB['cutoff_2026']  = today.strftime('%d.%m.%Y')
                    DB['info']         = f"{info_25} | {info_26}"
                    success = f"✓ Erfolgreich aktualisiert! {DB['info']}"
                except Exception as e:
                    error = f'Fehler beim Verarbeiten: {str(e)}'

    return render_template('upload.html',
        error=error,
        success=success,
        last_updated=DB['last_updated'],
        info=DB['info'],
    )


if __name__ == '__main__':
    app.run(debug=True, port=5000)
