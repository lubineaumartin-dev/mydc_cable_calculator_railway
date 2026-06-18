# -*- coding: utf-8 -*-
"""
MyDC Cable Calculator - Web App
Flask backend qui reproduit exactement la logique du script Python local.
"""

import os
import math
import io
from collections import Counter
from flask import Flask, request, jsonify, send_file, render_template
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl import Workbook

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16 MB max


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/preview', methods=['POST'])
def preview():
    """Retourne les données du fichier Excel pour aperçu (JSON)."""
    if 'file' not in request.files:
        return jsonify({'error': 'Aucun fichier reçu'}), 400

    f = request.files['file']
    if not f.filename.endswith(('.xlsx', '.xlsm')):
        return jsonify({'error': 'Format invalide. Utilisez .xlsx ou .xlsm'}), 400

    try:
        content = f.read()
        wb = openpyxl.load_workbook(io.BytesIO(content))

        if 'Connexions' not in wb.sheetnames:
            return jsonify({'error': "Onglet 'Connexions' introuvable dans le fichier."}), 400

        ws = wb['Connexions']
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return jsonify({'error': "L'onglet Connexions est vide."}), 400

        headers = [str(h) if h is not None else '' for h in rows[0]]
        data = []
        for row in rows[1:21]:  # max 20 lignes pour l'aperçu
            data.append([str(v) if v is not None else '' for v in row])

        total_rows = len(rows) - 1
        return jsonify({'headers': headers, 'rows': data, 'total': total_rows})

    except Exception as e:
        return jsonify({'error': f'Erreur lecture fichier : {str(e)}'}), 500


@app.route('/api/debug', methods=['POST'])
def debug_file():
    """Analyse le fichier et retourne un diagnostic complet."""
    if 'file' not in request.files:
        return jsonify({'error': 'Aucun fichier reçu'}), 400
    f = request.files['file']
    try:
        content = f.read()
        wb = openpyxl.load_workbook(io.BytesIO(content))
        result = {
            'sheets': wb.sheetnames,
            'connexions_found': 'Connexions' in wb.sheetnames,
        }
        if 'Connexions' in wb.sheetnames:
            ws = wb['Connexions']
            rows = list(ws.iter_rows(values_only=True))
            headers = list(rows[0]) if rows else []
            headers_lower = [str(h).lower().strip() if h is not None else '' for h in headers]
            result['headers'] = headers
            result['headers_lower'] = headers_lower
            result['nb_rows'] = len(rows) - 1
            result['max_col'] = ws.max_column
            result['max_row'] = ws.max_row

            required = ['source_rack', 'dest_rack', 'source_u', 'dest_u', 'longueur']
            result['required_found'] = {r: (r in headers_lower) for r in required}
            result['col_positions'] = {h: (headers_lower.index(h) + 1) for h in headers_lower if h}

            # Premier exemple de ligne de données
            if len(rows) > 1:
                sample = {}
                for i, h in enumerate(headers):
                    if i < len(rows[1]):
                        sample[str(h)] = str(rows[1][i]) if rows[1][i] is not None else None
                result['sample_row_1'] = sample
            if len(rows) > 2:
                sample2 = {}
                for i, h in enumerate(headers):
                    if i < len(rows[2]):
                        sample2[str(h)] = str(rows[2][i]) if rows[2][i] is not None else None
                result['sample_row_2'] = sample2
        return jsonify(result)
    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'trace': traceback.format_exc()}), 500


@app.route('/api/calculate', methods=['POST'])
def calculate():
    """Reçoit le fichier + paramètres, effectue le calcul, renvoie le fichier modifié."""

    if 'file' not in request.files:
        return jsonify({'error': 'Aucun fichier reçu'}), 400

    f = request.files['file']
    if not f.filename.endswith(('.xlsx', '.xlsm')):
        return jsonify({'error': 'Format invalide'}), 400

    # Paramètres
    try:
        total_u = int(request.form.get('total_u', 47))
        largeur_baie = float(request.form.get('largeur_baie', 0.6))
        nb_baies = int(request.form.get('nb_baies', 2))
        hauteur_dessus = float(request.form.get('hauteur_dessus', 0.30))
        cables_str = request.form.get('cables', '1,2,3,5,7')
        cables = sorted([float(c.strip()) for c in cables_str.split(',') if c.strip()])
        if not cables:
            raise ValueError("Liste câbles vide")
    except Exception as e:
        return jsonify({'error': f'Paramètre invalide : {str(e)}'}), 400

    try:
        content = f.read()
        original_name = f.filename
        wb = openpyxl.load_workbook(io.BytesIO(content))

        result, logs, meta = traiter_fichier(wb, total_u, largeur_baie, nb_baies, hauteur_dessus, cables)
        if result is None:
            return jsonify({'error': logs}), 400

        # Sauvegarder dans un buffer mémoire
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)

        base = os.path.splitext(original_name)[0]
        output_name = f"{base}_corrigé.xlsx"

        import urllib.parse
        response = send_file(
            output,
            as_attachment=True,
            download_name=output_name,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response.headers['X-Logs'] = urllib.parse.quote(logs)
        response.headers['X-Meta'] = urllib.parse.quote(str(meta))
        return response

    except Exception as e:
        return jsonify({'error': f'Erreur traitement : {str(e)}'}), 500


@app.route('/api/create_template', methods=['GET'])
def create_template():
    """Génère et renvoie un fichier Excel modèle."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Connexions"
    headers = ["source_rack", "dest_rack", "source_u", "dest_u", "longueur", "type", "couleur",
               "source_label", "dest_label", "carte", "port", "carte_dest", "port_dest"]
    ws.append(headers)
    ws.append(["Rack01", "Rack02", 10, 20, "", "Cuivre", "Bleu", "", "", "Eth1", "P1", "Eth1", "P1"])
    ws.append(["Rack01", "Rack01", 5, 8, 0.5, "Fibre", "Jaune", "", "", "FC1", "A", "FC1", "A"])

    for col in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4F46E5")
        cell.alignment = Alignment(horizontal="center")

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name='export_mydc_modele.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


# ─── Logique métier ────────────────────────────────────────────────────────

def traiter_fichier(wb, total_u, largeur_baie, nb_baies, hauteur_dessus, cables):
    U_EN_M = 0.04445
    ONGLET_SOURCE = "Connexions"
    ONGLET_RECAP = "Récapitulatif"
    COL_CABLE_NAME = "Câble recommandé"
    COL_CABLE_LOWER = COL_CABLE_NAME.lower().strip()
    logs = []

    def distance_inter_baies(src_u, dst_u):
        hauteur_verticale = ((total_u - src_u) + (total_u - dst_u)) * U_EN_M
        horizontale = nb_baies * largeur_baie
        return round(hauteur_verticale + horizontale + hauteur_dessus, 2)

    def cable_recommande(dist_m):
        if dist_m is None:
            return None
        for long in cables:
            if dist_m <= long:
                val = int(long) if long == int(long) else long
                return f"{val}m"
        val = max(cables)
        val = int(val) if val == int(val) else val
        return f"{val}m"

    def cell_str(val):
        if val is None:
            return ""
        return str(val).strip()

    if ONGLET_SOURCE not in wb.sheetnames:
        return None, f"Onglet '{ONGLET_SOURCE}' introuvable.", {}

    ws = wb[ONGLET_SOURCE]

    def reload_headers():
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return [], []
        h = list(rows[0])
        hl = [str(x).lower().strip() if x is not None else "" for x in h]
        return h, hl

    headers, headers_lower = reload_headers()
    if not headers:
        return None, "L'onglet est vide.", {}

    # ── Étape 1 : positions des colonnes directement depuis les headers lus ──
    def find_col(name):
        n = name.lower().strip()
        try:
            return headers_lower.index(n) + 1   # 1-indexé
        except ValueError:
            return None

    required = ['source_rack', 'dest_rack', 'source_u', 'dest_u', 'longueur']
    for req in required:
        if find_col(req) is None:
            return None, f"Colonne '{req}' manquante.", {}

    C_SRC_RACK = find_col('source_rack')
    C_DST_RACK = find_col('dest_rack')
    C_SRC_U    = find_col('source_u')
    C_DST_U    = find_col('dest_u')
    C_LONGUEUR = find_col('longueur')
    C_CARTE      = find_col('carte')
    C_PORT       = find_col('port')
    C_CARTE_DEST = find_col('carte_dest')
    C_PORT_DEST  = find_col('port_dest')

    # ── Étape 2 : insérer "Câble recommandé" juste après "longueur" ──
    C_CABLE = find_col(COL_CABLE_NAME)
    if C_CABLE is None:
        # Insérer une colonne vide juste après "longueur"
        insert_at = C_LONGUEUR + 1
        ws.insert_cols(insert_at, 1)
        ws.cell(row=1, column=insert_at).value = COL_CABLE_NAME
        # Recharger les positions (tout a décalé)
        headers, headers_lower = reload_headers()
        C_CABLE = insert_at
    else:
        # Déjà présente : vider et réutiliser
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=C_CABLE).value = None
        headers, headers_lower = reload_headers()

    # Recharger toutes les positions après décalage éventuel
    C_SRC_RACK   = find_col('source_rack')
    C_DST_RACK   = find_col('dest_rack')
    C_SRC_U      = find_col('source_u')
    C_DST_U      = find_col('dest_u')
    C_LONGUEUR   = find_col('longueur')
    C_CARTE      = find_col('carte')
    C_PORT       = find_col('port')
    C_CARTE_DEST = find_col('carte_dest')
    C_PORT_DEST  = find_col('port_dest')
    C_CABLE      = find_col(COL_CABLE_NAME)

    # ── Étape 3 : source_label et dest_label (à la fin, pas d'insert) ──
    next_col = ws.max_column + 1

    C_SRC_LABEL = find_col('source_label')
    if C_SRC_LABEL is None:
        ws.cell(row=1, column=next_col).value = 'source_label'
        C_SRC_LABEL = next_col
        next_col += 1

    C_DST_LABEL = find_col('dest_label')
    if C_DST_LABEL is None:
        ws.cell(row=1, column=next_col).value = 'dest_label'
        C_DST_LABEL = next_col
        next_col += 1

    print(f"[DEBUG] C_LONGUEUR={C_LONGUEUR} C_CABLE={C_CABLE} C_SRC_RACK={C_SRC_RACK} "
          f"C_DST_RACK={C_DST_RACK} C_SRC_U={C_SRC_U} C_DST_U={C_DST_U} "
          f"C_CARTE={C_CARTE} C_PORT={C_PORT} C_SRC_LABEL={C_SRC_LABEL} C_DST_LABEL={C_DST_LABEL}")

    # ── Étape 6 : parcourir les lignes ──
    nb_intra = nb_inter = 0

    for row_idx in range(2, ws.max_row + 1):
        src_rack       = ws.cell(row=row_idx, column=C_SRC_RACK).value
        dst_rack       = ws.cell(row=row_idx, column=C_DST_RACK).value
        src_u_val      = ws.cell(row=row_idx, column=C_SRC_U).value
        dst_u_val      = ws.cell(row=row_idx, column=C_DST_U).value
        longueur_actuelle = ws.cell(row=row_idx, column=C_LONGUEUR).value

        dist = None
        recommandation = None

        if src_rack and dst_rack and src_u_val is not None and dst_u_val is not None:
            try:
                src_u = float(src_u_val)
                dst_u = float(dst_u_val)

                if str(src_rack).strip() == str(dst_rack).strip():
                    # intra-baie : on garde la longueur existante en la convertissant en float
                    try:
                        dist = float(longueur_actuelle) if longueur_actuelle is not None else 0.0
                    except (ValueError, TypeError):
                        dist = 0.0
                    nb_intra += 1
                else:
                    dist = distance_inter_baies(src_u, dst_u)
                    nb_inter += 1
                    ws.cell(row=row_idx, column=C_LONGUEUR).value = dist

                recommandation = cable_recommande(dist)
            except (ValueError, TypeError):
                pass

        if recommandation is not None:
            ws.cell(row=row_idx, column=C_CABLE).value = recommandation

        # Étiquettes : =CONCATENER(DROITE(source_rack;3);" ";"U";source_u;" ";carte;" ";port)
        if src_rack and src_u_val is not None:
            try:
                src_rack_s = str(src_rack)
                rack_num = src_rack_s.split('|')[-1] if '|' in src_rack_s else src_rack_s[-3:]
                src_u_int = int(float(src_u_val))
                carte = cell_str(ws.cell(row=row_idx, column=C_CARTE).value if C_CARTE else None)
                port  = cell_str(ws.cell(row=row_idx, column=C_PORT).value  if C_PORT  else None)
                parts = [rack_num, f"U{src_u_int}"] + ([carte] if carte else []) + ([port] if port else [])
                src_label = " ".join(parts)
                if C_SRC_LABEL:
                    ws.cell(row=row_idx, column=C_SRC_LABEL).value = src_label
            except Exception:
                pass

        if dst_rack and dst_u_val is not None:
            try:
                dst_rack_s = str(dst_rack)
                rack_num_d = dst_rack_s.split('|')[-1] if '|' in dst_rack_s else dst_rack_s[-3:]
                dst_u_int = int(float(dst_u_val))
                carte_d = cell_str(ws.cell(row=row_idx, column=C_CARTE_DEST).value if C_CARTE_DEST else None)
                port_d  = cell_str(ws.cell(row=row_idx, column=C_PORT_DEST).value  if C_PORT_DEST  else None)
                parts_d = [rack_num_d, f"U{dst_u_int}"] + ([carte_d] if carte_d else []) + ([port_d] if port_d else [])
                dst_label = " ".join(parts_d)
                if C_DST_LABEL:
                    ws.cell(row=row_idx, column=C_DST_LABEL).value = dst_label
            except Exception:
                pass

    logs.append(f"{nb_intra} connexions intra-baie (longueur conservée)")
    logs.append(f"{nb_inter} connexions inter-baies (longueur recalculée)")
    logs.append(f"source_label remplie (col {C_SRC_LABEL})")
    logs.append(f"dest_label remplie (col {C_DST_LABEL})")
    logs.append(f"Câble recommandé ajouté (col {C_CABLE})")

    # ── Étape 7 : Récapitulatif ──
    all_rows = list(ws.iter_rows(values_only=True))
    h2 = list(all_rows[0])
    data2 = [dict(zip(h2, r)) for r in all_rows[1:]]

    if ONGLET_RECAP in wb.sheetnames:
        del wb[ONGLET_RECAP]
    ws_recap = wb.create_sheet(ONGLET_RECAP)

    counter = Counter()
    for r in data2:
        # Recherche insensible à la casse pour type, couleur et câble
        t = next((v for k, v in r.items() if k and str(k).lower().strip() == 'type'), '—') or '—'
        c = next((v for k, v in r.items() if k and str(k).lower().strip() == 'couleur'), '—') or '—'
        cable_val = next((v for k, v in r.items() if k and str(k).lower().strip() == COL_CABLE_LOWER), None)
        l = str(cable_val) if cable_val else None
        if l:
            counter[(str(t), str(c), l)] += 1

    h_font = Font(bold=True, color='FFFFFF')
    h_fill = PatternFill('solid', fgColor='4F46E5')
    t_font = Font(bold=True)
    t_fill = PatternFill('solid', fgColor='E0E7FF')
    center = Alignment(horizontal='center')

    titres = ['Type', 'Couleur', 'Longueur', 'Quantité', 'Qté +10%']
    for col_i, titre in enumerate(titres, 1):
        cell = ws_recap.cell(row=1, column=col_i, value=titre)
        cell.font = h_font
        cell.fill = h_fill
        cell.alignment = center

    for i, ((t, c, l), n) in enumerate(sorted(counter.items()), start=2):
        ws_recap.cell(row=i, column=1, value=t)
        ws_recap.cell(row=i, column=2, value=c)
        ws_recap.cell(row=i, column=3, value=l).alignment = center
        ws_recap.cell(row=i, column=4, value=n).alignment = center
        ws_recap.cell(row=i, column=5, value=math.ceil(n * 1.1)).alignment = center

    total_row = len(counter) + 2
    total_qte = sum(counter.values())
    total_qte_10 = math.ceil(total_qte * 1.1)
    ws_recap.cell(row=total_row, column=1, value='TOTAL').font = t_font
    ws_recap.cell(row=total_row, column=4, value=total_qte).font = t_font
    ws_recap.cell(row=total_row, column=5, value=total_qte_10).font = t_font
    for col_i in range(1, 6):
        ws_recap.cell(row=total_row, column=col_i).fill = t_fill

    for col_letter, w in zip(['A', 'B', 'C', 'D', 'E'], [22, 12, 12, 10, 10]):
        ws_recap.column_dimensions[col_letter].width = w

    meta = {
        'nb_intra': nb_intra,
        'nb_inter': nb_inter,
        'col_source_label': C_SRC_LABEL,
        'col_dest_label': C_DST_LABEL,
        'col_cable': C_CABLE,
        'col_longueur': C_LONGUEUR,
    }
    return True, '\n'.join(logs), meta


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    app.run(host='0.0.0.0', port=port, debug=False)
