import os
import re
import uuid
import tempfile
import shutil
from flask import Flask, Blueprint, render_template, request, jsonify, send_file
from analyzer import DataAnalyzer

app = Flask(__name__)
app.secret_key = os.environ.get('SESSION_SECRET', 'dev-secret-key-change-in-production')

BASE_PATH = os.environ.get('BASE_PATH', '/flask-app').rstrip('/')

RESULT_DIR = os.path.join(os.path.dirname(__file__), 'results')
os.makedirs(RESULT_DIR, exist_ok=True)

CATEGORIES = ['sap_prev', 'sap_curr', 'htx_pur_prev', 'htx_pur_curr',
               'htx_sal_prev', 'htx_sal_curr', 'ref_prev', 'ref_curr']

bp = Blueprint('main', __name__)


@bp.route('/')
@bp.route('')
def index():
    return render_template('index.html', base_path=BASE_PATH)


def classify_filename(filename, base_month, atype_keyword):
    """파일명을 보고 카테고리 목록을 반환합니다."""
    prev_month = base_month - 1 if base_month > 1 else 12

    def is_month_match(fname, m):
        found = re.findall(r'(\d+)월', fname)
        return any(int(mm) == m for mm in found)

    is_prev = is_month_match(filename, prev_month)
    is_curr = is_month_match(filename, base_month)
    fu = filename.upper()

    is_sap = 'SAP' in fu or 'ZUMM0280' in fu or 'ZCFI5230' in fu or 'ZCFI5200N' in fu
    if '매출' in atype_keyword and fu.startswith('Z'):
        is_sap = True

    is_htx = '홈택스 자료' in filename or '홈택스자료' in fu
    is_ref = '참고자료' in filename

    is_freight = '운송료' in atype_keyword
    is_product = '상품' in atype_keyword

    results = []

    if is_product:
        if 'ZUMM0280' in fu:
            if is_curr:
                results.append('sap_curr')
            elif is_prev:
                results.append('sap_prev')
        return results

    if is_freight:
        if not (is_prev or is_curr):
            return results
        if is_sap:
            if is_prev: results.append('sap_prev')
            if is_curr: results.append('sap_curr')
        elif is_ref:
            if is_prev: results.append('ref_prev')
            if is_curr: results.append('ref_curr')
        return results

    if not (is_prev or is_curr) and not is_ref:
        return results

    if is_sap:
        if is_prev: results.append('sap_prev')
        if is_curr: results.append('sap_curr')
    elif is_htx:
        if '매출' in filename:
            if is_prev: results.append('htx_sal_prev')
            if is_curr: results.append('htx_sal_curr')
        else:
            if is_prev: results.append('htx_pur_prev')
            if is_curr: results.append('htx_pur_curr')
    elif is_ref:
        if is_prev: results.append('ref_prev')
        if is_curr: results.append('ref_curr')
        if not is_prev and not is_curr:
            results.append('ref_curr')

    return results


@bp.route('/api/classify_filenames', methods=['POST'])
def classify_filenames():
    """파일명 목록을 받아 카테고리별로 분류하여 반환합니다."""
    data = request.json or {}
    filenames = data.get('filenames', [])
    try:
        month = int(data.get('month', 1))
    except (ValueError, TypeError):
        month = 1
    atype_raw = data.get('atype', '')
    atype_keyword = atype_raw.split('. ', 1)[-1].strip() if '. ' in atype_raw else atype_raw.strip()

    matches = {cat: [] for cat in CATEGORIES}
    for fname in filenames:
        cats = classify_filename(fname, month, atype_keyword)
        for cat in cats:
            if fname not in matches[cat]:
                matches[cat].append(fname)

    return jsonify({'success': True, 'matches': matches})


@bp.route('/api/run_analysis', methods=['POST'])
def run_analysis():
    """FormData로 전달된 파일들을 임시 저장 후 분석을 실행합니다."""
    atype = request.form.get('atype', '')
    base_month = request.form.get('baseMonth', 1)
    try:
        base_month = int(base_month)
    except (ValueError, TypeError):
        base_month = 1

    # 임시 디렉토리에 파일 저장
    tmp_dir = tempfile.mkdtemp(prefix='analysis_')
    try:
        file_paths = {cat: [] for cat in CATEGORIES}

        for cat in CATEGORIES:
            field_name = f'file_{cat}'
            files = request.files.getlist(field_name)
            for f in files:
                if not f.filename:
                    continue
                ext = os.path.splitext(f.filename)[1].lower()
                if ext not in ('.xls', '.xlsx', '.csv'):
                    continue
                cat_dir = os.path.join(tmp_dir, cat)
                os.makedirs(cat_dir, exist_ok=True)
                stored_name = f"{uuid.uuid4().hex}{ext}"
                save_path = os.path.join(cat_dir, stored_name)
                f.save(save_path)
                file_paths[cat].append(save_path)

        analyzer = DataAnalyzer(file_paths, base_month)

        if '기타비용' in atype:
            result_path = analyzer.run_other_expense(RESULT_DIR)
        elif '운송료' in atype:
            result_path = analyzer.run_freight(RESULT_DIR)
        elif 'KCl' in atype:
            result_path = analyzer.run_kcl(RESULT_DIR)
        elif 'LNG' in atype:
            result_path = analyzer.run_other_expense(RESULT_DIR, is_lng=True)
        elif '상품' in atype:
            result_path = analyzer.run_product(RESULT_DIR)
        elif '매출' in atype:
            result_path = analyzer.run_sales(RESULT_DIR)
        else:
            return jsonify({'success': False, 'message': f'{atype} 로직 미정의'})

        filename = os.path.basename(result_path)
        return jsonify({
            'success': True,
            'message': f'분석이 완료되었습니다. 결과 파일: {filename}',
            'downloadUrl': f'{BASE_PATH}/api/download/{filename}'
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'success': False, 'message': str(e)})
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


@bp.route('/api/download/<filename>', methods=['GET'])
def download_result(filename):
    safe_name = os.path.basename(filename)
    file_path = os.path.join(RESULT_DIR, safe_name)
    if not os.path.exists(file_path):
        return jsonify({'error': '파일을 찾을 수 없습니다.'}), 404
    return send_file(
        file_path,
        as_attachment=True,
        download_name=safe_name,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@bp.route('/api/check_hometax', methods=['POST'])
def check_hometax():
    """홈택스 파일 업로드 시 자동 진단"""
    import pandas as pd

    f = request.files.get('file')
    if not f:
        return jsonify({'success': False, 'error': '파일이 없습니다.'}), 400

    ext = os.path.splitext(f.filename)[1].lower()
    with tempfile.NamedTemporaryFile(suffix=ext, delete=False) as tmp:
        f.save(tmp.name)
        tmp_path = tmp.name

    try:
        try:
            df = pd.read_excel(tmp_path, engine='openpyxl', header=None)
        except Exception:
            try:
                df = pd.read_excel(tmp_path, engine='xlrd', header=None)
            except Exception:
                tables = pd.read_html(tmp_path, encoding='utf-8', header=None)
                df = tables[0]

        hdr_idx = None
        for i in range(min(20, len(df))):
            row_str = "".join([str(x) for x in df.iloc[i].values if pd.notna(x)])
            if '비고' in row_str or '상호' in row_str:
                hdr_idx = i
                break

        result = {
            'success': True,
            'filename': f.filename,
            'totalRows': 0,
            'nonEmptyRemarks': 0,
            'headerFound': hdr_idx is not None,
            'remarkSamples': [],
            'columns': []
        }

        if hdr_idx is not None:
            df.columns = df.iloc[hdr_idx]
            df = df.iloc[hdr_idx + 1:].reset_index(drop=True)

            cleaned_cols = [str(c).replace(' ', '').replace('\n', '') for c in df.columns]
            remark_idx = next((i for i, c in enumerate(cleaned_cols) if '비고' in c), -1)

            result['columns'] = [str(c) for c in df.columns.tolist()[:20]]
            result['totalRows'] = len(df)

            if remark_idx >= 0:
                col_name = df.columns[remark_idx]
                series = df[col_name].astype(str).str.strip()
                non_empty = series[(series != '') & (series.str.lower() != 'nan') & (series.str.lower() != 'none')]
                result['nonEmptyRemarks'] = len(non_empty)
                result['remarkSamples'] = non_empty.head(10).tolist()
        else:
            result['columns'] = [str(c) for c in df.columns.tolist()[:20]]
            result['totalRows'] = len(df)

        return jsonify(result)

    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500
    finally:
        try:
            os.unlink(tmp_path)
        except Exception:
            pass


app.register_blueprint(bp, url_prefix=BASE_PATH)


if __name__ == '__main__':
    port = int(os.environ.get('PORT', 5000))
    print(f"서버 시작: http://0.0.0.0:{port}{BASE_PATH}")
    app.run(host='0.0.0.0', port=port, debug=False)
