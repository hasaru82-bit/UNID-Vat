import os
import pandas as pd
import math
import unicodedata
import re
from openpyxl.styles import Alignment, PatternFill, Border, Side, Font
from openpyxl.utils import get_column_letter


class DataAnalyzer:
    def __init__(self, file_paths, base_month):
        self.file_paths = file_paths
        try:
            self.base_month = int(base_month)
        except:
            self.base_month = 1
        self.prev_month = self.base_month - 1 if self.base_month > 1 else 12

    def read_and_combine(self, file_list, month_label):
        df_list = []
        for f in file_list:
            try:
                if f.lower().endswith('.csv'):
                    try:
                        df = pd.read_csv(f, encoding='utf-8', header=None)
                    except UnicodeDecodeError:
                        df = pd.read_csv(f, encoding='cp949', header=None)
                else:
                    try:
                        df = pd.read_excel(f, header=None, engine="openpyxl")
                    except ValueError as ve:
                        if "Excel file format cannot be determined" in str(ve) or "html" in str(ve).lower():
                            try:
                                tables = pd.read_html(f, encoding='utf-8', header=None)
                                df = tables[0]
                            except Exception:
                                tables = pd.read_html(f, encoding='cp949', header=None)
                                df = tables[0]
                        else:
                            raise ve

                header_idx = 0
                for idx, row in df.iterrows():
                    row_str = "".join([str(x).replace(" ", "").replace("\n", "") for x in row.values if pd.notna(x)])
                    if ('상호' in row_str or '법인명' in row_str or '거래처' in row_str or '공급자' in row_str) and \
                       ('세액' in row_str or '금액' in row_str or '합계' in row_str or '단가' in row_str) and \
                       ('사업자' in row_str or '등록번호' in row_str or '일자' in row_str or '품목' in row_str):
                        header_idx = idx
                        break

                raw_cols = df.iloc[header_idx].values
                new_cols = []
                col_counts = {}
                for c in raw_cols:
                    c_str = str(c).strip() if pd.notna(c) else "빈칸"
                    if c_str in col_counts:
                        col_counts[c_str] += 1
                        new_cols.append(f"{c_str}_{col_counts[c_str]}")
                    else:
                        col_counts[c_str] = 0
                        new_cols.append(c_str)

                df.columns = new_cols
                df = df.iloc[header_idx+1:].reset_index(drop=True)
                if month_label:
                    df.insert(0, '월별', month_label)
                df_list.append(df)
            except Exception as e:
                raise Exception(f"파일을 읽는 중 에러가 발생했습니다.\n파일: {os.path.basename(f)}\n내용: {str(e)}")

        return pd.concat(df_list, ignore_index=True) if df_list else pd.DataFrame()

    def read_single_file(self, f):
        df = self.read_and_combine([f], None)
        return df

    def normalize_company(self, text):
        if pd.isna(text):
            return ""
        s = unicodedata.normalize('NFKC', str(text))
        s = re.sub(r'\(주\)|\[주\]|㈜|주식회사|유한회사', '', s)
        s = re.sub(r'\(|\)', '', s)
        return s.replace(' ', '').strip()

    def run_other_expense(self, out_dir, is_lng=False):
        df_pur_prev = self.read_and_combine(self.file_paths.get('htx_pur_prev', []), '전월')
        df_pur_curr = self.read_and_combine(self.file_paths.get('htx_pur_curr', []), '당월')
        df_pur = pd.concat([df_pur_prev, df_pur_curr], ignore_index=True)

        df_sal_prev = self.read_and_combine(self.file_paths.get('htx_sal_prev', []), '전월')
        df_sal_curr = self.read_and_combine(self.file_paths.get('htx_sal_curr', []), '당월')
        df_sal = pd.concat([df_sal_prev, df_sal_curr], ignore_index=True)

        pur_path = os.path.join(out_dir, '홈택스_매입_통합.xlsx')
        df_pur.to_excel(pur_path, engine="openpyxl", index=False)
        sal_path = os.path.join(out_dir, '홈택스_매출_통합.xlsx')
        df_sal.to_excel(sal_path, engine="openpyxl", index=False)

        if df_pur.empty:
            raise Exception("분석할 홈택스 매입 자료가 부족합니다.")

        df_cols_cleaned = {c: str(c).replace(' ', '').replace('\n', '').replace('\r', '') for c in df_pur.columns}
        company_col = None
        biz_no_col = None
        tax_col = None
        for orig, norm in df_cols_cleaned.items():
            if not company_col and ('상호' in norm or '법인명' in norm or '공급자' in norm):
                if '상호' in norm or '법인명' in norm: company_col = orig
            if not biz_no_col and ('사업자' in norm or '등록번호' in norm):
                biz_no_col = orig
            if not tax_col and (norm == '세액' or norm == '부가세' or norm == '부가세액' or norm == '합계세액' or '세액' in norm):
                tax_col = orig

        if not all([company_col, biz_no_col, tax_col]):
            missing = ", ".join([name for name, col in zip(["상호", "사업자등록번호", "세액"], [company_col, biz_no_col, tax_col]) if not col])
            raise Exception(f"홈택스 매입 자료 필수 컬럼 누락: {missing}")

        df_pur[biz_no_col] = df_pur[biz_no_col].astype(str).str.replace('-', '', regex=False)
        df_pur[tax_col] = pd.to_numeric(df_pur[tax_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0) / 1000

        exclude_list = [
            '신일피엔에스주식회사', '부산세관', '(주)한진', '동원로엑스(주)', '삼덕목재',
            '해성특수(주)', '울산세관', '인천공항세관', '주식회사 인트란스로지스틱',
            '(주)성은글로벌', '(주)부평포장', '(주)화진',
            '롯데정밀화학(주)', '에프투엘 주식회사', '극동상운(주)', '주식회사 우주', '주식회사 크로바케미칼',
            '정화폴리테크공업(주)', '(주)경동도시가스', '주식회사 한주', '한화솔루션㈜울산1', '(주)성림산업'
        ]
        exclude_norm = [self.normalize_company(c) for c in exclude_list]
        df_pur = df_pur[~df_pur[company_col].apply(self.normalize_company).isin(exclude_norm)]

        pivot_htx = df_pur.pivot_table(index=[company_col, biz_no_col], columns='월별', values=tax_col, aggfunc='sum', fill_value=0).reset_index()
        for m in ['전월', '당월']:
            if m not in pivot_htx.columns:
                pivot_htx[m] = 0

        pivot_htx['차액(당월-전월)'] = pivot_htx['당월'] - pivot_htx['전월']
        pivot_htx_sorted = pivot_htx.sort_values(by='차액(당월-전월)', ascending=False)
        top_30 = pivot_htx_sorted.head(30)
        bottom_30 = pivot_htx_sorted.tail(30)
        target_60 = pd.concat([top_30, bottom_30]).drop_duplicates(subset=[company_col, biz_no_col])

        df_ref_prev = self.read_and_combine(self.file_paths.get('ref_prev', []), '전월')
        df_ref_curr = self.read_and_combine(self.file_paths.get('ref_curr', []), '당월')
        df_ref = pd.concat([df_ref_prev, df_ref_curr], ignore_index=True)

        pivot_ref = pd.DataFrame()
        if not df_ref.empty:
            ref_path = os.path.join(out_dir, '수선비_참고자료_통합.xlsx')
            df_ref.to_excel(ref_path, engine="openpyxl", index=False)
            ref_com_col = next((c for c in df_ref.columns if '거래처' in c or '상호' in c), None)
            ref_amt_col = next((c for c in df_ref.columns if '금액' in c or '세액' in c or '공급가액' in c), None)
            ref_remark_col = next((c for c in df_ref.columns if '적요' in c or '내역' in c or '품목' in c), None)

            if ref_com_col and ref_amt_col:
                df_ref[ref_amt_col] = pd.to_numeric(df_ref[ref_amt_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0) / 1000
                pivot_ref = df_ref.pivot_table(index=ref_com_col, columns='월별', values=ref_amt_col, aggfunc='sum', fill_value=0).reset_index()
                for m in ['전월', '당월']:
                    if m not in pivot_ref.columns: pivot_ref[m] = 0
                pivot_ref['차액(당월-전월)'] = pivot_ref['당월'] - pivot_ref['전월']

                if ref_remark_col:
                    ref_remark_pivot = df_ref.pivot_table(index=[ref_com_col, ref_remark_col], columns='월별', values=ref_amt_col, aggfunc='sum', fill_value=0).reset_index()
                    for m in ['전월', '당월']:
                        if m not in ref_remark_pivot.columns: ref_remark_pivot[m] = 0
                    ref_remark_pivot['차액'] = ref_remark_pivot['당월'] - ref_remark_pivot['전월']

                    idx = ref_remark_pivot.groupby(ref_com_col)['차액'].apply(lambda x: x.abs().idxmax())
                    best_remarks = ref_remark_pivot.loc[idx, [ref_com_col, ref_remark_col]]
                    pivot_ref = pd.merge(pivot_ref, best_remarks, on=ref_com_col, how='left')

                    best_remarks['_norm_com'] = best_remarks[ref_com_col].apply(self.normalize_company)
                    remark_dict = best_remarks.drop_duplicates(subset=['_norm_com']).set_index('_norm_com')[ref_remark_col].to_dict()
                    target_60['_norm_com'] = target_60[company_col].apply(self.normalize_company)
                    target_60['참고_관련적요'] = target_60['_norm_com'].map(remark_dict)

                    target_60.drop(columns=['_norm_com'], inplace=True)
                    best_remarks.drop(columns=['_norm_com'], inplace=True)

        sap_prev_files = [f for f in self.file_paths.get('sap_prev', []) if 'ZUMM0260' in os.path.basename(f).upper()]
        sap_curr_files = [f for f in self.file_paths.get('sap_curr', []) if 'ZUMM0260' in os.path.basename(f).upper()]

        df_sap_prev = self.read_and_combine(sap_prev_files, '전월')
        df_sap_curr = self.read_and_combine(sap_curr_files, '당월')
        df_sap = pd.concat([df_sap_prev, df_sap_curr], ignore_index=True)
        if not df_sap.empty:
            df_sap.to_excel(os.path.join(out_dir, 'SAP_자료_통합.xlsx'), engine="openpyxl", index=False)

        def get_sap_mapping(df_temp_sap):
            mapping = {}
            if df_temp_sap.empty: return mapping
            sap_cols_cleaned = {c: str(c).replace(' ', '').replace('\n', '').replace('\r', '') for c in df_temp_sap.columns}

            sap_comp_col = next((orig for orig, norm in sap_cols_cleaned.items() if '발주처명' in norm), None)
            if not sap_comp_col:
                sap_comp_col = next((orig for orig, norm in sap_cols_cleaned.items() if '공급업체명' in norm), None)
            if not sap_comp_col:
                sap_comp_col = next((orig for orig, norm in sap_cols_cleaned.items() if '송장업체명' in norm), None)
            if not sap_comp_col:
                sap_comp_col = next((orig for orig, norm in sap_cols_cleaned.items() if '업체명' in norm and '명' in norm), None)

            sap_mat_col = next((orig for orig, norm in sap_cols_cleaned.items() if '내역' in norm), None)
            if not sap_mat_col:
                sap_mat_col = next((orig for orig, norm in sap_cols_cleaned.items() if '자재명' in norm or '자재내역' in norm), None)
            if not sap_mat_col:
                sap_mat_col = next((orig for orig, norm in sap_cols_cleaned.items() if ('자재' in norm and '코드' not in norm) or '품목' in norm), None)

            if sap_comp_col and sap_mat_col:
                df_temp_sap = df_temp_sap.copy()
                df_temp_sap['_clean_comp'] = df_temp_sap[sap_comp_col].apply(self.normalize_company)
                df_sap_valid = df_temp_sap.dropna(subset=[sap_mat_col])
                for idx, row in df_sap_valid.iterrows():
                    key = str(row['_clean_comp'])
                    if key and key not in mapping:
                        mapping[key] = row[sap_mat_col]
            return mapping

        sap_curr_mapping = get_sap_mapping(df_sap_curr)
        sap_prev_mapping = get_sap_mapping(df_sap_prev)

        if '참고_관련적요' not in target_60.columns:
            target_60['참고_관련적요'] = None

        def fill_remark(row):
            remark = row.get('참고_관련적요')
            if pd.isna(remark) or str(remark).strip() == '' or str(remark).strip().lower() == 'nan':
                comp_key = self.normalize_company(row[company_col])
                diff = row.get('차액(당월-전월)', 0)
                if diff > 0:
                    if comp_key in sap_curr_mapping: return sap_curr_mapping[comp_key]
                elif diff < 0:
                    if comp_key in sap_prev_mapping: return sap_prev_mapping[comp_key]
                else:
                    if comp_key in sap_curr_mapping: return sap_curr_mapping[comp_key]
                    elif comp_key in sap_prev_mapping: return sap_prev_mapping[comp_key]
            return remark

        target_60['참고_관련적요'] = target_60.apply(fill_remark, axis=1)

        if is_lng:
            if not df_ref.empty:
                tot_col = next((c for c in df_ref.columns if '합계' in c), None)
                if not tot_col: tot_col = next((c for c in df_ref.columns if '금액' in c or '공급가액' in c), None)

                vat_col = next((c for c in df_ref.columns if '부가세' in c or '세액' in c or 'VAT' in str(c).upper()), None)

                if tot_col:
                    if not vat_col:
                        vat_col = '부가세'

                    df_ref[tot_col] = pd.to_numeric(df_ref[tot_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
                    df_ref[vat_col] = df_ref[tot_col] * 0.1

                cols = list(df_ref.columns)
                if tot_col and vat_col in cols:
                    cols.remove(vat_col)
                    tot_idx = cols.index(tot_col)
                    cols.insert(tot_idx + 1, vat_col)

                qty_diff_col = next((c for c in cols if '수량차' in c), None)
                price_diff_col = next((c for c in cols if '단가차' in c), None)

                if qty_diff_col and price_diff_col:
                    q_idx = cols.index(qty_diff_col)
                    p_idx = cols.index(price_diff_col)
                    if p_idx < q_idx:
                        cols[p_idx], cols[q_idx] = cols[q_idx], cols[p_idx]

                if '월별' in cols:
                    cols.remove('월별')

                df_ref = df_ref[cols]

            result_path = os.path.join(out_dir, '분석결과_LNG.xlsx')
            if not df_ref.empty:
                with pd.ExcelWriter(result_path, engine='openpyxl') as writer:
                    df_ref.to_excel(writer, sheet_name='LNG 분석결과', index=False)
                    worksheet = writer.sheets['LNG 분석결과']

                    for row_idx in range(2, worksheet.max_row + 1):
                        for col_idx in range(7, min(14, worksheet.max_column + 1)):
                            cell = worksheet.cell(row=row_idx, column=col_idx)
                            if isinstance(cell.value, (int, float)):
                                cell.number_format = '#,##0'
            else:
                pd.DataFrame({'메시지': ['참고자료가 없습니다.']}).to_excel(result_path, index=False)
            return result_path

        result_path = os.path.join(out_dir, '분석결과_기타비용.xlsx')
        with pd.ExcelWriter(result_path, engine="openpyxl") as writer:
            target_60.to_excel(writer, sheet_name='차액_초대형_및_초소형_60개', index=False)
            pivot_htx.to_excel(writer, sheet_name='기타비용_전체목록', index=False)
            if not pivot_ref.empty:
                pivot_ref.to_excel(writer, sheet_name='수선비_요약_및_적요', index=False)

            for sheet_name in writer.sheets:
                ws = writer.sheets[sheet_name]
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        if isinstance(cell.value, (int, float)):
                            cell.number_format = '#,##0'

        return result_path

    def run_freight(self, out_dir):
        prev_label = "전월"
        curr_label = "당월"

        sap_curr_files = self.file_paths.get('sap_curr', [])
        sap_prev_files = self.file_paths.get('sap_prev', [])
        ref_curr_files = self.file_paths.get('ref_curr', [])
        ref_prev_files = self.file_paths.get('ref_prev', [])

        if not sap_curr_files:
            raise Exception("SAP 당월 파일이 없습니다. SAP_ZCLE0060 당월 파일을 업로드하세요.")

        mapping_curr_file = next(
            (f for f in ref_curr_files if '참고자료' in os.path.basename(f) and '매핑표' in os.path.basename(f)),
            None
        )
        if not mapping_curr_file and ref_curr_files:
            mapping_curr_file = ref_curr_files[0]
        if not mapping_curr_file:
            raise Exception(f"참고자료_매핑표 당월({self.base_month}월) 파일이 필요합니다.")

        try:
            df_map_curr = pd.read_excel(mapping_curr_file, header=0, engine="openpyxl")
        except Exception as e:
            raise Exception(f"당월 매핑표 읽기 실패: {os.path.basename(mapping_curr_file)} ({e})")

        map_code_col = next((c for c in df_map_curr.columns if '코드' in str(c)), None)
        map_prod_col = next((c for c in df_map_curr.columns if '제품군' in str(c)), None)
        map_sub_col = next((c for c in df_map_curr.columns if '보조키워드' in str(c)), None)
        if not map_code_col or not map_prod_col:
            raise Exception(f"매핑표에 필수 컬럼 누락(코드, 제품군): {os.path.basename(mapping_curr_file)}")

        mapping_prev_file = next(
            (f for f in ref_prev_files if '참고자료' in os.path.basename(f) and '매핑표' in os.path.basename(f)),
            None
        )
        if mapping_prev_file:
            try:
                df_map_prev = pd.read_excel(mapping_prev_file, header=0, engine="openpyxl")
            except Exception:
                df_map_prev = df_map_curr.copy()
        else:
            df_map_prev = df_map_curr.copy()

        def clean_col(c):
            return str(c).replace(' ', '').replace('\n', '').replace('\r', '')

        def find_col(df, *aliases):
            cleaned = {c: clean_col(c) for c in df.columns}
            for alias in aliases:
                found = next((orig for orig, norm in cleaned.items() if alias in norm), None)
                if found:
                    return found
            return None

        def get_prod_group(mat_val, mat_name_val, df_map):
            s = str(mat_val).strip()
            if len(s) < 4:
                return '이외'
            code_val = s[2:4].zfill(2)
            match_rows = df_map[df_map[map_code_col].astype(str).str.zfill(2) == code_val]
            if match_rows.empty:
                return '이외'
            if len(match_rows) == 1:
                return match_rows.iloc[0][map_prod_col]
            target_text = f"{mat_name_val} {s}"
            for _, mrow in match_rows.iterrows():
                sub_kw = str(mrow.get(map_sub_col, '')) if map_sub_col else ''
                if sub_kw and sub_kw.lower() != 'nan':
                    kws = [k.strip() for k in sub_kw.split(',')]
                    if any(k and k in target_text for k in kws):
                        return mrow[map_prod_col]
            for _, mrow in match_rows.iterrows():
                sub_kw = str(mrow.get(map_sub_col, '')) if map_sub_col else ''
                if not sub_kw or sub_kw.lower() == 'nan':
                    return mrow[map_prod_col]
            return match_rows.iloc[0][map_prod_col]

        processed_dfs = []

        def process_sap_file(sap_file, month_label, df_map):
            try:
                df_sap = pd.read_excel(sap_file, header=0, engine="openpyxl")
            except Exception as e:
                raise Exception(f"SAP 파일 읽기 실패: {os.path.basename(sap_file)} ({e})")

            mat_col = find_col(df_sap, '자재')
            qty_col = find_col(df_sap, '수량')
            cost_col = find_col(df_sap, '최종운송비', '최종 운송비', '운송비')
            curr_col = find_col(df_sap, '통화')
            car_col = find_col(df_sap, '배차번호', '운송문서', '배송문서번호')
            mname_col = find_col(df_sap, '자재명', '자재내역')

            missing = []
            if not mat_col: missing.append('자재')
            if not qty_col: missing.append('수량')
            if not cost_col: missing.append('최종운송비')
            if missing:
                raise Exception(f"SAP 파일 필수 컬럼 누락({', '.join(missing)}): {os.path.basename(sap_file)}")

            def _get_group(row):
                mat_v = row.get(mat_col, '')
                name_v = row.get(mname_col, '') if mname_col else ''
                return get_prod_group(mat_v, name_v, df_map)

            df_sap['제품군'] = df_sap.apply(_get_group, axis=1)
            cols = ['제품군'] + [c for c in df_sap.columns if c != '제품군']
            df_sap = df_sap[cols]

            df_sap[cost_col] = pd.to_numeric(df_sap[cost_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
            df_sap[qty_col] = pd.to_numeric(df_sap[qty_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)

            df_sap['월별'] = month_label
            return df_sap, cost_col, qty_col, curr_col, car_col

        for f in sap_curr_files:
            df_s, cost_col, qty_col, curr_col, car_col = process_sap_file(f, '당월', df_map_curr)
            processed_dfs.append(df_s)

        if sap_prev_files:
            for f in sap_prev_files:
                df_s, cost_col, qty_col, curr_col, car_col = process_sap_file(f, '전월', df_map_prev)
                processed_dfs.append(df_s)

        df_all = pd.concat(processed_dfs, ignore_index=True)

        FIXED_GROUPS = ['KOH 45%,48%', 'HCL 35%', 'LIQ-CL2', 'KOH 90%,95%', 'K2CO3_G,P', '이외']

        if curr_col:
            df_krw = df_all[df_all[curr_col].astype(str).str.upper().str.contains('KRW', na=False)].copy()
        else:
            df_krw = df_all.copy()

        def normalize_group(g):
            g = str(g).strip()
            if g in ('K2CO3_G', 'K2CO3_P'): return 'K2CO3_G,P'
            if g in ('KOH45%,48%', 'KOH 45%,48%'): return 'KOH 45%,48%'
            if g in ('KOH90%,95%', 'KOH 90%,95%'): return 'KOH 90%,95%'
            if g in ('HCL35%', 'HCL 35%'): return 'HCL 35%'
            if g in ('상품', ''): return '이외'
            return g

        df_krw['제품군'] = df_krw['제품군'].apply(normalize_group)

        def calc_row(df_m, label):
            row = {'귀속시기': label}
            total_amt = df_m[cost_col].sum()
            sum_of_others = 0
            for g in FIXED_GROUPS:
                if g != '이외':
                    df_g = df_m[df_m['제품군'] == g]
                    amt = df_g[cost_col].sum()
                    qty = df_g[df_g[cost_col] != 0][qty_col].sum()
                    sum_of_others += amt
                    row[f"{g}_수량"] = qty
                    row[f"{g}_금액"] = amt
            row['이외_금액'] = total_amt - sum_of_others
            row['운송료 합계_금액'] = total_amt
            row['부가세(천원)_금액'] = round((total_amt * 0.1) / 1000)
            return row

        df_curr_data = df_krw[df_krw['월별'] == '당월']
        df_prev_data = df_krw[df_krw['월별'] == '전월'] if '전월' in df_krw['월별'].values else pd.DataFrame(columns=df_krw.columns)

        row_curr = calc_row(df_curr_data, curr_label)
        row_prev = calc_row(df_prev_data if not df_prev_data.empty else df_curr_data.iloc[0:0], prev_label)

        if df_prev_data.empty:
            for k in row_prev:
                if k != '귀속시기':
                    row_prev[k] = 0

        row_inc = {'귀속시기': '증감'}
        for k in row_curr:
            if k != '귀속시기':
                row_inc[k] = row_curr[k] - row_prev.get(k, 0)

        row_vat = {'귀속시기': '부가세증감'}
        for k in row_curr:
            if k == '귀속시기': continue
            if k.endswith('_금액') and k != '부가세(천원)_금액':
                row_vat[k] = round((row_inc[k] * 0.1) / 1000)
            elif k == '부가세(천원)_금액':
                row_vat[k] = round((row_inc.get('운송료 합계_금액', 0) * 0.1) / 1000)
            else:
                row_vat[k] = None

        ordered_cols = ['귀속시기']
        for g in FIXED_GROUPS:
            if g != '이외':
                ordered_cols.append(f"{g}_수량")
            ordered_cols.append(f"{g}_금액")
        ordered_cols.extend(['운송료 합계_금액', '부가세(천원)_금액'])

        df_sum = pd.DataFrame([row_prev, row_curr, row_inc, row_vat])
        for col in ordered_cols:
            if col not in df_sum.columns:
                df_sum[col] = 0
        df_sum = df_sum[ordered_cols].reset_index(drop=True)

        result_path = os.path.join(out_dir, '분석결과_운송료.xlsx')
        with pd.ExcelWriter(result_path, engine='openpyxl') as writer:
            df_all.to_excel(writer, sheet_name='SAP_운송료_통합', index=False)
            workbook = writer.book
            worksheet = workbook.create_sheet('운송료 분기별 내역')

            gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))
            center_align = Alignment(horizontal="center", vertical="center")
            red_font = Font(color="FF0000")
            num_format = '#,##0;(#,##0)'

            header1 = ['귀속시기']
            for g in FIXED_GROUPS:
                if g != '이외':
                    header1.extend([g, ''])
                else:
                    header1.append(g)
            header1.extend(['운송료 합계', '부가세(천원)'])

            header2 = ['귀속시기']
            for g in FIXED_GROUPS:
                if g != '이외':
                    header2.extend(['수량', '금액'])
                else:
                    header2.append('금액')
            header2.extend(['금액', '금액'])

            worksheet.append(header1)
            worksheet.append(header2)

            worksheet.merge_cells("A1:A2")
            col_idx = 2
            for g in FIXED_GROUPS:
                if g != '이외':
                    sc = get_column_letter(col_idx)
                    ec = get_column_letter(col_idx + 1)
                    worksheet.merge_cells(f"{sc}1:{ec}1")
                    col_idx += 2
                else:
                    sc = get_column_letter(col_idx)
                    worksheet.merge_cells(f"{sc}1:{sc}2")
                    col_idx += 1
            for _ in range(2):
                sc = get_column_letter(col_idx)
                worksheet.merge_cells(f"{sc}1:{sc}2")
                col_idx += 1

            for _, row in df_sum.iterrows():
                row_data = []
                for c in ordered_cols:
                    v = row[c]
                    if pd.isna(v) or v is None:
                        row_data.append('')
                    else:
                        row_data.append(v)
                worksheet.append(row_data)

            total_cols = len(ordered_cols)
            for row_idx in range(1, 7):
                for c_idx in range(1, total_cols + 1):
                    cell = worksheet.cell(row=row_idx, column=c_idx)
                    cell.border = thin_border
                    if row_idx <= 2:
                        cell.fill = gray_fill
                        cell.alignment = center_align
                    else:
                        if c_idx == 1:
                            cell.alignment = center_align
                        elif cell.value != '' and cell.value is not None:
                            cell.number_format = num_format
                            if row_idx >= 5 and isinstance(cell.value, (int, float)) and cell.value < 0:
                                cell.font = red_font

            for c_idx in range(1, total_cols + 1):
                worksheet.column_dimensions[get_column_letter(c_idx)].width = 14

        return result_path

    def run_kcl(self, out_dir):
        sap_curr_files = self.file_paths.get('sap_curr', [])
        sap_prev_files = self.file_paths.get('sap_prev', [])

        def process_kcl_files(files, month_label):
            zcfi = pd.DataFrame()
            zumm = pd.DataFrame()

            for f in files:
                f_upper = os.path.basename(f).upper()
                if 'ZCFI5230' in f_upper:
                    try:
                        df = pd.read_excel(f, engine="openpyxl", header=0)
                        zcfi = pd.concat([zcfi, df], ignore_index=True)
                    except Exception as e:
                        raise Exception(f"SAP_ZCFI5230 파일 읽기 실패: {os.path.basename(f)} ({e})")
                elif 'ZUMM0280' in f_upper:
                    try:
                        df = pd.read_excel(f, engine="openpyxl", header=0)
                        zumm = pd.concat([zumm, df], ignore_index=True)
                    except Exception as e:
                        raise Exception(f"SAP_ZUMM0280 파일 읽기 실패: {os.path.basename(f)} ({e})")

            sup_amt = vat_amt = tot_amt = 0
            if not zcfi.empty:
                comp_col = next((c for c in zcfi.columns if '공급업체명' in str(c).replace(' ', '')), None)
                if not comp_col: comp_col = next((c for c in zcfi.columns if '업체' in str(c)), None)

                if comp_col:
                    zcfi_f = zcfi[zcfi[comp_col].astype(str).str.contains('울산세관', na=False)]

                    sup_col = next((c for c in zcfi_f.columns if '공급가액' in str(c).replace(' ', '') and '통화' in str(c)), None)
                    if not sup_col: sup_col = next((c for c in zcfi_f.columns if '공급가액' in str(c).replace(' ', '')), None)

                    vat_col = next((c for c in zcfi_f.columns if '부가세' in str(c).replace(' ', '') and '통화' in str(c)), None)
                    if not vat_col: vat_col = next((c for c in zcfi_f.columns if '부가세' in str(c).replace(' ', '')), None)

                    tot_col = next((c for c in zcfi_f.columns if '합계' in str(c).replace(' ', '') and '통화' in str(c)), None)
                    if not tot_col: tot_col = next((c for c in zcfi_f.columns if '합계' in str(c).replace(' ', '')), None)

                    if sup_col: sup_amt = pd.to_numeric(zcfi_f[sup_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0).sum()
                    if vat_col: vat_amt = pd.to_numeric(zcfi_f[vat_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0).sum()
                    if tot_col: tot_amt = pd.to_numeric(zcfi_f[tot_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0).sum()

            qty = unit_price = 0
            if not zumm.empty:
                qty_col = next((c for c in zumm.columns if '수량' in str(c)), None)
                amt_col = next((c for c in zumm.columns if '금액' in str(c) or 'AP금액' in str(c)), None)
                mat_col = next((c for c in zumm.columns if '자재' in str(c) and '코드' not in str(c)), None)

                if qty_col:
                    qty = pd.to_numeric(zumm[qty_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0).sum()
                if qty > 0 and sup_amt > 0:
                    unit_price = sup_amt / qty

            return {
                '공급가액': sup_amt,
                '부가세액': vat_amt,
                '총합계': tot_amt,
                '입고수량': qty,
                '단가': unit_price
            }

        prev_data = process_kcl_files(sap_prev_files, '전월')
        curr_data = process_kcl_files(sap_curr_files, '당월')

        inc_data = {}
        for k in prev_data.keys():
            inc_data[k] = curr_data[k] - prev_data[k]

        rows = ['공급가액', '부가세액', '총합계', '입고수량', '단가']
        result_df = pd.DataFrame({
            '구분': rows,
            f'전월({self.prev_month}월)': [prev_data[r] for r in rows],
            f'당월({self.base_month}월)': [curr_data[r] for r in rows],
            '증감': [inc_data[r] for r in rows]
        })

        result_path = os.path.join(out_dir, '분석결과_KCl.xlsx')

        with pd.ExcelWriter(result_path, engine='openpyxl') as writer:
            result_df.to_excel(writer, sheet_name='KCl 분석결과', index=False)

            worksheet = writer.sheets['KCl 분석결과']
            gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))
            center_align = Alignment(horizontal="center", vertical="center")
            num_format = '#,##0'

            for c_idx in range(1, 5):
                cell = worksheet.cell(row=1, column=c_idx)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.alignment = center_align
                worksheet.column_dimensions[get_column_letter(c_idx)].width = 16

            for r_idx in range(2, 7):
                for c_idx in range(1, 5):
                    cell = worksheet.cell(row=r_idx, column=c_idx)
                    cell.border = thin_border
                    if c_idx == 1:
                        cell.alignment = center_align
                        cell.fill = gray_fill
                    else:
                        cell.number_format = num_format

        return result_path

    def run_product(self, out_dir):
        sap_curr_files = self.file_paths.get('sap_curr', [])
        sap_prev_files = self.file_paths.get('sap_prev', [])

        def find_col(df, *aliases):
            cleaned = {c: str(c).replace(' ', '').replace('\n', '').replace('\r', '') for c in df.columns}
            for alias in aliases:
                found = next((orig for orig, norm in cleaned.items() if alias in norm), None)
                if found:
                    return found
            return None

        def read_zumm_files(files):
            all_dfs = []
            for f in files:
                f_upper = os.path.basename(f).upper()
                if 'ZUMM0280' in f_upper:
                    try:
                        temp_df = pd.read_excel(f, nrows=20, header=None)
                        header_idx = 0
                        for idx, row in temp_df.iterrows():
                            row_str = "".join([str(x) for x in row.values if pd.notna(x)])
                            if ('자재' in row_str or '품목' in row_str) and ('수량' in row_str or '금액' in row_str):
                                header_idx = idx
                                break
                        df = pd.read_excel(f, header=header_idx)
                        all_dfs.append(df)
                    except Exception as e:
                        raise Exception(f"ZUMM0280 파일 읽기 실패: {os.path.basename(f)} ({e})")
            if not all_dfs:
                return pd.DataFrame()
            return pd.concat(all_dfs, ignore_index=True)

        def aggregate_zumm(df):
            if df.empty:
                return None, None, None, None, None
            mat_col = find_col(df, '자재번호', '자재코드', '자재', '품목코드')
            name_col = find_col(df, '자재명', '자재내역', '품목명')
            qty_col = find_col(df, '입고수량', '수량')
            amt_col = find_col(df, '통화금액', 'AP금액', '금액')
            if not mat_col:
                raise Exception("ZUMM0280 파일에서 자재코드 컬럼을 찾을 수 없습니다.")
            if not qty_col:
                raise Exception("ZUMM0280 파일에서 입고수량 컬럼을 찾을 수 없습니다.")
            if not amt_col:
                raise Exception("ZUMM0280 파일에서 통화금액 컬럼을 찾을 수 없습니다.")
            df = df.copy()
            df[qty_col] = pd.to_numeric(df[qty_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
            df[amt_col] = pd.to_numeric(df[amt_col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)
            df[mat_col] = df[mat_col].astype(str).str.strip().str.upper()
            if name_col:
                df[name_col] = df[name_col].astype(str).str.strip()
            df = df[df[mat_col].str.startswith('G', na=False)]
            group_cols = [mat_col] + ([name_col] if name_col else [])
            result = df.groupby(group_cols, as_index=False).agg({qty_col: 'sum', amt_col: 'sum'})
            return result, mat_col, name_col, qty_col, amt_col

        df_curr = read_zumm_files(sap_curr_files)
        df_prev = read_zumm_files(sap_prev_files)

        if df_curr.empty:
            raise Exception("ZUMM0280 당월 파일이 없습니다. 상품 폴더 내 SAP_ZUMM0280 당월 파일을 확인하세요.")

        curr_agg, mat_col, name_col, qty_col, amt_col = aggregate_zumm(df_curr)
        prev_agg, *_ = aggregate_zumm(df_prev)

        curr_agg = curr_agg.rename(columns={qty_col: 'curr_qty', amt_col: 'curr_amt'})
        if prev_agg is not None:
            prev_agg = prev_agg.rename(columns={qty_col: 'prev_qty', amt_col: 'prev_amt'})
            merged = pd.merge(curr_agg, prev_agg, on=mat_col, how='outer', suffixes=('', '_prev_tmp'))
            if name_col:
                name_prev = f"{name_col}_prev_tmp"
                if name_prev in merged.columns:
                    merged[name_col] = merged[name_col].fillna(merged[name_prev])
                    merged.drop(columns=[name_prev], inplace=True)
        else:
            merged = curr_agg.copy()
            merged['prev_qty'] = 0
            merged['prev_amt'] = 0

        for c in ['curr_qty', 'curr_amt', 'prev_qty', 'prev_amt']:
            if c not in merged.columns: merged[c] = 0
            merged[c] = pd.to_numeric(merged[c], errors='coerce').fillna(0)

        merged['curr_vat'] = (merged['curr_amt'] * 0.1).round(0)
        merged['prev_vat'] = (merged['prev_amt'] * 0.1).round(0)
        merged['vat_diff'] = merged['curr_vat'] - merged['prev_vat']
        merged['qty_diff'] = merged['curr_qty'] - merged['prev_qty']

        total_curr_qty = merged['curr_qty'].sum()
        total_curr_amt = merged['curr_amt'].sum()
        total_prev_qty = merged['prev_qty'].sum()
        total_prev_amt = merged['prev_amt'].sum()
        total_curr_vat = merged['curr_vat'].sum()
        total_prev_vat = merged['prev_vat'].sum()
        total_vat_diff = merged['vat_diff'].sum()
        total_qty_diff = merged['qty_diff'].sum()

        result_path = os.path.join(out_dir, '분석결과_상품.xlsx')

        with pd.ExcelWriter(result_path, engine='openpyxl') as writer:
            pd.DataFrame().to_excel(writer, sheet_name='상품 분석결과', index=False)
            workbook = writer.book
            worksheet = writer.sheets['상품 분석결과']

            gray_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))
            center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            right_align = Alignment(horizontal="right", vertical="center")
            left_align = Alignment(horizontal="left", vertical="center")
            num_format = '#,##0'
            red_font = Font(color="FF0000")
            bold_font = Font(bold=True)

            h1 = ['품목코드', '품목명', '당월', '', '전월', '', '부가세 역산', '', '', '']
            for c_idx, val in enumerate(h1, 1):
                cell = worksheet.cell(row=1, column=c_idx, value=val if val else None)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.alignment = center_align

            h2 = ['', '', '입고수량', 'AP 금액', '입고수량', 'AP 금액',
                  '당분기부가세역산', '전분기부가세역산', '부가세 증감', '입고수량증감']
            for c_idx, val in enumerate(h2, 1):
                cell = worksheet.cell(row=2, column=c_idx, value=val if val else None)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.alignment = center_align

            worksheet.merge_cells("A1:A2")
            worksheet.merge_cells("B1:B2")
            worksheet.merge_cells("C1:D1")
            worksheet.merge_cells("E1:F1")
            worksheet.merge_cells("G1:J1")

            data_start = 3
            for r_offset, (_, row) in enumerate(merged.iterrows()):
                r = data_start + r_offset
                mat_val = row.get(mat_col, '')
                name_val = row.get(name_col, '') if name_col else ''
                row_data = [
                    mat_val, name_val,
                    row['curr_qty'], row['curr_amt'],
                    row['prev_qty'], row['prev_amt'],
                    row['curr_vat'], row['prev_vat'],
                    row['vat_diff'], row['qty_diff'],
                ]
                for c_idx, val in enumerate(row_data, 1):
                    cell = worksheet.cell(row=r, column=c_idx, value=val)
                    cell.border = thin_border
                    if c_idx <= 2:
                        cell.alignment = left_align
                    elif isinstance(val, (int, float)):
                        cell.number_format = num_format
                        cell.alignment = right_align
                        if c_idx in (9, 10) and val < 0:
                            cell.font = red_font

            sep_row = data_start + len(merged)
            for c_idx in range(1, 11):
                worksheet.cell(row=sep_row, column=c_idx).border = thin_border

            total_row = sep_row + 1
            total_data = [
                '총합계', '',
                total_curr_qty, total_curr_amt,
                total_prev_qty, total_prev_amt,
                total_curr_vat, total_prev_vat,
                total_vat_diff, total_qty_diff,
            ]
            for c_idx, val in enumerate(total_data, 1):
                cell = worksheet.cell(row=total_row, column=c_idx, value=val)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.font = bold_font
                if c_idx == 1:
                    cell.alignment = center_align
                elif c_idx > 2 and isinstance(val, (int, float)):
                    cell.number_format = num_format
                    cell.alignment = right_align
                    if c_idx in (9, 10) and val < 0:
                        cell.font = Font(bold=True, color="FF0000")
            worksheet.merge_cells(f"A{total_row}:B{total_row}")

            vat_row = total_row + 1
            vat_data = ['부가세', '', None, total_curr_vat, None, total_prev_vat, None, None, total_vat_diff, None]
            for c_idx, val in enumerate(vat_data, 1):
                cell = worksheet.cell(row=vat_row, column=c_idx, value=val)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.font = bold_font
                if c_idx == 1:
                    cell.alignment = center_align
                elif val is not None and isinstance(val, (int, float)):
                    cell.number_format = num_format
                    cell.alignment = right_align
                    if c_idx == 9 and val < 0:
                        cell.font = Font(bold=True, color="FF0000")
            worksheet.merge_cells(f"A{vat_row}:B{vat_row}")

            for c_idx, w in enumerate([15, 25, 12, 15, 12, 15, 16, 16, 14, 14], 1):
                worksheet.column_dimensions[get_column_letter(c_idx)].width = w

        return result_path

    def run_sales(self, out_dir):
        sap_curr_files = self.file_paths.get('sap_curr', [])
        sap_prev_files = self.file_paths.get('sap_prev', [])

        def find_col(df, *aliases):
            cleaned = {c: str(c).replace(' ', '').replace('\n', '').replace('\r', '') for c in df.columns}
            for alias in aliases:
                found = next((orig for orig, norm in cleaned.items() if alias in norm), None)
                if found:
                    return found
            return None

        CHANNEL_MAP = {'10': '내수', '20': '로칼', '30': '수출'}
        PRODUCT_GROUP_MAP = {
            'KCl': 'KCl', 'NaOCl': '차아염소산나트륨', 'EG KOH': '가성칼륨',
            'KOH': '가성칼륨', 'K2CO3': '탄산칼륨', 'Cl2': '액화염소',
            'H2': '수소', 'HCl': '염화수소', 'H3PO4': '인산'
        }

        def read_zusd_files(files):
            dfs = []
            for f in files:
                fname = os.path.basename(f)
                if not fname.upper().startswith('Z'):
                    continue
                try:
                    temp = pd.read_excel(f, nrows=20, header=None, engine='openpyxl')
                    hdr_idx = 0
                    for idx, row in temp.iterrows():
                        row_str = ''.join([str(x) for x in row.values if pd.notna(x)])
                        if ('자재' in row_str or '품목' in row_str) and ('수량' in row_str or '금액' in row_str):
                            hdr_idx = idx
                            break
                    df = pd.read_excel(f, header=hdr_idx, engine='openpyxl')
                    dfs.append(df)
                except Exception as e:
                    raise Exception(f"ZUSD 파일 읽기 실패: {fname} ({e})")
            if not dfs:
                return pd.DataFrame()
            return pd.concat(dfs, ignore_index=True)

        def process_df(df):
            if df.empty:
                return pd.DataFrame()

            def find_mat_code_col(df):
                cleaned = {c: str(c).replace(' ', '').replace('\n', '').replace('\r', '') for c in df.columns}
                for exact in ['자재번호', '자재코드', '품목코드', '품목번호', '자재']:
                    found = next((orig for orig, norm in cleaned.items() if norm == exact), None)
                    if found:
                        return found
                for alias in ['자재번호', '자재코드', '품목코드', '품목번호', '자재']:
                    found = next(
                        (orig for orig, norm in cleaned.items()
                         if alias in norm and '내역' not in norm and '그룹' not in norm
                         and norm not in ('자재명', '자재내역', '자재설명')),
                        None
                    )
                    if found:
                        return found
                return None

            mat_col = find_mat_code_col(df)
            channel_col = find_col(df, '유통경로')
            group1_col = find_col(df, '자재그룹1명', '자재그룹1', '그룹1명', '그룹1')
            qty_col = find_col(df, '대금청구수량', '청구수량', '수량')
            sup_col = find_col(df, '공급가액(원화)', '공급가액원화', '공급가액')
            vat_col = find_col(df, '부가세(원화)', '부가세원화', '부가세')

            missing = []
            if not mat_col: missing.append('자재')
            if not channel_col: missing.append('유통경로')
            if not qty_col: missing.append('대금청구수량')
            if not sup_col: missing.append('공급가액(원화)')
            if not vat_col: missing.append('부가세(원화)')
            if missing:
                raise Exception(f"ZUSD 파일 필수 컬럼 누락: {', '.join(missing)}")

            df = df.copy()
            df['상품구분'] = df[mat_col].apply(
                lambda v: '제품' if pd.notna(v) and str(v).strip().upper().startswith('F') else '상품'
            )

            def norm_channel(v):
                if pd.isna(v): return ''
                try:
                    key = str(int(float(v)))
                except (ValueError, TypeError):
                    key = str(v).strip()
                return CHANNEL_MAP.get(key, key)

            df['유통경로명'] = df[channel_col].apply(norm_channel)

            for col in [qty_col, sup_col, vat_col]:
                df[col] = pd.to_numeric(df[col].astype(str).str.replace(',', ''), errors='coerce').fillna(0)

            if group1_col:
                df['품목군명'] = df[group1_col].astype(str).str.strip().map(lambda x: PRODUCT_GROUP_MAP.get(x, x))
            else:
                df['품목군명'] = ''

            grp_keys = ['상품구분', '유통경로명', '품목군명']
            agg = df.groupby(grp_keys, as_index=False).agg(
                대금청구수량=(qty_col, 'sum'),
                공급가액원화=(sup_col, 'sum'),
                부가세원화=(vat_col, 'sum'),
            )
            return agg

        if not sap_curr_files:
            raise Exception("매출-SAP 당월 파일이 없습니다.")

        df_raw_curr = read_zusd_files(sap_curr_files)
        df_raw_prev = read_zusd_files(sap_prev_files)

        if df_raw_curr.empty:
            raise Exception("당월 ZUSD 파일에서 데이터를 읽을 수 없습니다.")

        agg_curr = process_df(df_raw_curr)
        agg_prev = process_df(df_raw_prev) if not df_raw_prev.empty else pd.DataFrame()

        join_keys = ['상품구분', '유통경로명', '품목군명']
        agg_curr_r = agg_curr.rename(columns={
            '대금청구수량': '당월_대금청구수량',
            '공급가액원화': '당월_공급가액(원화)',
            '부가세원화': '당월_부가세(원화)',
        })

        if not agg_prev.empty:
            agg_prev_r = agg_prev.rename(columns={
                '대금청구수량': '전월_대금청구수량',
                '공급가액원화': '전월_공급가액(원화)',
                '부가세원화': '전월_부가세(원화)',
            })
            ga_table = pd.merge(agg_curr_r, agg_prev_r, on=join_keys, how='outer')
        else:
            ga_table = agg_curr_r.copy()
            ga_table['전월_대금청구수량'] = 0
            ga_table['전월_공급가액(원화)'] = 0
            ga_table['전월_부가세(원화)'] = 0

        num_cols = ['전월_대금청구수량', '전월_공급가액(원화)', '전월_부가세(원화)',
                    '당월_대금청구수량', '당월_공급가액(원화)', '당월_부가세(원화)']
        for c in num_cols:
            if c in ga_table.columns:
                ga_table[c] = pd.to_numeric(ga_table[c], errors='coerce').fillna(0)

        ga_table['증감_수량'] = ga_table['당월_대금청구수량'] - ga_table['전월_대금청구수량']
        ga_table['증감_공급가액'] = ga_table['당월_공급가액(원화)'] - ga_table['전월_공급가액(원화)']
        ga_table['증감_부가세'] = ga_table['당월_부가세(원화)'] - ga_table['전월_부가세(원화)']

        def calc_unit_price_diff(row):
            curr_qty = row['당월_대금청구수량']
            prev_qty = row['전월_대금청구수량']
            curr_sup = row['당월_공급가액(원화)']
            prev_sup = row['전월_공급가액(원화)']
            curr_unit = (curr_sup / curr_qty) if curr_qty != 0 else 0
            prev_unit = (prev_sup / prev_qty) if prev_qty != 0 else 0
            return round(curr_unit - prev_unit, 2)

        ga_table['증감_단가'] = ga_table.apply(calc_unit_price_diff, axis=1)

        cat_order = {'상품': 0, '제품': 1}
        ga_table['_sort'] = ga_table['상품구분'].map(cat_order).fillna(2)
        ga_table.sort_values(['_sort', '유통경로명', '품목군명'], inplace=True)
        ga_table.drop(columns=['_sort'], inplace=True)
        ga_table.reset_index(drop=True, inplace=True)

        ordered_cols = join_keys + [
            '전월_대금청구수량', '전월_공급가액(원화)', '전월_부가세(원화)',
            '당월_대금청구수량', '당월_공급가액(원화)', '당월_부가세(원화)',
            '증감_수량', '증감_공급가액', '증감_단가', '증감_부가세',
        ]
        for c in ordered_cols:
            if c not in ga_table.columns:
                ga_table[c] = 0
        ga_table = ga_table[ordered_cols]

        sum_cols = [c for c in ordered_cols if c not in join_keys]
        total_row = {k: '' for k in join_keys}
        total_row['상품구분'] = '합계'
        for c in sum_cols:
            total_row[c] = ga_table[c].sum() if c != '증감_단가' else ''
        df_total = pd.DataFrame([total_row])[ordered_cols]
        ga_table = pd.concat([ga_table, df_total], ignore_index=True)

        result_path = os.path.join(out_dir, '분석결과_매출_가표.xlsx')
        with pd.ExcelWriter(result_path, engine='openpyxl') as writer:
            if not df_raw_curr.empty:
                df_raw_curr.to_excel(writer, sheet_name='매출SAP_당월', index=False)
            if not df_raw_prev.empty:
                df_raw_prev.to_excel(writer, sheet_name='매출SAP_전월', index=False)

            pd.DataFrame().to_excel(writer, sheet_name='가표', index=False)
            workbook = writer.book
            worksheet = workbook['가표']

            gray_fill = PatternFill(start_color='D9D9D9', end_color='D9D9D9', fill_type='solid')
            total_fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
            diff_fill = PatternFill(start_color='E2EFDA', end_color='E2EFDA', fill_type='solid')
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'),
                                 top=Side(style='thin'), bottom=Side(style='thin'))
            center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
            right_align = Alignment(horizontal='right', vertical='center')
            left_align = Alignment(horizontal='left', vertical='center')
            bold_font = Font(bold=True)
            red_font = Font(color='FF0000')
            bold_red_font = Font(bold=True, color='FF0000')
            num_format = '#,##0'
            dec_format = '#,##0.00'

            curr_label = f'당월({self.base_month}월)'
            prev_label = f'전월({self.prev_month}월)'

            h1 = ['상품구분', '유통경로', '품목군명', prev_label, '', '', curr_label, '', '', '증감내역', '', '', '']
            for c_idx, val in enumerate(h1, 1):
                cell = worksheet.cell(row=1, column=c_idx, value=val if val else None)
                cell.fill = gray_fill
                cell.border = thin_border
                cell.alignment = center_align
                cell.font = bold_font

            h2 = ['', '', '', '대금청구수량', '공급가액(원화)', '부가세(원화)',
                  '대금청구수량', '공급가액(원화)', '부가세(원화)', '수량', '공급가액', '단가', '부가세액']
            for c_idx, val in enumerate(h2, 1):
                cell = worksheet.cell(row=2, column=c_idx, value=val if val else None)
                cell.fill = diff_fill if c_idx >= 10 else gray_fill
                cell.border = thin_border
                cell.alignment = center_align
                cell.font = bold_font

            worksheet.merge_cells('A1:A2')
            worksheet.merge_cells('B1:B2')
            worksheet.merge_cells('C1:C2')
            worksheet.merge_cells('D1:F1')
            worksheet.merge_cells('G1:I1')
            worksheet.merge_cells('J1:M1')

            data_start = 3
            for r_offset, (_, row) in enumerate(ga_table.iterrows()):
                r = data_start + r_offset
                is_total = (row['상품구분'] == '합계')
                row_data = [
                    row['상품구분'], row['유통경로명'], row['품목군명'],
                    row['전월_대금청구수량'], row['전월_공급가액(원화)'], row['전월_부가세(원화)'],
                    row['당월_대금청구수량'], row['당월_공급가액(원화)'], row['당월_부가세(원화)'],
                    row['증감_수량'], row['증감_공급가액'], row['증감_단가'], row['증감_부가세'],
                ]
                for c_idx, val in enumerate(row_data, 1):
                    cell = worksheet.cell(row=r, column=c_idx, value=val if val != '' else None)
                    cell.border = thin_border
                    if is_total:
                        cell.fill = total_fill
                        cell.font = bold_font
                    elif c_idx >= 10:
                        cell.fill = diff_fill

                    if c_idx <= 3:
                        cell.alignment = center_align if is_total else left_align
                    elif isinstance(val, (int, float)):
                        cell.number_format = dec_format if c_idx == 12 else num_format
                        cell.alignment = right_align
                        if c_idx >= 10 and val < 0:
                            cell.font = bold_red_font if is_total else red_font

            widths = [10, 10, 18, 14, 16, 14, 14, 16, 14, 13, 15, 13, 13]
            for c_idx, w in enumerate(widths, 1):
                worksheet.column_dimensions[get_column_letter(c_idx)].width = w

        return result_path
