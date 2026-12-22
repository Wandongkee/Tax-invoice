import streamlit as st
import pandas as pd
import os
import io
import hashlib

# 자동 경로 인식
current_dir = os.path.dirname(os.path.abspath(__file__))

# -------------------------------------------------------------------
# 1. 공통 유틸리티 함수
# -------------------------------------------------------------------
def safe_date(val):
    if pd.isna(val) or str(val).strip() == "":
        return ""
    try:
        dt = pd.to_datetime(str(val), errors='coerce')
        if pd.isna(dt):
            return ""
        return dt.strftime('%Y-%m-%d')
    except:
        return ""


def clean_biz_no(x):
    return str(x).replace("-", "").strip() if pd.notna(x) else ""


def drop_summary_rows(df, date_col, biz_col, words=('소계', '합계', '총계', '누계')):
    """엑셀 맨 아래 '소계'·'합계' 같은 요약 줄을 거래에서 뺀다.
    날짜 칸에 요약 글자가 있고 사업자번호가 비어 있는 줄만 대상으로 한다.
    원본 행 번호(index)는 그대로 둔다."""
    if date_col not in df.columns or biz_col not in df.columns:
        return df
    date_text = df[date_col].astype('string').fillna('').str.replace(' ', '', regex=False)
    biz_empty = df[biz_col].isna() | df[biz_col].astype('string').str.strip().eq('')
    is_summary = date_text.str.startswith(words) & biz_empty
    return df.loc[~is_summary]


def build_offset_view(audit_rows, ht_name_col='상호.1'):
    """상쇄된 +/- 짝을 화면에 보여줄 표로 정리한다 (헤더 이름 기준)."""
    picks = [
        ('자료', ['자료구분']),
        ('짝 번호', ['상쇄그룹']),
        ('원본 엑셀 행', ['원본엑셀행']),
        ('날짜', ['작성일자', '발생일자']),
        ('거래처', [ht_name_col, '거래처명']),
        ('공급가액', ['공급가액']),
        ('세액', ['세액']),
        ('종류', ['전자세금계산서종류']),
        ('승인번호/전표번호', ['승인번호', '전표번호']),
        ('품목/적요', ['품목명', '적요']),
    ]
    view = []
    for audit in audit_rows:
        line = {}
        for label, candidates in picks:
            value = next((audit[c] for c in candidates
                          if c in audit and pd.notna(audit[c]) and str(audit[c]).strip() != ''), '')
            line[label] = value
        view.append(line)
    return pd.DataFrame(view, columns=[label for label, _ in picks])


def norm_header(x):
    """헤더 비교용: 공백·줄바꿈 제거, 전각 괄호를 반각으로."""
    return (str(x).replace('\n', '').replace(' ', '').replace('　', '')
            .replace('（', '(').replace('）', ')').strip())


def dedupe_headers(names):
    """같은 이름 열이 여러 개면 pandas처럼 '상호', '상호.1' 로 구분한다."""
    seen, out = {}, []
    for name in names:
        if name in seen:
            seen[name] += 1
            out.append(f"{name}.{seen[name]}")
        else:
            seen[name] = 0
            out.append(name)
    return out


def read_invoice_table(file, required, file_label, scan=30):
    """헤더 이름으로 제목 줄을 찾아 표를 읽는다.
    required: {표준이름: [별칭, ...]}. 반환 표의 index는 원본 엑셀 행 번호."""
    if hasattr(file, 'seek'):
        file.seek(0)
    try:
        raw = pd.read_excel(file, header=None, dtype=object)
    except Exception as exc:
        raise ValueError(f"{file_label}을(를) 엑셀로 열 수 없어요. 홈택스·전산에서 내려받은 엑셀 파일이 맞는지 확인해 주세요. ({exc})")
    if hasattr(file, 'seek'):
        file.seek(0)

    best_row, best_hits = None, -1
    for i in range(min(scan, len(raw))):
        cells = {norm_header(c) for c in raw.iloc[i].tolist() if pd.notna(c)}
        hits = sum(any(norm_header(a) in cells for a in aliases) for aliases in required.values())
        if hits > best_hits:
            best_row, best_hits = i, hits
    if best_row is None or best_hits <= 0:
        raise ValueError(
            f"{file_label}에서 제목 줄(열 이름 줄)을 찾지 못했어요. "
            f"필요한 열: {', '.join(required)}"
        )

    headers = [norm_header(c) if pd.notna(c) and str(c).strip() else f"열{j + 1}"
               for j, c in enumerate(raw.iloc[best_row].tolist())]
    headers = dedupe_headers(headers)
    df = raw.iloc[best_row + 1:].copy()
    df.columns = headers
    df.index = df.index + 1  # 원본 엑셀 행 번호

    rename, missing = {}, []
    for key, aliases in required.items():
        hit = next((norm_header(a) for a in aliases if norm_header(a) in df.columns), None)
        if hit is None:
            missing.append(key)
        elif hit != key:
            rename[hit] = key
    if missing:
        shown = [h for h in headers if not h.startswith('열')]
        raise ValueError(
            f"{file_label}에 꼭 필요한 열이 없어요: {', '.join(missing)}. "
            f"(파일에서 찾은 열: {', '.join(shown)})"
        )
    df = df.rename(columns=rename)

    # 제목 줄이 한 번 더 반복된 줄, 완전히 빈 줄은 뺀다.
    first = next(iter(required))
    heading_names = {norm_header(a) for a in required[first]} | {first}
    df = df.loc[~df[first].map(lambda v: norm_header(v) if pd.notna(v) else '').isin(heading_names)]
    df = df.dropna(how='all')
    return df, raw, best_row


def parse_amounts(df, col, file_label):
    """금액 칸을 숫자로 바꾼다. 숫자가 아닌 글자가 있으면 행 번호와 함께 알려준다."""
    text = df[col].map(lambda v: str(v).replace(',', '').strip() if pd.notna(v) else '')
    numbers = pd.to_numeric(text.where(text.ne('')), errors='coerce')
    bad = text.ne('') & numbers.isna()
    if bad.any():
        samples = ', '.join(f"{idx}행 '{df.at[idx, col]}'" for idx in bad[bad].index[:5])
        raise ValueError(f"{file_label}의 '{col}' 칸에 숫자가 아닌 값이 있어요: {samples}")
    return numbers.fillna(0).astype(float)


def find_label_value(raw, label, upto_row):
    """제목 줄 위쪽에서 '사업자등록번호' 같은 이름표 옆 칸의 값을 찾는다."""
    target = norm_header(label)
    for i in range(min(upto_row, len(raw))):
        row = raw.iloc[i].tolist()
        for j, cell in enumerate(row):
            if pd.notna(cell) and norm_header(cell) == target:
                for value in row[j + 1:]:
                    if pd.notna(value) and str(value).strip():
                        return str(value).strip()
    return None


def find_hometax_direction(raw, upto_row):
    """제목('매입 전자(수정) 세금계산서 목록조회' 등)에서 매출/매입을 읽는다. 모르면 None."""
    for i in range(min(upto_row, len(raw))):
        for cell in raw.iloc[i].tolist():
            if pd.isna(cell):
                continue
            text = norm_header(cell)
            if '세금계산서' in text and '목록' in text:
                if text.startswith('매출'):
                    return '매출'
                if text.startswith('매입'):
                    return '매입'
    return None


def check_erp_direction(df_erp, is_sales, file_label="전산 파일"):
    """세무구분에 '매출'/'매입'이 적혀 있으면 칸을 잘못 넣었는지 확인한다."""
    if '세무구분' not in df_erp.columns:
        return
    kinds = df_erp['세무구분'].map(lambda v: norm_header(v) if pd.notna(v) else '')
    kinds = kinds[kinds.str.contains('세금계산서', regex=False)]
    want, other = ('매출', '매입') if is_sales else ('매입', '매출')
    if kinds.str.contains(other, regex=False).any() and not kinds.str.contains(want, regex=False).any():
        raise ValueError(
            f"{file_label}의 세무구분이 모두 **{other}** 자료인데 **{want}** 칸에 올렸어요. "
            f"{other} 칸에 다시 올려 주세요."
        )


def read_hometax(file, is_sales, file_label=None):
    name = getattr(file, 'name', '')
    file_label = file_label or (f"홈택스 파일({name})" if name else "홈택스 파일")
    biz_col = '공급받는자사업자등록번호' if is_sales else '공급자사업자등록번호'
    required = {
        '작성일자': ['작성일자'],
        '공급가액': ['공급가액'],
        '세액': ['세액'],
        biz_col: [biz_col],
    }
    df, raw, header_row = read_invoice_table(file, required, file_label)
    direction = find_hometax_direction(raw, header_row)
    want, other = ('매출', '매입') if is_sales else ('매입', '매출')
    if direction == other:
        raise ValueError(
            f"{file_label}은(는) 홈택스 **{other}** 목록인데 **{want}** 칸에 올렸어요. "
            f"{other} 칸에 다시 올려 주세요."
        )
    df = drop_summary_rows(df, '작성일자', biz_col).copy()
    df['공급가액'] = parse_amounts(df, '공급가액', file_label)
    df['세액'] = parse_amounts(df, '세액', file_label)
    info = {
        'biz_no': find_label_value(raw, '사업자등록번호', header_row),
        'name': find_label_value(raw, '상호', header_row),
        'file_name': name,
    }
    return df, info


def read_erp(file, file_label=None):
    name = getattr(file, 'name', '')
    file_label = file_label or (f"전산 파일({name})" if name else "전산 파일")
    required = {
        '발생일자': ['발생일자', '일자', '전표일자'],
        '공급가액': ['공급가액'],
        '세액': ['세액', '부가세'],
        '사업자등록번호': ['사업자등록번호', '사업자번호', '거래처사업자번호', '거래처사업자등록번호'],
    }
    df, _, _ = read_invoice_table(file, required, file_label)
    df = drop_summary_rows(df, '발생일자', '사업자등록번호').copy()
    df['공급가액'] = parse_amounts(df, '공급가액', file_label)
    df['세액'] = parse_amounts(df, '세액', file_label)
    return df


def filter_tax_types(df):
    """세무구분 중 '세금계산서'가 들어간 것만 비교한다.
    (예: 과세(세금계산서), 불공(세금계산서), 기타(세금계산서), 과세(매출세금계산서))
    빈 칸은 판단할 수 없어 비교에 남긴다."""
    if '세무구분' not in df.columns:
        return df, {}
    kind = df['세무구분'].map(lambda v: norm_header(v) if pd.notna(v) else '')
    keep = kind.eq('') | kind.str.contains('세금계산서', regex=False)
    excluded = df.loc[~keep, '세무구분'].astype(str).value_counts().to_dict()
    return df.loc[keep].copy(), {k: int(v) for k, v in excluded.items()}


def to_excel_workbook(sheets):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        for sheet_name, df in sheets.items():
            df.to_excel(writer, index=False, sheet_name=sheet_name)
    return output.getvalue()


# -------------------------------------------------------------------
# 2. 핵심 대조 로직
# -------------------------------------------------------------------
def process_tax_invoices(hometax_file, erp_file, is_sales=True):
    """홈택스 1개 + 전산 1개를 그대로 비교한다 (사업장 분리 없음)."""
    df_ht, _ = read_hometax(hometax_file, is_sales)
    df_erp = read_erp(erp_file)
    check_erp_direction(df_erp, is_sales)
    df_erp, excluded_types = filter_tax_types(df_erp)
    result = compare_invoices(df_ht, df_erp, is_sales)
    result['excluded_types'] = excluded_types
    return result


def process_by_site(hometax_files, erp_file, is_sales=True):
    """홈택스 파일(사업장별 여러 개) + 전산 파일 1개(여러 사업장 섞임 가능).
    홈택스 파일 맨 위의 사업자등록번호로 전산 자료를 사업장별로 나눠 비교한다."""
    if not isinstance(hometax_files, (list, tuple)):
        hometax_files = [hometax_files]
    df_erp_all = read_erp(erp_file)
    check_erp_direction(df_erp_all, is_sales)
    df_erp_all, excluded_types = filter_tax_types(df_erp_all)
    has_site_col = '사업장등록번호' in df_erp_all.columns
    erp_site_biz = (df_erp_all['사업장등록번호'].apply(clean_biz_no)
                    if has_site_col else None)

    sites, notices, used = [], [], {}
    for file in hometax_files:
        df_ht, info = read_hometax(file, is_sales)
        biz = clean_biz_no(info['biz_no']) if info['biz_no'] else ''
        label_file = info['file_name'] or '홈택스 파일'
        if biz and biz in used:
            raise ValueError(
                f"같은 사업장({info['biz_no']}) 홈택스 파일이 두 번 올라왔어요: "
                f"{used[biz]}, {label_file}. 하나만 남겨 주세요."
            )
        if has_site_col and biz:
            part = df_erp_all.loc[erp_site_biz.eq(biz)].copy()
            used[biz] = label_file
            if part.empty:
                notices.append(('warning',
                    f"⚠️ 홈택스 파일 '{label_file}'의 사업장({info['biz_no']}) 자료가 전산 파일에 한 건도 없어요. "
                    "전산에서 이 사업장을 선택해서 내려받았는지 확인해 주세요."))
        elif len(hometax_files) == 1:
            part = df_erp_all.copy()
            if has_site_col and not biz:
                notices.append(('info',
                    f"홈택스 파일 맨 위에서 사업자등록번호를 찾지 못해 전산 자료 전체와 비교했어요."))
        else:
            reason = ("전산 파일에 '사업장등록번호' 열이 없어" if not has_site_col
                      else f"홈택스 파일 '{label_file}' 맨 위에서 사업자등록번호를 찾지 못해")
            raise ValueError(f"{reason} 사업장별로 나눌 수 없어요. 홈택스 파일을 하나씩 올려 주세요.")

        site_name = None
        if '사업장' in part.columns and part['사업장'].notna().any():
            site_name = str(part['사업장'].dropna().iloc[0]).strip()
        label = site_name or info['name'] or info['biz_no'] or label_file
        result = compare_invoices(df_ht, part, is_sales)
        result.update({'site_label': label, 'site_biz_no': info['biz_no'], 'hometax_file': label_file})
        sites.append(result)

    if has_site_col and used:
        no_site = df_erp_all.loc[erp_site_biz.eq('')]
        if len(no_site):
            rows = ', '.join(str(i) for i in no_site.index[:10])
            more = ' 등' if len(no_site) > 10 else ''
            notices.append(('warning',
                f"⚠️ 전산 파일에 '사업장등록번호'가 비어 있는 자료 {len(no_site)}건은 어느 사업장인지 몰라 비교하지 않았어요 "
                f"(엑셀 {rows}행{more})."))
        leftover = df_erp_all.loc[~erp_site_biz.isin(set(used)) & erp_site_biz.ne('')]
        if len(leftover):
            by_site = (leftover['사업장'] if '사업장' in leftover.columns
                       else leftover['사업장등록번호']).astype(str).value_counts()
            detail = ', '.join(f"{k} {v}건" for k, v in by_site.items())
            notices.append(('warning',
                f"⚠️ 전산 파일에는 있지만 홈택스 파일을 올리지 않은 사업장이 있어 비교하지 않았어요: {detail}"))

    cross_site = link_cross_site(sites) if len(sites) > 1 else []
    return {'sites': sites, 'notices': notices, 'excluded_types': excluded_types,
            'cross_site': cross_site}


def compare_invoices(df_ht, df_erp, is_sales=True):
    """이미 읽어 둔 홈택스·전산 표를 대조한다. index는 원본 엑셀 행 번호."""
    df_ht = df_ht.copy()
    df_erp = df_erp.copy()
    if is_sales:
        ht_biz_col = '공급받는자사업자등록번호'
        ht_name_col = '상호.1'
        prefix = "매출_"
    else:
        ht_biz_col = '공급자사업자등록번호'
        ht_name_col = '상호'
        prefix = "매입_"

    if ht_name_col not in df_ht.columns:
        ht_name_col = '상호'

    clean_biz = lambda x: str(x).replace("-", "").strip() if pd.notna(x) else ""
    clean_amt = lambda x: float(str(x).replace(",", "")) if pd.notna(x) and str(x).strip() != "" else 0

    df_ht['비교_사업자번호'] = df_ht[ht_biz_col].apply(clean_biz)
    df_ht['비교_공급가액'] = df_ht['공급가액'].apply(clean_amt)
    df_ht['비교_세액'] = df_ht['세액'].apply(clean_amt)
    df_ht['비교_작성일자'] = df_ht['작성일자'].apply(safe_date)
    df_ht['전산대조결과'] = ""
    df_ht['Matched'] = False

    df_erp['비교_사업자번호'] = df_erp['사업자등록번호'].apply(clean_biz)
    df_erp['비교_공급가액'] = df_erp['공급가액'].apply(clean_amt)
    df_erp['비교_세액'] = df_erp['세액'].apply(clean_amt)
    df_erp['비교_발생일자'] = df_erp['발생일자'].apply(safe_date)
    df_erp['Matched'] = False

    valid_erp = df_erp[df_erp['비교_사업자번호'] != ''].copy()
    wrong_invoices = []

    # [Step 1] 완벽 일치
    for ht_idx, ht_row in df_ht.iterrows():
        if not ht_row['비교_사업자번호']:
            df_ht.at[ht_idx, '전산대조결과'] = "비교제외"
            df_ht.at[ht_idx, 'Matched'] = True
            continue

        match_mask = (
            (valid_erp['비교_사업자번호'] == ht_row['비교_사업자번호']) &
            (valid_erp['비교_발생일자'] == ht_row['비교_작성일자']) &
            (valid_erp['비교_발생일자'] != '') &
            (valid_erp['비교_공급가액'] == ht_row['비교_공급가액']) &
            (valid_erp['비교_세액'] == ht_row['비교_세액']) &
            (~valid_erp['Matched'])
        )
        matching_indices = valid_erp[match_mask].index

        if len(matching_indices) > 0:
            erp_idx = matching_indices[0]
            valid_erp.at[erp_idx, 'Matched'] = True
            df_ht.at[ht_idx, 'Matched'] = True
            df_ht.at[ht_idx, '전산대조결과'] = "정상(일치)"


    # 정확히 일치하는 전표를 우선 보존한 뒤, 남은 +/- 자료만 상쇄한다.
    # 같은 거래처, 같은 유효 날짜, 공급가액/세액 모두 반대인 경우에 한정한다.
    # 이는 대조상 순액 처리이며 법적인 취소 관계를 확정하는 것은 아니다.
    def mark_offset_pairs(frame, date_col, source_name):
        pending = {}
        audit_rows = []
        pair_count = 0
        for idx, row in frame.loc[~frame['Matched']].iterrows():
            biz = row['비교_사업자번호']
            date = row[date_col]
            amount = row['비교_공급가액']
            tax = row['비교_세액']
            if not biz or not date or not pd.notna(amount) or not pd.notna(tax):
                continue
            if (amount == 0 and tax == 0) or amount * tax < 0:
                continue
            key = (biz, date, amount, tax)
            opposite = (biz, date, -amount, -tax)
            candidates = pending.get(opposite)
            if candidates:
                other_idx = candidates.pop(0)
                pair_count += 1
                pair_id = f"{source_name}-{pair_count}"
                for pair_idx in (other_idx, idx):
                    frame.at[pair_idx, 'Matched'] = True
                    if source_name == '홈택스':
                        frame.at[pair_idx, '전산대조결과'] = "상쇄(동일 거래처·작성일자, 공급가액·세액 합계 0)"
                    audit = frame.loc[pair_idx].to_dict()
                    audit.update({
                        '자료구분': source_name,
                        '상쇄그룹': pair_id,
                        '원본엑셀행': int(pair_idx),
                        '처리내용': '대조상 상쇄: 원본 보존, 오류·누락·중복 의심에서 제외'
                    })
                    audit_rows.append(audit)
            else:
                pending.setdefault(key, []).append(idx)
        return audit_rows, pair_count

    ht_offsets, ht_offset_count = mark_offset_pairs(df_ht, '비교_작성일자', '홈택스')
    erp_offsets, erp_offset_count = mark_offset_pairs(valid_erp, '비교_발생일자', '전산')


    # 회사 내부 대조 기준: 같은 연월·사업자번호·개별 공급가액·세액이면
    # 날짜 차이는 허용한다. 합계가 아닌 개별 건수만큼만 대조한다.
    # 완전 일치와 상쇄를 먼저 처리했으므로 기존 연결을 바꾸지 않는다.
    def month_key(row, date_col):
        date = row[date_col]
        if not date:
            return None
        return (row['비교_사업자번호'], date[:7],
                row['비교_공급가액'], row['비교_세액'])

    month_candidates = {}
    for erp_idx, erp_row in valid_erp.loc[~valid_erp['Matched']].iterrows():
        key = month_key(erp_row, '비교_발생일자')
        if key is not None:
            month_candidates.setdefault(key, []).append(erp_idx)

    month_matches = []
    for ht_idx, ht_row in df_ht.loc[~df_ht['Matched']].iterrows():
        key = month_key(ht_row, '비교_작성일자')
        indices = month_candidates.get(key, [])
        if not indices:
            continue
        erp_idx = indices.pop(0)
        erp_row = valid_erp.loc[erp_idx]
        valid_erp.at[erp_idx, 'Matched'] = True
        df_ht.at[ht_idx, 'Matched'] = True
        df_ht.at[ht_idx, '전산대조결과'] = "정상(월 기준 일치)"
        month_matches.append({
            '대조기준': '회사 내부 기준: 동일 연월·사업자번호·개별 공급가액·세액',
            '대조연월': key[1],
            '사업자번호': ht_row[ht_biz_col],
            '상호': ht_row[ht_name_col],
            '홈택스_원본엑셀행': int(ht_idx),
            '전산_원본엑셀행': int(erp_idx),
            '홈택스_작성일자': ht_row['작성일자'],
            '전산_발생일자': erp_row['발생일자'],
            '홈택스_공급가액': ht_row['공급가액'],
            '전산_공급가액': erp_row['공급가액'],
            '홈택스_세액': ht_row['세액'],
            '전산_세액': erp_row['세액'],
            '홈택스_승인번호': ht_row.get('승인번호', ''),
            '홈택스_품목명': ht_row.get('품목명', ''),
            '전산_전표번호': erp_row.get('전표번호', ''),
            '전산_적요': erp_row.get('적요', ''),
            '참고': '동일 조건 묶음의 건수 대조이며 개별 증빙의 연결 확정은 아님'
        })

    # 월 차이 후보와 금액 오류 후보를 함께 구성한다.

    # 양쪽 모두 후보가 하나일 때만 연결하여 원본 행 순서에 따른 오연결을 막는다.
    candidates = {}
    reverse_candidates = {}
    for ht_idx, ht_row in df_ht.loc[~df_ht['Matched']].iterrows():
        same_biz = valid_erp['비교_사업자번호'].eq(ht_row['비교_사업자번호'])
        same_amount = (
            valid_erp['비교_공급가액'].eq(ht_row['비교_공급가액']) &
            valid_erp['비교_세액'].eq(ht_row['비교_세액'])
        )
        same_month = (
            valid_erp['비교_발생일자'].astype('string').str[:7].eq(ht_row['비교_작성일자'][:7]) &
            valid_erp['비교_발생일자'].ne('') &
            bool(ht_row['비교_작성일자'])
        )
        indices = valid_erp.index[same_biz & (same_amount | same_month) & ~valid_erp['Matched']].tolist()
        candidates[ht_idx] = indices
        for erp_idx in indices:
            reverse_candidates.setdefault(erp_idx, []).append(ht_idx)

    review_erp = set()
    review_rows = []
    for ht_idx, indices in candidates.items():
        if not indices:
            df_ht.at[ht_idx, '전산대조결과'] = "❌ 전산에 빠짐(누락)"
            continue
        ht_row = df_ht.loc[ht_idx]
        if len(indices) != 1 or len(reverse_candidates[indices[0]]) != 1:
            df_ht.at[ht_idx, '전산대조결과'] = "🔎 확인 필요(비교 후보 복수)"
            review_erp.update(indices)
            for erp_idx in indices:
                erp_row = valid_erp.loc[erp_idx]
                review_rows.append({
                    '사유': '후보가 여러 건이므로 자동 연결하지 않음',
                    '홈택스_원본엑셀행': int(ht_idx),
                    '전산_원본엑셀행': int(erp_idx),
                    '사업자번호': ht_row[ht_biz_col],
                    '상호': ht_row[ht_name_col],
                    '홈택스_작성일자': ht_row['작성일자'],
                    '전산_발생일자': erp_row['발생일자'],
                    '홈택스_공급가액': ht_row['공급가액'],
                    '전산_공급가액': erp_row['공급가액'],
                    '홈택스_세액': ht_row['세액'],
                    '전산_세액': erp_row['세액'],
                    '전산_전표번호': erp_row.get('전표번호', ''),
                    '전산_작성부서': erp_row.get('작성부서', ''),
                    '전산_작성사원': erp_row.get('작성사원', '')
                })
            continue

        erp_idx = indices[0]
        erp_row = valid_erp.loc[erp_idx]
        if not ht_row['비교_작성일자'] or not erp_row['비교_발생일자']:
            error_type = '날짜 확인 필요'
        elif ht_row['비교_작성일자'][:7] != erp_row['비교_발생일자'][:7]:
            error_type = '귀속월 차이'
        else:
            error_type = '금액/세액 오류'
        valid_erp.at[erp_idx, 'Matched'] = True
        df_ht.at[ht_idx, 'Matched'] = True
        if error_type == '금액/세액 오류':
            df_ht.at[ht_idx, '전산대조결과'] = f"🚨 틀린세금계산서({error_type})"
        else:
            df_ht.at[ht_idx, '전산대조결과'] = f"⚠️ 확인 필요({error_type})"
        wrong_invoices.append({
            '오류유형': error_type,
            '사업자번호': ht_row[ht_biz_col],
            '상호': ht_row[ht_name_col],
            '작성부서': erp_row.get('작성부서', ''),
            '작성사원': erp_row.get('작성사원', ''),
            '홈택스_작성일자': ht_row['작성일자'],
            '전산_발생일자': erp_row['발생일자'],
            '홈택스_공급가액': ht_row['공급가액'],
            '전산_공급가액': erp_row['공급가액'],
            '홈택스_세액': ht_row['세액'],
            '전산_세액': erp_row['세액'],
            '참고(전산_전표번호)': erp_row.get('전표번호', ''),
            '참고(전산_적요)': erp_row.get('적요', '')
        })

    # 남은 전산 자료: 복수 후보 > 실제 동일 항목 중복 > 일반 미대조 순서.
    df_paper = valid_erp.loc[~valid_erp['Matched']].copy()
    ht_biz_numbers = set(df_ht.loc[df_ht['비교_사업자번호'] != '', '비교_사업자번호'])

    def invoice_key(row, date_col):
        return (row['비교_사업자번호'], row[date_col],
                row['비교_공급가액'], row['비교_세액'])

    normal_month_keys = {
        month_key(row, '비교_작성일자')
        for _, row in df_ht.loc[df_ht['전산대조결과'].str.startswith('정상(')].iterrows()
        if row['비교_작성일자']
    }
    remaining_key_counts = {}
    for idx, row in df_paper.iterrows():
        if idx not in review_erp and row['비교_발생일자']:
            key = invoice_key(row, '비교_발생일자')
            remaining_key_counts[key] = remaining_key_counts.get(key, 0) + 1

    def classify_unmatched(row):
        if row.name in review_erp:
            return "🔎 확인 필요(비교 후보 복수)"
        key = invoice_key(row, '비교_발생일자')
        if row['비교_발생일자'] and month_key(row, '비교_발생일자') in normal_month_keys:
            return "🔁 중복의심(같은 월·금액의 정상 대조 건수 초과)"
        if row['비교_발생일자'] and remaining_key_counts.get(key, 0) > 1:
            return "🔁 중복의심(사업자·날짜·공급가액·세액 동일)"
        if row['비교_사업자번호'] in ht_biz_numbers:
            return "🔎 확인 필요(홈택스 대응 자료 없음)"
        return "📄 종이세금계산서 의심"

    df_paper.insert(0, '분류결과', [
        classify_unmatched(row) for _, row in df_paper.iterrows()
    ])

    statuses = df_ht['전산대조결과']
    erp_statuses = df_paper['분류결과'].astype('string')
    counts = {
        '정상 일치': int(statuses.str.startswith('정상(').sum()),
        '전산 누락': int(statuses.str.contains('누락', regex=False).sum()),
        '월·금액 확인': len(wrong_invoices),
        '상쇄 처리(쌍)': ht_offset_count + erp_offset_count,
        '홈택스 확인 필요': int(statuses.str.startswith('🔎').sum()),
        '전산 확인 필요': int(erp_statuses.str.startswith('🔎').sum()),
        '전산 중복 의심': int(erp_statuses.str.startswith('🔁').sum()),
        '종이계산서 의심': int(erp_statuses.str.startswith('📄').sum()),
        '홈택스 비교 제외': int(statuses.eq('비교제외').sum()),
        '전산 비교 제외': int(df_erp['비교_사업자번호'].eq('').sum()),
        '홈택스 상쇄(행)': ht_offset_count * 2,
        '전산 상쇄(행)': erp_offset_count * 2,
        '홈택스 원본(행)': len(df_ht),
        '전산 원본(행)': len(df_erp),
        '정상 완전 일치': int(statuses.eq('정상(일치)').sum()),
        '정상 월 기준 일치': len(month_matches),
        '귀속월 차이': sum(x['오류유형'] == '귀속월 차이' for x in wrong_invoices),
        '날짜 확인 필요': sum(x['오류유형'] == '날짜 확인 필요' for x in wrong_invoices),
        '금액·세액 오류': sum(x['오류유형'] == '금액/세액 오류' for x in wrong_invoices)
    }
    # 비교 제외 자료도 다운로드 결과에 보존한다.
    df_excluded = df_erp.loc[df_erp['비교_사업자번호'].eq('')].copy()
    df_excluded.insert(0, '분류결과', '비교제외(사업자번호 없음)')
    df_paper.insert(1, '원본엑셀행', [int(i) for i in df_paper.index])
    df_excluded.insert(1, '원본엑셀행', [int(i) for i in df_excluded.index])
    df_paper = pd.concat([df_paper, df_excluded], ignore_index=True)

    cols_to_drop = ['비교_사업자번호', '비교_공급가액', '비교_세액', '비교_작성일자', '비교_발생일자', 'Matched']
    df_ht.drop(columns=cols_to_drop, inplace=True, errors='ignore')
    df_paper.drop(columns=cols_to_drop, inplace=True, errors='ignore')

    cols = df_ht.columns.tolist()
    if '전산대조결과' in cols:
        cols.remove('전산대조결과')
        cols = ['전산대조결과'] + cols
        df_ht = df_ht[cols]

    df_wrong = pd.DataFrame(wrong_invoices)
    df_offsets = pd.DataFrame(ht_offsets + erp_offsets)
    df_offsets.drop(columns=cols_to_drop, inplace=True, errors='ignore')
    sheets = {
        '1_홈택스_대조결과': df_ht,
        '2_종이세금계산서_의심': df_paper,
        '3_틀린세금계산서_상세': df_wrong,
        '4_상쇄처리_내역': df_offsets,
        '5_확인필요_후보': pd.DataFrame(review_rows),
        '6_대조결과_요약': None,
        '7_정상_월기준_내역': pd.DataFrame(month_matches)
    }

    results = {
        'sheets': sheets,
        'ht_biz_col': ht_biz_col,
        'ht_name_col': ht_name_col,
        'prefix': prefix,
        'wrong_count': len(wrong_invoices),
        'offset_pair_count': ht_offset_count + erp_offset_count,
        'offset_view': build_offset_view(ht_offsets + erp_offsets, ht_name_col),
        'counts': counts
    }
    rebuild_workbook(results)
    return results


def rebuild_workbook(result):
    """표(sheets)와 건수(counts)로 결과 엑셀을 다시 만든다."""
    sheets = dict(result['sheets'])
    sheets['6_대조결과_요약'] = pd.DataFrame(list(result['counts'].items()), columns=['구분', '건수'])
    if result.get('cross_site_rows'):
        sheets['8_다른사업장_입력'] = pd.DataFrame(result['cross_site_rows'])
    result['combined_result'] = to_excel_workbook(sheets)


def link_cross_site(sites):
    """A 사업장 홈택스 '누락' ↔ B 사업장 전산 '종이 의심/대응 자료 없음' 이
    같은 거래처·공급가액·세액·연월이면 '다른 사업장으로 입력됨'으로 묶는다."""
    def month(value):
        date = safe_date(value)
        return date[:7] if date else ''

    erp_targets = ('📄', '🔎 확인 필요(홈택스 대응 자료 없음)')
    pairs = []
    for a_i, a in enumerate(sites):
        ht = a['sheets']['1_홈택스_대조결과']
        missing = ht.index[ht['전산대조결과'].astype(str).str.contains('누락', regex=False)]
        for ht_idx in missing:
            row = ht.loc[ht_idx]
            key = (clean_biz_no(row[a['ht_biz_col']]), float(row['공급가액']), float(row['세액']), month(row['작성일자']))
            for b_i, b in enumerate(sites):
                if b_i == a_i:
                    continue
                paper = b['sheets']['2_종이세금계산서_의심']
                status = paper['분류결과'].astype(str)
                cand = paper.index[status.str.startswith(erp_targets)]
                hit = next((j for j in cand
                            if (clean_biz_no(paper.at[j, '사업자등록번호']), float(paper.at[j, '공급가액']),
                                float(paper.at[j, '세액']), month(paper.at[j, '발생일자'])) == key), None)
                if hit is None:
                    continue
                erp_row = int(paper.at[hit, '원본엑셀행'])
                old_status = status[hit]
                ht.at[ht_idx, '전산대조결과'] = f"🏢 다른 사업장으로 입력됨({b['site_label']} 전산 {erp_row}행)"
                paper.at[hit, '분류결과'] = f"🏢 다른 사업장으로 입력됨({a['site_label']} 홈택스 {int(ht_idx)}행)"
                a['counts']['전산 누락'] -= 1
                a['counts']['다른 사업장 입력(홈택스)'] = a['counts'].get('다른 사업장 입력(홈택스)', 0) + 1
                b['counts']['종이계산서 의심' if old_status.startswith('📄') else '전산 확인 필요'] -= 1
                b['counts']['다른 사업장 입력(전산)'] = b['counts'].get('다른 사업장 입력(전산)', 0) + 1
                line = {
                    '홈택스 사업장': a['site_label'],
                    '전산에 입력된 사업장': b['site_label'],
                    '거래처': row.get(a['ht_name_col'], ''),
                    '사업자번호': row[a['ht_biz_col']],
                    '홈택스 작성일자': row['작성일자'],
                    '전산 발생일자': paper.at[hit, '발생일자'],
                    '공급가액': row['공급가액'],
                    '세액': row['세액'],
                    '홈택스 원본 엑셀 행': int(ht_idx),
                    '전산 원본 엑셀 행': erp_row,
                }
                pairs.append(line)
                a.setdefault('cross_site_rows', []).append(line)
                if b is not a:
                    b.setdefault('cross_site_rows', []).append(line)
                break
    for site in sites:
        rebuild_workbook(site)
    return pairs


def sync_uploaded_files(state, session_key, hometax_file, erp_file):
    def fingerprint(upload):
        if upload is None:
            return None
        if isinstance(upload, (list, tuple)):
            return tuple(fingerprint(u) for u in upload) or None
        return (upload.name, hashlib.sha256(upload.getvalue()).hexdigest())
    identity = ('month-policy-v1', fingerprint(hometax_file), fingerprint(erp_file))
    identity_key = f"{session_key}_files"
    if state.get(identity_key) != identity:
        state[session_key] = None
        state[identity_key] = identity


def render_result(res, key_suffix):
    """사업장 하나의 대조 결과를 화면에 그린다."""
    label = res.get('site_label') or ''
    safe_label = ''.join(ch for ch in label if ch not in '\\/:*?"<>|').replace(' ', '')
    safe_label = f"{safe_label}_" if safe_label else ''
    counts = res['counts']
    labels = list(counts)[:8]
    for offset in (0, 4):
        columns = st.columns(4)
        for column, label in zip(columns, labels[offset:offset + 4]):
            column.metric(label, counts[label])
    st.caption(
        f"정상 {counts['정상 일치']}건 — 완전 일치 {counts['정상 완전 일치']}건 / "
        f"월 기준 일치 {counts['정상 월 기준 일치']}건. "
        "회사 내부 대조 기준으로 같은 연월의 날짜 차이를 허용합니다. 원본 날짜는 보존됩니다."
    )
    st.caption(
        "정상·오류는 연결된 건수, 상쇄는 2행을 1쌍으로 계산합니다. "
        "확인 필요는 자료별 행 수이므로 홈택스·전산 건수를 합쳐 사건 수로 보지 마세요. "
        "같은 사업자번호·연월·금액·세액이라도 별도 거래일 수 있어 초과 건은 중복 의심으로 표시합니다."
    )
    ht_total = counts['홈택스 원본(행)']
    ht_parts = [
        ('정상 일치', counts['정상 일치']),
        ('발행 후 취소(상쇄)', counts['홈택스 상쇄(행)']),
        ('전산 누락', counts['전산 누락']),
        ('월·금액 확인', counts['월·금액 확인']),
        ('다른 사업장 입력', counts.get('다른 사업장 입력(홈택스)', 0)),
        ('확인 필요', counts['홈택스 확인 필요']),
        ('비교 제외', counts['홈택스 비교 제외']),
    ]
    breakdown = ' + '.join(f"{name} {n}건" for name, n in ht_parts if n)
    st.markdown(
        f"**홈택스 {ht_total}건** = {breakdown or '0건'}  \n"
        f"**전산 {counts['전산 원본(행)']}건**"
    )

    offset_view = res.get('offset_view')
    if offset_view is not None and len(offset_view):
        st.markdown(
            f"**🔄 발행 후 취소된 건 (+/− 짝이 서로 상쇄, {res['offset_pair_count']}쌍)** — "
            "같은 거래처·같은 날짜에 금액이 정반대인 짝입니다. 합계가 0이라 전산에 없어도 정상으로 봅니다."
        )
        money = st.column_config.NumberColumn(format='localized')
        st.dataframe(offset_view, hide_index=True, width='stretch',
                     column_config={'공급가액': money, '세액': money})

    attention_labels = ['전산 누락', '월·금액 확인', '홈택스 확인 필요',
                        '전산 확인 필요', '전산 중복 의심', '종이계산서 의심',
                        '홈택스 비교 제외', '전산 비교 제외',
                        '다른 사업장 입력(홈택스)', '다른 사업장 입력(전산)']
    if any(counts.get(label, 0) for label in attention_labels):
        st.warning("확인이 필요한 자료가 있습니다. 결과 엑셀의 분류와 후보 내역을 확인해주세요.")
    elif counts['홈택스 원본(행)'] == 0 and counts['전산 원본(행)'] == 0:
        st.info("비교할 자료가 없습니다.")
    else:
        st.success("대조가 완료되었습니다. 정상 일치 또는 상쇄 처리되었으며 추가 확인 항목은 없습니다.")
    if counts['홈택스 비교 제외'] or counts['전산 비교 제외']:
        st.info(f"사업자번호가 없어 비교 제외: 홈택스 {counts['홈택스 비교 제외']}행 / 전산 {counts['전산 비교 제외']}행")

    st.download_button(
        "📥 통합 대조결과 다운로드",
        data=res['combined_result'],
        file_name=f"{res['prefix']}{safe_label}세금계산서_통합대조결과.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key=f'dl_{key_suffix}_combined'
    )




def render_bundle(bundle, uploader_suffix):
    """여러 사업장 결과와 안내 문구를 그린다."""
    if 'sites' not in bundle:  # 예전 형식(결과 하나)
        render_result(bundle, uploader_suffix)
        return
    for level, text in bundle.get('notices', []):
        (st.warning if level == 'warning' else st.info)(text)
    excluded = bundle.get('excluded_types') or {}
    if excluded:
        detail = ', '.join(f"{k} {v}건" for k, v in excluded.items())
        st.info(f"세금계산서가 아닌 세무구분은 비교에서 뺐어요: {detail}")
    cross = bundle.get('cross_site') or []
    if cross:
        st.warning(
            f"🏢 **다른 사업장으로 입력된 것으로 보이는 건 {len(cross)}건** — 홈택스는 한 사업장인데 전산은 "
            "다른 사업장으로 입력됐어요. 같은 거래처·공급가액·세액·월로 짝을 찾았어요. 전산 사업장을 확인해 주세요."
        )
        money = st.column_config.NumberColumn(format='localized')
        st.dataframe(pd.DataFrame(cross), hide_index=True, width='stretch',
                     column_config={'공급가액': money, '세액': money})
    sites = bundle['sites']
    if len(sites) == 1:
        if sites[0].get('site_label'):
            st.markdown(f"#### 🏢 {sites[0]['site_label']}")
        render_result(sites[0], f"{uploader_suffix}_0")
        return
    tabs = st.tabs([f"🏢 {s.get('site_label') or f'사업장 {i + 1}'}" for i, s in enumerate(sites)])
    for i, (tab, res) in enumerate(zip(tabs, sites)):
        with tab:
            render_result(res, f"{uploader_suffix}_{i}")


def render_invoice_section(title, hometax_label, erp_label, button_label, session_key, is_sales, uploader_suffix):
    st.subheader(title)
    col1, col2 = st.columns(2)
    with col1:
        hometax_files = st.file_uploader(
            hometax_label, type=['xls', 'xlsx'], key=f'ht_{uploader_suffix}',
            accept_multiple_files=True,
            help="사업장별 홈택스 파일을 여러 개 한꺼번에 올릴 수 있어요 (예: 서울, 여주)."
        )
    with col2:
        erp_file = st.file_uploader(
            erp_label, type=['xls', 'xlsx'], key=f'erp_{uploader_suffix}',
            help="여러 사업장·세무구분이 섞인 전산 파일 하나를 올리면 사업장별로 알아서 나눠요."
        )
    hometax_files = list(hometax_files or [])

    sync_uploaded_files(st.session_state, session_key, hometax_files, erp_file)

    if hometax_files and erp_file:
        if st.button(button_label, key=f'btn_{uploader_suffix}'):
            st.session_state[session_key] = None
            with st.spinner("분석 중입니다..."):
                try:
                    st.session_state[session_key] = process_by_site(hometax_files, erp_file, is_sales=is_sales)
                except ValueError as exc:
                    st.error(f"❗ {exc}")
                except Exception as exc:
                    st.error(f"❗ 예상하지 못한 문제로 대조하지 못했어요. 파일이 맞는지 확인해 주세요. (자세한 내용: {exc})")
            if st.session_state[session_key] is not None:
                st.success(f"✨ {title.replace(' 업로드', '')} 분석이 완료되었습니다!")

    if st.session_state[session_key] is not None:
        render_bundle(st.session_state[session_key], uploader_suffix)


# -------------------------------------------------------------------
# 3. Streamlit 웹앱 UI 구성 (세션 상태 적용)
# -------------------------------------------------------------------
st.set_page_config(page_title="세금계산서 대조 시스템", layout="wide")
st.title("📑 세금계산서 전산/홈택스 대조 앱")

# 세션 상태(저장소) 초기화
if 'sales_results' not in st.session_state:
    st.session_state['sales_results'] = None
if 'purc_results' not in st.session_state:
    st.session_state['purc_results'] = None

render_invoice_section(
    title="매출 데이터 업로드",
    hometax_label="홈택스 엑셀 업로드 (매출, 사업장별 여러 개 가능)",
    erp_label="전산 엑셀 업로드 (매출, 전체 사업장 1개)",
    button_label="매출 데이터 대조 시작",
    session_key='sales_results',
    is_sales=True,
    uploader_suffix='sales'
)

st.divider()

render_invoice_section(
    title="매입 데이터 업로드",
    hometax_label="홈택스 엑셀 업로드 (매입, 사업장별 여러 개 가능)",
    erp_label="전산 엑셀 업로드 (매입, 전체 사업장 1개)",
    button_label="매입 데이터 대조 시작",
    session_key='purc_results',
    is_sales=False,
    uploader_suffix='purc'
)

