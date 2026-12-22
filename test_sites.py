import io
import unittest
import pandas as pd
from test_offsets import ns

HT_COLS = ['작성일자', '승인번호', '공급자사업자등록번호', '상호', '공급받는자사업자등록번호', '상호', '공급가액', '세액']


def hometax_file(own_biz, own_name, rows, top_blank=0, name='ht.xlsx', title='매출 전자(수정) 세금계산서 목록조회'):
    """홈택스 양식 흉내: 맨 위 사업자 정보, 몇 줄 뒤 제목 줄."""
    lines = [[None] * 8 for _ in range(top_blank)]
    lines += [
        ['사업자 등록번호', own_biz, '상호', own_name, None, None, None, None],
        [None] * 8,
        ['총 합계금액', '1,000', None, None, None, None, None, None],
        [None] * 8,
        [title, None, None, None, None, None, None, None],
        HT_COLS,
    ]
    for amount, tax, date, biz in rows:
        lines.append([date, 'A', own_biz, own_name, biz, '거래처', amount, tax])
    buf = io.BytesIO()
    pd.DataFrame(lines).to_excel(buf, index=False, header=False)
    buf.seek(0)
    buf.name = name
    return buf


def erp_file(rows, extra_header=True, name='erp.xlsx'):
    """rows: (공급가액, 세액, 발생일자, 거래처번호, 사업장등록번호, 사업장, 세무구분)"""
    cols = ['발생일자', '세무구분', '공급가액', '세액', '거래처명', '사업자등록번호', '사업장', '사업장등록번호']
    lines = [cols] if extra_header else []
    lines.append(cols)
    for amount, tax, date, biz, site_biz, site, kind in rows:
        lines.append([date, kind, amount, tax, '거래처', biz, site, site_biz])
    lines.append(['소계', len(rows), 0, 0, None, None, None, None])
    buf = io.BytesIO()
    pd.DataFrame(lines).to_excel(buf, index=False, header=False)
    buf.seek(0)
    buf.name = name
    return buf


SEOUL, YEOJU = '214-85-31910', '214-85-99999'
C1, C2 = '101-81-00001', '101-81-00002'


class SiteSplitTests(unittest.TestCase):
    def test_split_by_site_and_tax_type(self):
        seoul = hometax_file(SEOUL, '서울지점', [(100, 10, '2026-11-01', C1)], name='서울.xls')
        yeoju = hometax_file(YEOJU, '여주지점', [(200, 20, '2026-11-02', C2), (300, 30, '2026-11-03', C2)], name='여주.xls')
        erp = erp_file([
            (100, 10, '2026/11/01', C1, SEOUL, '본사(서울)', '과세(세금계산서)'),
            (200, 20, '2026/11/02', C2, YEOJU, '여주', '불공(세금계산서)'),
            (300, 30, '2026/11/03', C2, YEOJU, '여주', '기타(세금계산서)'),
            (999, 0, '2026/11/03', C2, YEOJU, '여주', '면세(계산서)'),
            (500, 50, '2026/11/04', C1, YEOJU, '여주', '카드매입'),
        ])
        out = ns['process_by_site']([seoul, yeoju], erp, is_sales=True)
        sites = out['sites']
        self.assertEqual([s['site_label'] for s in sites], ['본사(서울)', '여주'])
        self.assertEqual(sites[0]['counts']['정상 일치'], 1)
        self.assertEqual(sites[0]['counts']['전산 원본(행)'], 1)
        self.assertEqual(sites[1]['counts']['정상 일치'], 2)
        self.assertEqual(sites[1]['counts']['종이계산서 의심'], 0)
        self.assertEqual(out['excluded_types'], {'면세(계산서)': 1, '카드매입': 1})
        self.assertEqual([n for n in out['notices'] if n[0] == 'warning'], [])

    def test_erp_site_without_hometax_file_is_reported(self):
        seoul = hometax_file(SEOUL, '서울지점', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([
            (100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)'),
            (200, 20, '2026/11/02', C2, YEOJU, '여주', '과세(세금계산서)'),
        ])
        out = ns['process_by_site']([seoul], erp, is_sales=True)
        self.assertEqual(out['sites'][0]['counts']['정상 일치'], 1)
        self.assertEqual(out['sites'][0]['counts']['종이계산서 의심'], 0)
        self.assertTrue(any('여주 1건' in t for lvl, t in out['notices'] if lvl == 'warning'))

    def test_hometax_site_missing_in_erp_warns(self):
        yeoju = hometax_file(YEOJU, '여주지점', [(200, 20, '2026-11-02', C2)])
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)')])
        out = ns['process_by_site']([yeoju], erp, is_sales=True)
        self.assertTrue(any('한 건도 없어요' in t for lvl, t in out['notices']))
        self.assertEqual(out['sites'][0]['counts']['전산 누락'], 1)

    def test_same_site_uploaded_twice_is_error(self):
        a = hometax_file(SEOUL, '서울', [], name='a.xls')
        b = hometax_file(SEOUL, '서울', [], name='b.xls')
        erp = erp_file([])
        with self.assertRaisesRegex(ValueError, '두 번'):
            ns['process_by_site']([a, b], erp, is_sales=True)

    def test_purchase_uses_supplier_column(self):
        ht = hometax_file(SEOUL, '서울지점', [], name='매입.xls')
        # 매입: 공급자사업자등록번호가 거래처. 위 헬퍼는 공급자=우리 회사이므로 직접 만든다.
        lines = [['사업자 등록번호', SEOUL] + [None] * 6, HT_COLS,
                 ['2026-11-01', 'A', C1, '공급사', SEOUL, '우리', 100, 10]]
        buf = io.BytesIO(); pd.DataFrame(lines).to_excel(buf, index=False, header=False); buf.seek(0)
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)')])
        out = ns['process_by_site']([buf], erp, is_sales=False)
        self.assertEqual(out['sites'][0]['counts']['정상 일치'], 1)


    def test_blank_site_rows_are_reported(self):
        seoul = hometax_file(SEOUL, '서울지점', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([
            (100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)'),
            (200, 20, '2026/11/02', C2, None, None, '과세(세금계산서)'),
        ])
        out = ns['process_by_site']([seoul], erp, is_sales=True)
        self.assertTrue(any("비어 있는 자료 1건" in t and '4행' in t for lvl, t in out['notices'] if lvl == 'warning'))


class CrossSiteTests(unittest.TestCase):
    def test_entered_under_other_site(self):
        seoul = hometax_file(SEOUL, '서울지점', [(100, 10, '2026-11-01', C1), (700, 70, '2026-11-05', C2)], name='서울.xls')
        yeoju = hometax_file(YEOJU, '여주지점', [(200, 20, '2026-11-02', C2)], name='여주.xls')
        erp = erp_file([
            (100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(매출세금계산서)'),
            (200, 20, '2026/11/02', C2, YEOJU, '여주', '과세(매출세금계산서)'),
            (700, 70, '2026/11/30', C2, YEOJU, '여주', '과세(매출세금계산서)'),  # 서울 건이 여주로 입력됨
            (900, 90, '2026/11/30', C1, YEOJU, '여주', '과세(매출세금계산서)'),  # 진짜 종이 의심
        ])
        out = ns['process_by_site']([seoul, yeoju], erp, is_sales=True)
        s, y = out['sites']
        self.assertEqual(len(out['cross_site']), 1)
        pair = out['cross_site'][0]
        self.assertEqual((pair['홈택스 사업장'], pair['전산에 입력된 사업장']), ('서울', '여주'))
        self.assertEqual((pair['홈택스 원본 엑셀 행'], pair['전산 원본 엑셀 행']), (8, 5))
        self.assertEqual(s['counts']['전산 누락'], 0)
        self.assertEqual(s['counts']['다른 사업장 입력(홈택스)'], 1)
        self.assertEqual(y['counts']['종이계산서 의심'], 1)
        self.assertEqual(y['counts']['다른 사업장 입력(전산)'], 1)
        sheets = pd.read_excel(io.BytesIO(s['combined_result']), sheet_name=None)
        self.assertIn('8_다른사업장_입력', sheets)
        self.assertTrue(sheets['1_홈택스_대조결과']['전산대조결과'].str.contains('다른 사업장으로 입력됨\\(여주 전산 5행\\)').any())
        ysheets = pd.read_excel(io.BytesIO(y['combined_result']), sheet_name=None)
        status = ysheets['2_종이세금계산서_의심']['분류결과']
        self.assertTrue(status.str.contains('서울 홈택스 8행', regex=False).any())
        self.assertEqual(int(status.str.startswith('📄').sum()), 1)

    def test_different_month_is_not_linked(self):
        seoul = hometax_file(SEOUL, '서울', [(700, 70, '2026-11-05', C2)], name='서울.xls')
        yeoju = hometax_file(YEOJU, '여주', [], name='여주.xls')
        erp = erp_file([(700, 70, '2026/12/01', C2, YEOJU, '여주', '과세(매출세금계산서)'),
                        (1, 0, '2026/12/01', C2, SEOUL, '서울', '과세(매출세금계산서)')])
        out = ns['process_by_site']([seoul, yeoju], erp, is_sales=True)
        self.assertEqual(out['cross_site'], [])


class WrongSlotTests(unittest.TestCase):
    def test_purchase_hometax_in_sales_slot(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)], title='매입 전자(수정) 세금계산서 목록조회', name='매입.xls')
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)')])
        with self.assertRaisesRegex(ValueError, '매입\\*\\* 목록인데 \\*\\*매출\\*\\* 칸'):
            ns['process_by_site']([ht], erp, is_sales=True)

    def test_sales_hometax_in_purchase_slot(self):
        ht = hometax_file(SEOUL, '서울', [], name='매출.xls')
        erp = erp_file([])
        with self.assertRaisesRegex(ValueError, '매출\\*\\* 목록인데'):
            ns['process_by_site']([ht], erp, is_sales=False)

    def test_purchase_erp_in_sales_slot(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(매입세금계산서)'),
                        (100, 10, '2026/11/01', C1, SEOUL, '서울', '불공(세금계산서)')])
        with self.assertRaisesRegex(ValueError, '전산 파일.*매입\\*\\* 자료인데'):
            ns['process_by_site']([ht], erp, is_sales=True)

    def test_excluded_plain_invoice_does_not_decide_direction(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)'),
                        (50, 0, '2026/11/01', C1, SEOUL, '서울', '면세(매입계산서)')])
        out = ns['process_by_site']([ht], erp, is_sales=True)
        self.assertEqual(out['sites'][0]['counts']['정상 일치'], 1)

    def test_matching_slot_passes(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(매출세금계산서)')])
        out = ns['process_by_site']([ht], erp, is_sales=True)
        self.assertEqual(out['sites'][0]['counts']['정상 일치'], 1)


class FlexibleFormatTests(unittest.TestCase):
    def test_repeated_heading_with_alias_is_removed(self):
        lines = [['전표일자', '공급가액', '세액', '사업자번호']] * 2 + [['2026/11/01', 100, 10, C1]]
        buf = io.BytesIO(); pd.DataFrame(lines).to_excel(buf, index=False, header=False); buf.seek(0)
        df = ns['read_erp'](buf)
        self.assertEqual(len(df), 1)
        self.assertEqual(df['공급가액'].tolist(), [100.0])

    def test_header_row_moved_down(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)], top_blank=3)
        erp = erp_file([(100, 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)')], extra_header=False)
        out = ns['process_by_site']([ht], erp, is_sales=True)
        self.assertEqual(out['sites'][0]['counts']['정상 일치'], 1)

    def test_original_excel_row_numbers(self):
        # 제목 줄은 6행 → 첫 자료 7행, 두 번째 자료 8행
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1), (-100, -10, '2026-11-01', C1)])
        erp = erp_file([])
        out = ns['process_by_site']([ht], erp, is_sales=True)
        rows = sorted(out['sites'][0]['offset_view']['원본 엑셀 행'].tolist())
        self.assertEqual(rows, [7, 8])

    def test_missing_column_message(self):
        lines = [['발생일자', '공급가액', '사업자등록번호'], ['2026/11/01', 100, C1]]
        buf = io.BytesIO(); pd.DataFrame(lines).to_excel(buf, index=False, header=False); buf.seek(0)
        ht = hometax_file(SEOUL, '서울', [])
        with self.assertRaisesRegex(ValueError, "꼭 필요한 열이 없어요: 세액"):
            ns['process_by_site']([ht], buf, is_sales=True)

    def test_text_in_amount_message(self):
        ht = hometax_file(SEOUL, '서울', [(100, 10, '2026-11-01', C1)])
        erp = erp_file([('확인중', 10, '2026/11/01', C1, SEOUL, '서울', '과세(세금계산서)')])
        with self.assertRaisesRegex(ValueError, "'공급가액' 칸에 숫자가 아닌 값이 있어요: 3행 '확인중'"):
            ns['process_by_site']([ht], erp, is_sales=True)

    def test_not_excel_message(self):
        buf = io.BytesIO(b'not excel'); buf.name = 'x.xls'
        with self.assertRaisesRegex(ValueError, '엑셀로 열 수 없어요'):
            ns['read_erp'](buf)


if __name__ == '__main__':
    unittest.main()
