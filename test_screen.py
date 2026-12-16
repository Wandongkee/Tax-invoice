import unittest
from test_offsets import ns, run_case, row

class _ColumnConfig:
    @staticmethod
    def NumberColumn(**kwargs): return kwargs

class FakeStreamlit:
    column_config=_ColumnConfig()
    def __init__(self,result):
        self.session_state={'sales':result,'sales_files':('month-policy-v1',None,None)}
        self.messages=[]
        self.metrics=[]
        self.downloads=[]
        self.tables=[]
    def __enter__(self): return self
    def __exit__(self,*args): pass
    def columns(self,n): return [self]*n
    def subheader(self,*args): pass
    def file_uploader(self,*args,**kwargs): return None
    def metric(self,label,value): self.metrics.append((label,value))
    def caption(self,*args): pass
    def info(self,text): self.messages.append(('info',text))
    def warning(self,text): self.messages.append(('warning',text))
    def success(self,text): self.messages.append(('success',text))
    def download_button(self,*args,**kwargs): self.downloads.append(kwargs)
    def markdown(self,text): self.messages.append(('markdown',text))
    def dataframe(self,df,**kwargs): self.tables.append(df)

class ScreenTests(unittest.TestCase):
    def render(self,result):
        fake=FakeStreamlit(result)
        ns['st']=fake
        ns['render_invoice_section']('매출','홈택스','전산','시작','sales',True,'sales')
        return fake
    def test_missing_is_warning_even_without_amount_errors(self):
        r,_=run_case([row()],[])
        fake=self.render(r)
        self.assertTrue(any(t=='warning' for t,_ in fake.messages))
        self.assertFalse(any(t=='success' for t,_ in fake.messages))
        self.assertIn(('전산 누락',1),fake.metrics)
        self.assertEqual(len(fake.downloads),1)
    def test_offset_summary(self):
        r,_=run_case([row(),row(),row(-100,-10)],[row()])
        fake=self.render(r)
        self.assertIn(('정상 일치',1),fake.metrics)
        self.assertIn(('상쇄 처리(쌍)',1),fake.metrics)
        self.assertTrue(any(t=='success' for t,_ in fake.messages))
        self.assertEqual(len(fake.tables),1)
        self.assertEqual(len(fake.tables[0]),2)
        self.assertTrue(any('홈택스 3건' in m and '발행 후 취소(상쇄) 2건' in m for t,m in fake.messages if t=='markdown'))
    def test_purchase_offset_shows_supplier_name(self):
        audit = [{'자료구분': '홈택스', '상호': '공급자', '상호.1': '우리회사', '공급가액': 1}]
        view = ns['build_offset_view'](audit, '상호')
        self.assertEqual(view.loc[0, '거래처'], '공급자')
        view = ns['build_offset_view'](audit, '상호.1')
        self.assertEqual(view.loc[0, '거래처'], '우리회사')
    def test_no_offset_table_when_none(self):
        r,_=run_case([row()],[row()])
        fake=self.render(r)
        self.assertEqual(fake.tables,[])
    def test_stale_result_disappears_on_removal(self):
        r,_=run_case([row()],[row()])
        fake=FakeStreamlit(r)
        fake.session_state['sales_files']=('old','old')
        ns['st']=fake
        ns['render_invoice_section']('매출','홈택스','전산','시작','sales',True,'sales')
        self.assertIsNone(fake.session_state['sales'])
        self.assertEqual(fake.downloads,[])
    def test_empty_is_not_success(self):
        r,_=run_case([],[])
        fake=self.render(r)
        self.assertFalse(any(t=='success' for t,_ in fake.messages))
        self.assertTrue(any('비교할 자료가 없습니다' in msg for _,msg in fake.messages))

if __name__ == '__main__':
    unittest.main()
