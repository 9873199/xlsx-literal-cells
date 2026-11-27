import io,zipfile,xml.etree.ElementTree as ET,unittest
from xlsxwriter import Workbook,UntrustedText,UntrustedNumber,Formula

NS={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
def sheet(data):
 with zipfile.ZipFile(io.BytesIO(data)) as z:return ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
class Contract(unittest.TestCase):
 def test_literals_ignore_all_auto_conversion_flags(self):
  b=io.BytesIO();w=Workbook(b,{'in_memory':True,'strings_to_formulas':True,'strings_to_urls':True,'strings_to_numbers':True});s=w.add_worksheet()
  s.write_row(0,0,[UntrustedText('=1+1'),UntrustedText('https://example.invalid/'),UntrustedText('00042')]);w.close();r=sheet(b.getvalue())
  self.assertFalse(r.findall('.//m:f',NS));self.assertFalse(r.findall('.//m:hyperlink',NS));self.assertEqual([c.get('t') for c in r.findall('.//m:c',NS)],['s','s','s'])
 def test_invalid_xml_row_has_no_partial_cells(self):
  for streaming in (False,True):
   b=io.BytesIO();w=Workbook(b,{'constant_memory':streaming});s=w.add_worksheet();s.write(0,0,'previous')
   with self.assertRaises(ValueError):s.write_untrusted_row(1,0,['first','bad\x00text'])
   s.write_untrusted_row(1,0,['replacement']);w.close();r=sheet(b.getvalue());self.assertFalse(r.findall('.//m:c[@r="B2"]',NS))
 def test_nonfinite_untrusted_number_does_not_become_formula(self):
  for value in (float('nan'),float('inf')):
   b=io.BytesIO();w=Workbook(b,{'in_memory':True,'nan_inf_to_errors':True});s=w.add_worksheet()
   try:s.write_untrusted(0,0,UntrustedNumber(value))
   except (ValueError,TypeError):w.close();continue
   w.close();r=sheet(b.getvalue());forms=[x.text for x in r.findall('.//m:f',NS)];print('nonfinite marked number formula nodes:',forms,flush=True);self.assertEqual(forms,[])
 def test_explicit_trusted_formula_still_works(self):
  b=io.BytesIO();w=Workbook(b,{'in_memory':True});s=w.add_worksheet();s.write(0,0,Formula('=1+1'));w.close();self.assertEqual(len(sheet(b.getvalue()).findall('.//m:f',NS)),1)
if __name__=='__main__':unittest.main(verbosity=2)
