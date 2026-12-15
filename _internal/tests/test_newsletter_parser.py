"""Execute actual VBA parser branches via vb2py 0.4.1 on Python 3.9-3.11.

Only VBA language mechanics missing from the translator are adapted below.
Windows Excel compilation, COM and event/clipboard checks remain separate.
"""
import re
import json
import unittest
from pathlib import Path
try:
    from vb2py.vbparser import convertVBtoPython
except ImportError:
    raise unittest.SkipTest('Supplementary source tests need vb2py==0.4.1 on Python 3.9-3.11')

ROOT=Path(__file__).resolve().parents[1]
source=(ROOT / '0_excel_macro/src/NewsletterParser.bas').read_text(encoding='utf-8')
names=['NormalizeInputText','NormalizeKey','IsURLLabel','SplitFieldLine','ExtractRequestURL','AddURLs','FindURLStart','ReadURLToken','ExtractURL','NormalizeKotraURL']
blocks=[]
for name in names:
    match=re.search(r'(?ms)^(?:Public|Private) (Function|Sub) '+name+r'\(.*?^End \1',source)
    blocks.append(match.group())
code=convertVBtoPython('\n\n'.join(blocks))
# vb2py does not implement VBA return defaults or ByRef. Adapt these language
# mechanics only; every parsing branch above comes from the actual VBA source.
for name in names:
    match=re.search(r'(?ms)^def (?:__)?'+name+r'\(.*?(?=^def |\Z)',code)
    block=match.group()
    default='0' if name=='FindURLStart' else ('False' if name in ['IsURLLabel','SplitFieldLine'] else "''")
    block=block.replace('_ret = None','_ret = '+default)
    block=block.replace('__FindURLStart()', '_ret')
    if name=='SplitFieldLine': block=block.replace('return _ret','return _ret, key, value')
    if name=='ReadURLToken': block=block.replace('return _ret','return _ret, position')
    code=code[:match.start()]+block+code[match.end():]
code=code.replace('        if __SplitFieldLine(CStr(line), key, value):', '        matched, key, value = __SplitFieldLine(CStr(line), key, value)\n        if matched:')
code=code.replace('candidate = __ReadURLToken(value, position)', 'candidate, position = __ReadURLToken(value, position)')
code=code.replace('_ret = __ReadURLToken(__NormalizeInputText(value), position)', '_ret, position = __ReadURLToken(__NormalizeInputText(value), position)')
code=code.replace('urls.Count','urls.Count()')
scope={}
exec(code,scope)
from vb2py import vbconstants
scope.update(vars(vbconstants))
scope.update({'vbCrLf':'\r\n','vbCr':'\r','vbLf':'\n','vbTab':'\t','vbBinaryCompare':0,'vbTextCompare':1,'vbObjectError':-2147221504})
def instr(*args):
    start,text,sub,compare=(1,*args,0) if len(args)==2 else (*args,0) if len(args)==3 else args
    if compare: text,sub=text.lower(),sub.lower()
    return text.find(sub,start-1)+1
def replace(value,old,new,start=1,count=-1,compare=0):
    value=value[start-1:]
    if compare: return re.sub(re.escape(old),lambda _:new,value,count=0 if count<0 else count,flags=re.I)
    return value.replace(old,new,count)
class VBError:
    @staticmethod
    def Raise(number,source,description): raise ValueError(description)
scope.update(InStr=instr,Replace=replace,Err=VBError,VBGetMissingArgument=lambda *args:None)

class ParserTests(unittest.TestCase):
    def test_url_fixtures(self):
        cases=json.loads((ROOT / 'tests/fixtures/newsletter_urls.json').read_text(encoding='utf-8'))
        for case in cases:
            with self.subTest(case=case['name']):
                if case.get('error'):
                    with self.assertRaisesRegex(ValueError,'URL'):
                        scope['ExtractRequestURL'](case['input'])
                else:
                    self.assertEqual(scope['ExtractRequestURL'](case['input']),case['expected'])


if __name__=='__main__':
    unittest.main()
