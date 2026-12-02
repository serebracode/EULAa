"""Static/package and isolated AppleScript tests. Does not launch Microsoft Word.
Requires oletools for independent MS-OVBA source extraction.
"""
import base64
import hashlib
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parents[1]
ARTIFACT = Path(os.environ.get('STF_DOTM', ROOT / 'release/native/STFLicenseBuilder.dotm'))

class NativePackageTests(unittest.TestCase):
    def test_real_dotm_and_vba_relationship(self):
        with zipfile.ZipFile(ARTIFACT) as z:
            types = ET.fromstring(z.read('[Content_Types].xml'))
            main = next(n for n in types if n.get('PartName') == '/word/document.xml')
            self.assertEqual(main.get('ContentType'), 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml')
            self.assertTrue(z.read('word/vbaProject.bin').startswith(bytes.fromhex('D0CF11E0A1B11AE1')))
            rels = ET.fromstring(z.read('word/_rels/document.xml.rels'))
            self.assertTrue(any(r.get('Type','').endswith('/vbaProject') for r in rels))
            for name in z.namelist():
                if name.endswith('.rels'):
                    self.assertFalse(any(r.get('TargetMode') == 'External' for r in ET.fromstring(z.read(name))))

    def test_word_host_module_and_mac_references(self):
        import io
        import olefile
        from oletools.olevba import decompress_stream
        with zipfile.ZipFile(ARTIFACT) as z:
            with olefile.OleFileIO(io.BytesIO(z.read('word/vbaProject.bin'))) as ole:
                project = ole.openstream('PROJECT').read().decode('cp1251')
                self.assertIn('Document=ThisDocument/&H00000000\r\n', project)
                self.assertNotIn('Class=ThisDocument', project)
                host = decompress_stream(ole.openstream('VBA/ThisDocument').read()).decode('cp1251')
                self.assertIn('Attribute VB_PredeclaredId = True', host)
                self.assertIn('Attribute VB_Exposed = True', host)
                directory = decompress_stream(ole.openstream('VBA/dir').read())
                import struct
                fixture = json.loads((ROOT/'tests/fixtures/word-mac-native-references.json').read_text())
                normal = bytes.fromhex(fixture['normal_record_hex'])
                office = bytes.fromhex(fixture['office_record_hex'])
                expected = normal + office
                start = directory.index(normal[:12])
                self.assertEqual(directory[start:start+len(expected)], expected)
                self.assertEqual(directory.count(b'*\\H{'), 3)
                self.assertEqual(directory.count(b'*\\G{'), 1)
                self.assertIn(b'*\\G{00000000-0000-0000-0000-000000000000}#0.0#0##', directory)
                self.assertNotIn(b'/Applications/', directory)
                self.assertNotIn(b'MSO.DLL', directory)
                self.assertEqual(struct.unpack_from('<I', directory, 6)[0], fixture['syskind'])
                self.assertEqual(struct.unpack_from('<H', directory, 10)[0], 2)
                self.assertIn(bytes.fromhex('0300020000001727'), directory)
                for name in (ROOT/'native/vba').glob('*'):
                    source = decompress_stream(ole.openstream('VBA/' + name.stem).read())
                    self.assertTrue(source.endswith(b'\r\n'), name.name)
                    self.assertNotIn(b'\n', source.replace(b'\r\n', b''), name.name)

    def test_word_supplemental_macro_catalog(self):
        with zipfile.ZipFile(ARTIFACT) as z:
            rels = ET.fromstring(z.read('word/_rels/vbaProject.bin.rels'))
            self.assertTrue(any(r.get('Type') == 'http://schemas.microsoft.com/office/2006/relationships/wordVbaData' and r.get('Target') == 'vbaData.xml' for r in rels))
            types = ET.fromstring(z.read('[Content_Types].xml'))
            self.assertTrue(any(r.get('PartName') == '/word/vbaData.xml' and r.get('ContentType') == 'application/vnd.ms-word.vbaData+xml' for r in types))
            ns = 'http://schemas.microsoft.com/office/word/2006/wordml'
            catalog = ET.fromstring(z.read('word/vbaData.xml'))
            self.assertEqual(catalog.tag, '{%s}vbaSuppData' % ns)
            expected = set()
            for module in (ROOT/'native/vba').glob('*.bas'):
                for name in re.findall(r'(?im)^Public Sub ([A-Za-z_][A-Za-z_0-9]*)\s*\(', module.read_text()):
                    expected.add('STFLicenseBuilder.' + module.stem + '.' + name)
            actual = []
            for macro in catalog.findall('.//{%s}mcd' % ns):
                name = macro.get('{%s}name' % ns)
                actual.append(name)
                self.assertEqual(macro.get('{%s}macroName' % ns), name.upper())
                self.assertEqual(macro.get('{%s}bEncrypt' % ns), '00')
                self.assertEqual(macro.get('{%s}cmg' % ns), '56')
            self.assertEqual(set(actual), expected)
            self.assertEqual(len(actual), len(expected))

    def test_independent_vba_extraction_preserves_every_module_and_russian(self):
        from oletools.olevba import VBA_Parser
        parser = VBA_Parser(str(ARTIFACT))
        found = {}
        try:
            for _, _, name, code in parser.extract_macros():
                if isinstance(code, bytes): code = code.decode('cp1251')
                found[name] = code.replace('\r\n', '\n').strip()
        finally:
            parser.close()
        sources = list((ROOT / 'native/vba').glob('*.bas')) + list((ROOT / 'native/vba').glob('*.cls')) + list((ROOT / 'native/forms').glob('*.frm'))
        self.assertEqual(len(found), len(sources))
        for source in sources:
            self.assertIn(source.name, found)
            self.assertTrue(found[source.name].endswith(source.read_text().replace('\r\n','\n').strip()), source.name)
        self.assertIn('белорусский рубль', found['STFMoney.bas'])
        self.assertIn('Диагностика VBA', found['STFDiagnostics.bas'])
        self.assertIn('Теперь можно', found['STFDiagnostics.bas'])
        self.assertIn('Public WithEvents App As Word.Application', found['CSTFEvents.cls'])

    def test_ribbon_dispatch_has_no_missing_or_duplicate_commands(self):
        ribbon = ET.parse(ROOT / 'native/customUI/customUI14.xml')
        ns = {'r':'http://schemas.microsoft.com/office/2009/07/customui'}
        buttons = ribbon.findall('.//r:button', ns)
        ids = [n.get('id') for n in buttons if n.get('id') != 'stfDiagnostics']
        self.assertGreater(len(ids), 20)
        self.assertEqual(len(ids), len(set(ids)))
        dispatch = (ROOT / 'native/vba/STFCore.bas').read_text()
        self.assertEqual(set(ids), set(re.findall(r'Case "(stf[^"]+)"', dispatch)))
        self.assertTrue(all(n.get('onAction') == ('STFDiagnostics.STF_DiagnosticAction' if n.get('id') == 'stfDiagnostics' else 'STFCore.STF_OnAction') for n in buttons))

    def test_ribbon_embedded_icons_and_compact_layout(self):
        import posixpath
        ns = {'r':'http://schemas.microsoft.com/office/2009/07/customui'}
        ribbon = ET.parse(ROOT/'native/customUI/customUI14.xml')
        self.assertGreaterEqual(len(ribbon.findall('.//r:menu', ns)), 5)
        self.assertEqual([b.get('id') for b in ribbon.findall('.//r:group[@id="stfAssembly"]/r:button', ns)], ['stfNew','stfSave'])
        with zipfile.ZipFile(ARTIFACT) as z:
            rootrels = ET.fromstring(z.read('_rels/.rels'))
            part = next(r.get('Target').lstrip('/') for r in rootrels if r.get('Type','').endswith('/ui/extensibility'))
            relationships = ET.fromstring(z.read(posixpath.dirname(part)+'/_rels/'+posixpath.basename(part)+'.rels'))
            images = {r.get('Id'):r.get('Target') for r in relationships}
            for node in ribbon.iter():
                if node.get('image'):
                    target = images[node.get('image')]
                    path = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
                    self.assertTrue(z.read(path).startswith(b'\x89PNG\r\n\x1a\n'))
        self.assertEqual(ribbon.getroot().get('onLoad'), 'STFCore.STF_OnRibbonLoad')
        state = ribbon.find('.//r:button[@id="stfSyncState"]', ns)
        self.assertEqual(state.get('getLabel'), 'STFSync.STF_SyncStateLabel')

    def test_vba_declarations_do_not_use_reserved_type_names(self):
        # MS-VBAL 3.3.5.2: type keywords cannot be unescaped parameter names.
        reserved = r'Boolean|Byte|Currency|Date|Double|Integer|Long|LongLong|LongPtr|Single|String|Variant'
        for source in list((ROOT / 'native/vba').glob('*')) + list((ROOT / 'native/forms').glob('*.frm')):
            code = re.sub(r'"(?:""|[^"])*"', '""', source.read_text())
            self.assertIsNone(re.search(r'\b(?:ByVal|ByRef)\s+(' + reserved + r')\s+As\b', code, re.I), source.name)
            for declaration in re.findall(r'(?im)^\s*(?:Dim|Static|Public|Private)\s+([^\n]+)', code):
                for name in re.findall(r'(?:^|,)\s*(\w+)\s*(?:\([^)]*\))?\s+As\b', declaration):
                    self.assertIsNone(re.fullmatch(reserved, name, re.I), source.name + ': ' + name)

    def test_word_money_avoids_scale_identifier(self):
        # Word Mac rejected the declaration and all bare scale uses in user compilation.
        source = (ROOT/'native/vba/STFMoney.bas').read_text()
        self.assertIsNone(re.search(r'\bscale\b', source, re.I))

    def test_vba_packaging_limits_and_encoding(self):
        for source in list((ROOT / 'native/vba').glob('*')) + list((ROOT / 'native/forms').glob('*.frm')):
            text = source.read_text(); text.encode('mac_cyrillic')
            self.assertLessEqual(max(map(len,text.splitlines())), 1023, source.name)
            continued = 0
            for line in text.splitlines():
                continued = continued + 1 if line.rstrip().endswith(' _') else 0
                self.assertLess(continued, 25, source.name)
            self.assertEqual(len(re.findall(r'(?im)^\s*(?:Public |Private )?(?:Sub|Function)\b',text)), len(re.findall(r'(?im)^\s*End (?:Sub|Function)\b',text)), source.name)

    def test_no_electron_http_bridge_or_macro_trust_override(self):
        for path in ['electron','src','package.json','public/office/manifest.xml','vite.config.ts']:
            self.assertFalse((ROOT/path).exists(), path)
        source = '\n'.join(p.read_text() for p in (ROOT/'native/vba').glob('*'))
        self.assertNotIn('localhost',source.lower())
        self.assertNotIn('http://',source.lower().replace('http://schemas.microsoft.com/office/2009/07/customui',''))
        post = (ROOT/'native/macos/postinstall').read_text()
        self.assertNotIn('LaunchAgent',post.replace('launch agent',''))
        self.assertNotIn('defaults write',post)
        self.assertIn('STFLicenseBuilder.dotm',post)
        helper = (ROOT/'native/macos/STFSync.applescript').read_text()
        self.assertNotIn('--insecure',helper)
        self.assertNotIn('--location',helper)
        self.assertIn('--config ',helper)
        self.assertIn(' --connect-timeout 10',helper)

    def test_legal_documents_unchanged_from_starting_commit(self):
        for name, expected in json.loads((ROOT/'tests/legal-original-sha256.json').read_text()).items():
            self.assertEqual(expected, hashlib.sha256((ROOT/'docs'/name).read_bytes()).hexdigest())

MOCK = '''
property fixtureRoot : "__FIXTURE__"
property testMode : "__MODE__"
property putCount : 0
on getToken()
    return "ghp_FAKE_TEST_ONLY"
end getToken
on requestJSON(methodName, route, bodyObject, tokenValue, tempPath)
    set shaA to "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"
    set shaB to "bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb"
    if testMode is "offline" then error "offline simulated"
    if route is "/repos/test/archive" then
        if testMode is "public" then return {200, parseJSON("{\\"private\\":false,\\"default_branch\\":\\"main\\"}")}
        return {200, parseJSON("{\\"private\\":true,\\"default_branch\\":\\"main\\"}")}
    end if
    if route contains "/git/ref/heads/" then
        if route contains "/heads/main" then error "main requested"
        return {200, parseJSON("{\\"object\\":{\\"sha\\":\\"commit\\"}}")}
    end if
    if route contains "/git/commits/" then return {200, parseJSON("{\\"tree\\":{\\"sha\\":\\"tree\\"}}")}
    if route contains "/git/trees/" then
        set treeObject to parseJSON("{\\"truncated\\":false,\\"tree\\":[]}")
        if testMode is not in {"upload", "offline", "public"} then
            set entryObject to dictionary()
            entryObject's setObject:"library/templates/contract.docx" forKey:"path"
            entryObject's setObject:"blob" forKey:"type"
            if testMode is in {"race", "unchanged"} then
                entryObject's setObject:shaA forKey:"sha"
            else
                entryObject's setObject:shaB forKey:"sha"
            end if
            set arrayObject to current application's NSMutableArray's array()
            arrayObject's addObject:entryObject
            treeObject's setObject:arrayObject forKey:"tree"
        end if
        return {200, treeObject}
    end if
    if route contains "/git/blobs/" then
        set blobObject to dictionary()
        blobObject's setObject:"base64" forKey:"encoding"
        blobObject's setObject:(readText(fixtureRoot & "/blob.base64")) forKey:"content"
        return {200, blobObject}
    end if
    if route contains "/contents/" and methodName is "GET" then
        return {200, parseJSON("{\\"sha\\":\\"bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb\\"}")}
    end if
    if route contains "/contents/" and methodName is "PUT" then
        set putCount to putCount + 1
        if (bodyObject's objectForKey:"branch") as text is not "codex/word-library" then error "wrong branch"
        if testMode is "race" then return {409, dictionary()}
        return {201, parseJSON("{\\"content\\":{\\"sha\\":\\"cccccccccccccccccccccccccccccccccccccccc\\"}}")}
    end if
    error "Unexpected mocked request: " & route
end requestJSON
'''

def fixture_docx(text):
    from docx import Document
    import io
    d = Document(); d.add_paragraph(text)
    out = io.BytesIO(); d.save(out); return out.getvalue()

@unittest.skipUnless(sys.platform == 'darwin','AppleScript tests require macOS')
class AppleScriptSyncTests(unittest.TestCase):
    def run_helper(self, mode, baseline=None, local=True, action='sync', choice='local'):
        with tempfile.TemporaryDirectory(prefix='stf-native-test-') as temp:
            root = Path(temp)
            for folder in ['templates','incoming','conflicts']: (root/folder).mkdir()
            local_bytes = fixture_docx('LOCAL TEST')
            remote_bytes = fixture_docx('REMOTE TEST') if mode != 'corrupt' else b'NOT A DOCX FILE'
            if local: (root/'templates/contract.docx').write_bytes(local_bytes)
            (root/'sync-manifest.tsv').write_text('templates\tcontract\ttemplates/contract.docx\n' if local else '')
            (root/'blob.base64').write_text(base64.b64encode(remote_bytes).decode())
            local_hash = hashlib.sha256(local_bytes).hexdigest()
            if baseline is not None:
                old_hash = local_hash if baseline == 'clean' else 'old-hash'
                record_map = {'library/templates/contract.docx':{'sha':'a'*40,'hash':old_hash}}
                if baseline == 'with-pending':
                    record_map['library/modules/other.docx'] = {'sha':'a'*40,'hash':'other','pending':True,'incoming':'modules__other__'+'a'*40+'.docx'}
                (root/'sync-state.json').write_text(json.dumps({'scope':'test/archive@codex/word-library','records':record_map}))
            script = (ROOT/'native/macos/STFSync.applescript').read_text()
            for handler in ['getToken','requestJSON']:
                script = re.sub(r'(?ms)^on '+handler+r'\(.*?^end '+handler+r'\s*\n','',script)
            script += MOCK.replace('__FIXTURE__',str(root)).replace('__MODE__',mode)
            compiled = root/'Helper.scpt'; source = root/'Helper.applescript'; source.write_text(script)
            subprocess.run(['osacompile','-o',str(compiled),str(source)],check=True,capture_output=True)
            if action in ('sync', 'sync-ack', 'main'):
                call = f'set answerValue to helperObject\'s syncLibrary("{root}" & tab & "test" & tab & "archive" & tab & "codex/word-library")'
            else:
                call = f'set answerValue to helperObject\'s resolveConflict("{root}" & tab & "test" & tab & "archive" & tab & "codex/word-library" & tab & "templates" & tab & "contract" & tab & "' + 'b'*40 + f'" & tab & "{choice}")'
            if action == 'main':
                call = call.replace('codex/word-library', 'main')
            if action in ('sync-ack', 'resolve-ack'):
                call += f'\nset ackResult to helperObject\'s ackIncoming("{root}")'
            runner = root/'run.applescript'
            runner.write_text(f'set helperObject to load script (POSIX file "{compiled}")\n{call}\nreturn answerValue & "|PUTS=" & (helperObject\'s putCount as text)')
            response = subprocess.run(['osascript',str(runner)],capture_output=True,text=True,check=True).stdout.strip()
            state = json.loads((root/'sync-state.json').read_text()) if (root/'sync-state.json').exists() else None
            result = {'response':response,'state':state,'local':(root/'templates/contract.docx').read_bytes() if local else None,'local_hash':local_hash,'inbox':(root/'incoming-list.tsv').read_text() if (root/'incoming-list.tsv').exists() else '', 'conflicts':[p.read_bytes() for p in (root/'conflicts').glob('*.docx')], 'remote':remote_bytes, 'original':local_bytes}
            return result

    def test_new_local_docx_uploads_to_explicit_data_branch(self):
        r=self.run_helper('upload')
        self.assertIn('PUTS=1',r['response'])
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['sha'],'c'*40)
        self.assertEqual(r['local'],r['original'])

    def test_conflict_preserves_both_versions_without_upload(self):
        r=self.run_helper('conflict',baseline='dirty')
        self.assertIn('Конфликт',r['response']); self.assertIn('PUTS=0',r['response'])
        self.assertEqual(r['local'],r['original']); self.assertIn(r['remote'],r['conflicts'])
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['sha'],'a'*40)

    def test_clean_remote_update_is_pending_until_word_acknowledges(self):
        r=self.run_helper('download',baseline='clean')
        self.assertIn('Получено',r['response']); self.assertIn('PUTS=0',r['response'])
        self.assertTrue(r['state']['records']['library/templates/contract.docx']['pending'])
        self.assertIn('contract',r['inbox']); self.assertEqual(r['local'],r['original'])

    def test_word_acknowledgement_clears_pending_without_changing_docx(self):
        r=self.run_helper('download',baseline='clean',action='sync-ack')
        self.assertNotIn('ERROR:',r['response'])
        self.assertNotIn('pending',r['state']['records']['library/templates/contract.docx'])
        self.assertEqual(r['inbox'],'')
        self.assertEqual(r['local'],r['original'])

    def test_server_race_does_not_mark_upload_as_clean(self):
        r=self.run_helper('race',baseline='dirty')
        self.assertIn('HTTP 409',r['response'])
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['sha'],'a'*40)
        self.assertEqual(r['local'],r['original'])

    def test_offline_never_changes_local_docx(self):
        r=self.run_helper('offline')
        self.assertIn('ERROR:',r['response']); self.assertIn('offline',r['response'])
        self.assertEqual(r['local'],r['original']); self.assertIsNone(r['state'])

    def test_main_is_rejected_before_any_upload(self):
        r=self.run_helper('upload',action='main')
        self.assertIn('ERROR:',r['response']); self.assertIn('PUTS=0',r['response'])
        self.assertEqual(r['local'],r['original']); self.assertIsNone(r['state'])

    def test_corrupt_remote_docx_never_enters_library(self):
        r=self.run_helper('corrupt',baseline='clean')
        self.assertIn('ERROR:',r['response']); self.assertEqual(r['local'],r['original'])
        self.assertEqual(r['inbox'],'')
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['sha'],'a'*40)

    def test_public_repository_rejected_before_upload(self):
        r=self.run_helper('public')
        self.assertIn('ERROR:',r['response']); self.assertIn('приватный',r['response'])
        self.assertIn('PUTS=0',r['response'])

    def test_accept_remote_archives_local_and_requires_word_ack(self):
        r=self.run_helper('download',baseline='dirty',action='resolve',choice='remote')
        self.assertNotIn('ERROR:',r['response']); self.assertIn(r['original'],r['conflicts'])
        self.assertTrue(r['state']['records']['library/templates/contract.docx']['pending'])
        self.assertEqual(r['local'],r['original'])

    def test_resolution_acknowledges_only_accepted_files(self):
        r=self.run_helper('download',baseline='with-pending',action='resolve-ack',choice='remote')
        self.assertNotIn('ERROR:',r['response'])
        records=r['state']['records']
        self.assertNotIn('pending',records['library/templates/contract.docx'])
        self.assertTrue(records['library/modules/other.docx']['pending'])

    def test_accept_local_updates_ancestor_but_keeps_remote_copy(self):
        r=self.run_helper('download',baseline='dirty',action='resolve',choice='local')
        self.assertNotIn('ERROR:',r['response']); self.assertIn(r['remote'],r['conflicts'])
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['sha'],'b'*40)
        self.assertEqual(r['state']['records']['library/templates/contract.docx']['hash'],'')
        self.assertEqual(r['local'],r['original'])

if __name__ == '__main__': unittest.main(verbosity=2)
