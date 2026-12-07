"""Exercise the compiled HTTPS helper without installing trust, a manifest, or launching Word."""
from pathlib import Path
import hashlib,http.client,json,os,selectors,shutil,ssl,subprocess,tempfile,time,unittest
ROOT=Path(__file__).resolve().parents[2]
APP=ROOT/'release/local-panel/License Builder Local Panel.app'
BINARY=APP/'Contents/MacOS/LocalPanel'
WEB=APP/'Contents/Resources/web'
class LocalPanelTests(unittest.TestCase):
 @classmethod
 def setUpClass(cls):
  cls.temp=tempfile.TemporaryDirectory(prefix='lb-probe-test-');cls.folder=Path(cls.temp.name)
  cls.before=subprocess.run(['/usr/bin/security','list-keychains','-d','user'],capture_output=True).stdout
  result=subprocess.run([str(BINARY),'--certificate',str(cls.folder/'credentials')],capture_output=True,text=True,timeout=20)
  if result.returncode:raise RuntimeError(result.stderr)
  cls.context=ssl.create_default_context(cafile=str(cls.folder/'credentials/cert.pem'))
  cls.web=cls.folder/'web';shutil.copytree(WEB,cls.web)
  (cls.folder/'outside.js').write_text('private-key-fixture')
  (cls.web/'escape.js').symlink_to(cls.folder/'outside.js')
  cls.log=open(cls.folder/'server.log','w')
  cls.process=subprocess.Popen([str(BINARY),'--serve',str(cls.web),str(cls.folder/'credentials')],stdout=cls.log,stderr=cls.log)
  for _ in range(100):
   try:
    conn=http.client.HTTPSConnection('localhost',43127,context=cls.context,timeout=.2);conn.request('GET','/health');r=conn.getresponse();data=r.read();conn.close()
    if r.status==200 and json.loads(data)['service']=='LicenseBuilderLocalProbe':return
   except (OSError,ValueError):pass
   time.sleep(.05)
  cls.process.terminate();cls.process.wait(timeout=5);raise RuntimeError((cls.folder/'server.log').read_text())
 @classmethod
 def tearDownClass(cls):
  cls.process.terminate();cls.process.wait(timeout=5);cls.log.close()
  after=subprocess.run(['/usr/bin/security','list-keychains','-d','user'],capture_output=True).stdout
  assert after==cls.before,'Test changed keychain search list'
  cls.temp.cleanup()
 def request(self,path,method='GET',host=None):
  conn=http.client.HTTPSConnection('localhost',43127,context=self.context,timeout=3)
  conn.request(method,path,headers={'Host':host} if host else {})
  response=conn.getresponse();result=response.status,dict(response.getheaders()),response.read();conn.close();return result
 def test_real_https_and_strict_external_resource_policy(self):
  code,headers,data=self.request('/')
  self.assertEqual(code,200);self.assertIn(b'vendor/office.js',data)
  self.assertIn("connect-src 'self'",headers['Content-Security-Policy'])
  self.assertIn("script-src 'self'",headers['Content-Security-Policy'])
  self.assertEqual(headers['Cache-Control'],'no-store')
 def test_entire_pinned_sdk_snapshot_matches_local_bytes(self):
  lock=json.loads((WEB/'vendor/snapshot.json').read_text())
  for item in lock['files']:
   code,_,data=self.request('/vendor/'+item['path'])
   self.assertEqual(code,200,item['path']);self.assertEqual(hashlib.sha256(data).hexdigest(),item['sha256'])
 def test_traversal_wrong_host_and_mutating_requests_rejected(self):
  for path in ['/../password','/%2e%2e/password','/vendor/%2e%2e/%2e%2e/password','/.hidden','/x%00.js']:
   self.assertEqual(self.request(path)[0],403,path)
  self.assertEqual(self.request('/',host='example.com:43127')[0],403)
  self.assertEqual(self.request('/','POST')[0],405)
 def test_head_and_missing_files(self):
  code,headers,data=self.request('/panel.js','HEAD');self.assertEqual(code,200);self.assertEqual(data,b'');self.assertGreater(int(headers['Content-Length']),10)
  self.assertEqual(self.request('/vendor/missing.js')[0],404)
 def test_certificate_is_local_scoped_and_key_is_private(self):
  result=subprocess.run(['/usr/bin/openssl','x509','-in',str(self.folder/'credentials/cert.pem'),'-text','-noout'],capture_output=True,text=True,check=True)
  self.assertIn('DNS:localhost, IP Address:127.0.0.1',result.stdout)
  self.assertIn('CA:FALSE',result.stdout)
  self.assertEqual((self.folder/'credentials/key.pem').stat().st_mode & 0o777,0o600)
 def test_symlink_cannot_escape_served_root(self):
  code,_,data=self.request('/escape.js')
  self.assertEqual(code,404);self.assertNotIn(b'private-key-fixture',data)
 def test_manifest_has_separate_id_readonly_permission_and_only_loopback(self):
  from xml.etree import ElementTree as E
  xml=E.parse(ROOT/'experiments/local-panel/manifest.xml');ns={'o':'http://schemas.microsoft.com/office/appforoffice/1.1'}
  self.assertEqual(xml.findtext('o:Permissions',namespaces=ns),'ReadDocument')
  self.assertEqual(xml.findtext('o:Id',namespaces=ns),'72f2ada4-6ddb-456f-8f8d-4c409e1281c8')
  for node in xml.iter():
   for value in node.attrib.values():
    if value.startswith('https://'):self.assertTrue(value.startswith('https://localhost:43127/'))
if __name__=='__main__':unittest.main(verbosity=2)
