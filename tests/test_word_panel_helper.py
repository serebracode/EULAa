"""The local helper of the Word panel: HTTPS, pages, the local API, the manifest and GitHub.

Builds the helper from its sources with the Swift compiler and runs it headless on a free port
with a certificate and a library of its own. Nothing of the user's Word, library or trust
settings is touched: the manifest goes to a temporary folder, and the one keychain entry a
test makes is removed again at its end.

Runs anywhere with Xcode's command line tools: python3 -m unittest tests.test_word_panel_helper
"""
from pathlib import Path
import base64, hashlib, http.client, http.server, json, os, platform, re, shutil, socket, ssl, subprocess, tempfile, threading, time, unicodedata, unittest, zipfile
from xml.etree import ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
SOURCES = sorted((ROOT / 'word-panel/macos').glob('*.swift'))
MANIFEST = ROOT / 'word-panel/manifest.xml'
WEB = ROOT / 'word-panel/web'
APP = '{http://schemas.microsoft.com/office/appforoffice/1.1}'
NS = {'ov': 'http://schemas.microsoft.com/office/taskpaneappversionoverrides', 'bt': 'http://schemas.microsoft.com/office/officeappbasictypes/1.0'}
SHARED = {}  # one build for every class in this module
GITHUB = 'https://api.github.com'


def swift_compiler():
    if os.environ.get('LB_HELPER_BIN'): return True
    try:
        found = subprocess.run(['/usr/bin/xcrun', '--find', 'swiftc'], capture_output=True, text=True, timeout=120)
    except (OSError, subprocess.SubprocessError):
        return False
    return found.returncode == 0 and 'swiftc' in found.stdout


def build():
    """The helper built from the current sources, kept between runs while they do not change."""
    if 'binary' in SHARED: return SHARED['binary']
    if os.environ.get('LB_HELPER_BIN'): return SHARED.setdefault('binary', Path(os.environ['LB_HELPER_BIN']))
    folder = Path(tempfile.gettempdir()) / 'licensebuilder-helper-test'
    binary = folder / 'LicenseBuilderHelper'
    newest = max(path.stat().st_mtime for path in SOURCES)
    if not binary.exists() or binary.stat().st_mtime < newest:
        folder.mkdir(parents=True, exist_ok=True)
        arch = 'arm64' if platform.machine() == 'arm64' else 'x86_64'
        built = subprocess.run(['/usr/bin/xcrun', 'swiftc', '-target', arch + '-apple-macosx15.0', '-module-cache-path', str(folder / 'modules'), *map(str, SOURCES), '-o', str(binary)],
                               capture_output=True, text=True, timeout=1200)
        if built.returncode: raise AssertionError('The helper does not build:\n' + built.stderr[-4000:])
    return SHARED.setdefault('binary', binary)


def free_port():
    with socket.socket() as probe:
        probe.bind(('127.0.0.1', 0))
        return probe.getsockname()[1]


def start(binary, web, state, library, port, api_origin=None, seed=None, environment=None):
    """The helper as a script starts it; gives the process and the port it reports."""
    extra = ([api_origin] if api_origin else []) + ([str(seed)] if seed else [])
    if seed and not api_origin: extra = [GITHUB, str(seed)]  # the position of the starter library is after the origin
    env = dict(os.environ, **environment) if environment else None
    process = subprocess.Popen([str(binary), '--serve', str(web), str(state), str(library), str(port)] + extra, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, env=env)
    deadline, lines = time.time() + 60, []
    while time.time() < deadline:
        line = process.stdout.readline()
        if not line: break
        lines.append(line.strip())
        if line.startswith('READY'): return process, int(re.search(r'localhost:(\d+)', line).group(1))
    process.kill()
    raise AssertionError('The helper did not start: ' + ' | '.join(lines))


def stop(process):
    process.terminate()
    try: process.wait(timeout=20)
    except subprocess.TimeoutExpired: process.kill()
    process.stdout.close()


def certificate(folder):
    """A certificate of the test's own in a folder of the test's own."""
    made = subprocess.run([str(build()), '--certificate', str(folder)], capture_output=True, text=True, timeout=120)
    assert made.returncode == 0, made.stderr
    return subprocess.run(['/usr/bin/openssl', 'x509', '-in', str(folder / 'cert.pem'), '-noout', '-subject', '-dates', '-text'], capture_output=True, text=True).stdout


def b64(data):
    return base64.b64encode(data).decode()


def pinned(certificate):
    """A TLS context for the test and the digest of the one certificate it must be served.
    The system Python is built on LibreSSL, which takes no self-signed server certificate for an
    anchor; every connection is checked against the digest instead."""
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    context.check_hostname = False
    context.verify_mode = ssl.CERT_NONE
    body = b"".join(line for line in certificate.read_bytes().splitlines() if not line.startswith(b"-"))
    return context, hashlib.sha256(base64.b64decode(body)).hexdigest()


# One request to a running helper. The certificate served is read before the connection closes
# and checked against the digest, whoever the SSL library would take for an anchor.
def call(port, origin, tls, shown, method, path, body=None, headers=None, host=None):
    connection = http.client.HTTPSConnection(host or 'localhost', port, context=tls, timeout=90)
    sent = {'Origin': origin}
    for name, value in (headers or {}).items():
        if value is None: sent.pop(name, None)
        else: sent[name] = value
    payload = None
    if body is not None: payload, sent['Content-Type'] = json.dumps(body).encode(), 'application/json'
    connection.request(method, path, body=payload, headers=sent)
    served = hashlib.sha256(connection.sock.getpeercert(binary_form=True)).hexdigest()
    response = connection.getresponse()
    data, status, head = response.read(), response.status, {name.lower(): value for name, value in response.getheaders()}
    connection.close()
    assert served == shown, 'the certificate served is the one made for this helper'
    return status, head, data


def api_of(port, origin, tls, shown, path, body=None, **options):
    status, head, data = call(port, origin, tls, shown, 'POST', '/api/' + path, {} if body is None else body, **options)
    return status, json.loads(data) if data else {}


class Https(unittest.TestCase):
    """One helper running for the whole class, with a library seeded from a folder of the test."""

    @classmethod
    def setUpClass(cls):
        if not swift_compiler(): raise unittest.SkipTest('The Swift compiler is not installed: Xcode command line tools are needed to build the helper.')
        cls.binary = build()
        cls.work = Path(tempfile.mkdtemp(prefix='lb-helper-test-'))
        cls.addClassCleanup(shutil.rmtree, cls.work, ignore_errors=True)
        for name, body in [('web/index.html', b'<!doctype html><title>panel</title>'), ('web/lb/x.js', b'"use strict";'), ('web/notes.md', b'notes'),
                           ('web/secret.pem', b'-----BEGIN CERTIFICATE-----'), ('web/.hidden', b'hidden'), ('state/.keep', b'')]:
            (cls.work / name).parent.mkdir(parents=True, exist_ok=True)
            (cls.work / name).write_bytes(body)
        certificate(cls.work / 'state')
        for name, body in [('templates/contract.docx', b'seeded'), ('rights/a.docx', b'seeded block'), ('state/settings.json', b'{"seed":true}'), ('state/.DS_Store', b'junk')]:
            (cls.work / 'seed' / name).parent.mkdir(parents=True, exist_ok=True)
            (cls.work / 'seed' / name).write_bytes(body)
        cls.port = free_port()
        cls.origin = 'https://localhost:%d' % cls.port
        cls.tls, cls.shown = pinned(cls.work / 'state/cert.pem')
        cls.library = cls.work / 'library'
        cls.process, cls.port = start(cls.binary, cls.work / 'web', cls.work / 'state', cls.library, cls.port, seed=cls.work / 'seed')
        cls.origin = 'https://localhost:%d' % cls.port
        # A helper started by a script never opens anything on the user's screen. That is made
        # sure of before any test: a build too old to know it is stopped before it could open a file.
        if api_of(cls.port, cls.origin, cls.tls, cls.shown, 'pick', {})[1].get('code') != 'cancelled':
            raise AssertionError('This helper build opens documents and dialogs when started by a script: build it again.')

    @classmethod
    def tearDownClass(cls):
        stop(cls.process)

    def call(self, method, path, body=None, headers=None, host=None):
        return call(self.port, self.origin, self.tls, self.shown, method, path, body, headers, host)

    def api(self, path, body=None, **options):
        return api_of(self.port, self.origin, self.tls, self.shown, path, body, **options)

    # ---- certificate and pages -------------------------------------------------------------------
    def test_the_certificate_is_made_for_localhost_and_lasts_a_year(self):
        text = certificate(self.work / 'another')
        self.assertRegex(text, r'Subject: CN\s*=\s*License Builder Local')
        self.assertIn('DNS:localhost, IP Address:127.0.0.1', text)
        for name in ['cert.pem', 'identity.p12', 'key.pem', 'password']:
            self.assertEqual((self.work / 'another' / name).stat().st_mode & 0o777, 0o600, name)
        before = (self.work / 'another/cert.pem').read_bytes()
        self.assertEqual(subprocess.run([str(self.binary), '--certificate', str(self.work / 'another')], capture_output=True, text=True, timeout=60).returncode, 0)
        self.assertEqual((self.work / 'another/cert.pem').read_bytes(), before, 'a certificate that exists is kept: Word would have to trust a new one')

    def test_the_page_is_served_over_a_verified_tls_connection_with_strict_headers(self):
        # Every connection is checked for the certificate the helper was given (see pinned).
        status, head, data = self.call('GET', '/index.html', headers={'Origin': None})
        self.assertEqual(status, 200)
        self.assertIn(b'<title>panel</title>', data)
        self.assertEqual(head['content-type'], 'text/html; charset=utf-8')
        policy = head['content-security-policy']
        for rule in ["default-src 'none'", "script-src 'self'", "connect-src 'self'", "form-action 'none'", "frame-ancestors 'self'"]:
            self.assertIn(rule, policy)
        self.assertNotIn('https:', policy, 'nothing is loaded from the internet')
        self.assertEqual(head['x-content-type-options'], 'nosniff')
        self.assertEqual(head['referrer-policy'], 'no-referrer')
        self.assertEqual(head['cache-control'], 'no-store')
        status, head, data = self.call('GET', '/')
        self.assertEqual((status, head['content-type']), (200, 'text/html; charset=utf-8'))
        status, head, data = self.call('GET', '/lb/x.js?v=3')
        self.assertEqual((status, head['content-type'], data), (200, 'text/javascript; charset=utf-8', b'"use strict";'))
        status, head, data = self.call('HEAD', '/lb/x.js')
        self.assertEqual((status, data, head['content-length']), (200, b'', '13'))
        self.assertEqual(self.call('GET', '/notes.md')[0], 200, 'a text file of the panel folder is a page file')

    def test_what_the_page_may_not_reach(self):
        for path in ['/../state/cert.pem', '/%2e%2e/state/cert.pem', '/lb/../../state/key.pem', '/.hidden', '/state/.keep', '/secret.pem', '/lb//x.js', '/%5cstate%5ccert.pem',
                     '/missing.js', '/index.html/x', '/state/', '/lb/']:
            status, head, data = self.call('GET', path)
            self.assertEqual(status, 404, path)
            self.assertNotIn(b'BEGIN', data, path)
        link = self.work / 'web/lb/leak.js'
        os.symlink(self.work / 'state/cert.pem', link)
        try:
            self.assertEqual(self.call('GET', '/lb/leak.js')[0], 404, 'a link out of the panel folder leads nowhere')
        finally:
            link.unlink()
        self.assertEqual(self.call('POST', '/index.html', {})[0], 405)
        self.assertEqual(self.call('GET', '/index.html', headers={'Host': 'evil.example:%d' % self.port})[0], 403)
        self.assertEqual(self.call('GET', '/index.html', host='127.0.0.1')[0], 200, 'the loopback address is the same server')

    def test_the_api_answers_its_own_page_only(self):
        self.assertEqual(self.api('library/list', headers={'Origin': None})[0], 403)
        self.assertEqual(self.api('library/list', headers={'Origin': 'https://evil.example'})[0], 403)
        self.assertEqual(self.api('library/list', headers={'Origin': None, 'Referer': self.origin + '/index.html'})[0], 200)
        self.assertEqual(self.call('GET', '/health', headers={'Origin': None})[0], 403)
        status, reply = self.api('nothing/here')
        self.assertEqual((status, reply['code']), (404, 'missing'))
        self.assertEqual(self.call('GET', '/api/library/list')[0], 404)
        self.assertEqual(self.call('PUT', '/api/library/list', {})[0], 404)

    def test_a_body_too_large_is_refused_before_it_is_read(self):
        status, head, data = self.call('POST', '/api/library/write', headers={'Content-Length': '99999999999'})
        self.assertEqual((status, json.loads(data)['code']), (413, 'refused'))

    # ---- the library --------------------------------------------------------------------------------
    def test_status_tells_what_is_connected(self):
        status, head, data = self.call('GET', '/api/status')
        state = json.loads(data)
        self.assertEqual(status, 200)
        self.assertEqual((state['service'], state['version']), ('License Builder Helper', '3.0.0'))
        self.assertEqual((state['library'], state['origin']), (str(self.library), self.origin))
        self.assertEqual(state['templates'], ['contract'])
        self.assertEqual(state['rights'], 1)
        self.assertEqual(state['manifest'], {'path': state['manifest']['path'], 'installed': False, 'current': False})
        self.assertIn('expires', state['certificate'])
        self.assertIn('installed', state['word'])

    def test_library_files_go_in_and_out_by_plain_relative_paths(self):
        self.assertEqual(self.api('library/write', {'path': 'rights/catalogue.json', 'content': b64(b'{"a":1}')}), (200, {'ok': True}))
        self.assertEqual((self.library / 'rights/catalogue.json').read_bytes(), b'{"a":1}')
        status, reply = self.api('library/read', {'path': 'rights/catalogue.json'})
        self.assertEqual((status, base64.b64decode(reply['content'])), (200, b'{"a":1}'))
        status, reply = self.api('library/list', {'dir': 'rights'})
        self.assertEqual([entry['path'] for entry in reply['entries']], ['rights/a.docx', 'rights/catalogue.json'])
        self.assertEqual([(entry['bytes'], entry['directory']) for entry in reply['entries'][0:1]], [(len(b'seeded block'), False)])
        self.assertEqual(self.api('library/remove', {'path': 'rights/catalogue.json'}), (200, {'ok': True}))
        self.assertFalse((self.library / 'rights/catalogue.json').exists())
        self.assertEqual(self.api('library/remove', {'path': 'rights/catalogue.json'}), (200, {'ok': True}), 'removing what is absent is not an error')
        status, reply = self.api('library/list')
        self.assertTrue({'output', 'rights', 'state', 'templates'} <= {entry['name'] for entry in reply['entries']}, reply)

    def test_no_path_leads_out_of_the_library(self):
        for path in ['../cert.pem', '/etc/hosts', 'rights/../../cert.pem', 'rights/..', '.', '', 'rights/.hidden', 'rights//x', 'rights/../state/cert.pem', 'rights\\..\\..']:
            self.assertEqual(self.api('library/read', {'path': path})[0], 400, path)
            self.assertEqual(self.api('library/write', {'path': path, 'content': b64(b'x')})[0], 400, path)
            self.assertEqual(self.api('library/remove', {'path': path})[0], 400, path)
        self.assertEqual(self.api('library/read', {'path': 'state/cert.pem'})[0], 404, 'the certificate folder is not the library')
        self.assertEqual(self.api('library/read', {'path': 'missing.docx'})[0], 404)
        self.assertEqual(self.api('library/read', {'path': 'rights'})[0], 404, 'a folder is not a file')
        link = self.library / 'rights/link.docx'
        os.symlink(self.work / 'state/cert.pem', link)
        try:
            self.assertEqual(self.api('library/read', {'path': 'rights/link.docx'})[0], 400, 'a link out of the library leads nowhere')
            self.assertEqual(self.api('library/write', {'path': 'rights/link.docx', 'content': b64(b'x')})[0], 400)
        finally:
            link.unlink()
        self.assertTrue((self.work / 'state/cert.pem').exists())

    def test_the_page_writes_only_where_it_may(self):
        for path in ['backups/x.zip', 'x.docx', 'state/../backups/x', 'backups/../state/settings.json']:
            self.assertEqual(self.api('library/write', {'path': path, 'content': b64(b'x')})[0], 400, path)
        self.assertEqual(self.api('library/remove', {'path': 'output/x.docx'})[0], 400, 'built documents are kept')
        self.assertEqual(self.api('library/write', {'path': 'state/settings.json'})[0], 400, 'content is required')
        self.assertEqual(self.api('library/write', {'path': 'state/settings.json', 'content': 'not base64!'})[0], 400)
        self.assertEqual(self.api('library/write', {'path': 'state/settings.json', 'content': b64(b'x' * (64 * 1024 * 1024 + 1))})[0], 413)

    def test_built_documents_go_to_their_own_folder_and_never_over_another_build(self):
        files = [{'name': name, 'content': b64(body)} for name, body in [('contract.docx', b'first'), ('invoice.docx', b'one')]]
        status, reply = self.api('library/output', {'folder': '2026-12-13 stf-1', 'files': files})
        self.assertEqual(status, 200, reply)
        folder = self.library / 'output/2026-12-13 stf-1'
        self.assertEqual([Path(path).name for path in reply['files']], ['contract.docx', 'invoice.docx'])
        self.assertEqual((reply['opened'], self.api('library/output', {'folder': 'same', 'files': files[:1]})[1]['opened']), (False, False), 'nothing is opened unless asked')
        files[0]['content'] = b64(b'second')
        self.api('library/output', {'folder': '2026-12-13 stf-1', 'files': files})
        self.assertEqual(sorted(os.listdir(folder)), ['contract (предыдущая версия 2).docx', 'contract.docx', 'invoice.docx'])
        self.assertEqual((folder / 'contract.docx').read_bytes(), b'second')
        self.assertEqual((folder / 'contract (предыдущая версия 2).docx').read_bytes(), b'first')
        self.assertEqual((folder / 'invoice.docx').read_bytes(), b'one', 'the same document once again is not put aside')
        for bad in [{'folder': '../escape', 'files': files}, {'folder': 'a/b', 'files': files}, {'folder': '', 'files': files},
                    {'folder': 'ok', 'files': [{'name': '../x', 'content': b64(b'x')}]}, {'folder': 'ok', 'files': [{'name': 'x', 'content': ''}]}, {'folder': 'ok', 'files': []}]:
            self.assertEqual(self.api('library/output', bad)[0], 400, bad)
        self.assertFalse((self.library.parent / 'escape').exists())
        self.assertFalse((self.library / 'output/ok').exists())

    def test_backup_zips_the_library_without_its_own_archives(self):
        status, reply = self.api('library/output', {'folder': '2026-12-13 stf-2', 'files': [{'name': 'contract.docx', 'content': b64(b'built')}]})
        self.assertEqual(status, 200, reply)
        status, reply = self.api('library/backup', {})
        self.assertEqual(status, 200, reply)
        archive = Path(reply['path'])
        self.assertEqual(archive.parent, self.library / 'backups')
        with zipfile.ZipFile(archive) as zipped:
            names = zipped.namelist()
            self.assertIn('templates/contract.docx', names)
            self.assertIn('rights/a.docx', names)
            self.assertIn('state/settings.json', names)
            self.assertFalse([name for name in names if name.startswith(('backups', 'output'))], names)
        second = self.api('library/backup', {'output': True})
        self.assertNotEqual(second[1]['path'], str(archive), 'two copies do not melt into one archive')
        with zipfile.ZipFile(second[1]['path']) as zipped:
            self.assertIn('output/2026-12-13 stf-2/contract.docx', zipped.namelist())
            self.assertFalse([name for name in zipped.namelist() if name.startswith('backups')])
        self.assertEqual(self.api('library/write', {'path': 'backups/again.zip', 'content': b64(b'x')})[0], 400)

    def test_the_starter_library_went_in_and_never_over_anything(self):
        self.assertEqual((self.library / 'templates/contract.docx').read_bytes(), b'seeded')
        self.assertEqual((self.library / 'rights/a.docx').read_bytes(), b'seeded block')
        self.assertEqual((self.library / 'state/settings.json').read_bytes(), b'{"seed":true}')
        self.assertFalse((self.library / 'state/.DS_Store').exists(), 'hidden files are not seeded')
        # What the user made stays as it is when the helper starts again on the same library.
        self.api('library/write', {'path': 'templates/invoice.docx', 'content': b64(b'own')})
        (self.library / 'state/settings.json').write_bytes(b'{"own":true}')
        second, port = start(self.binary, self.work / 'web', self.work / 'state', self.library, free_port(), seed=self.work / 'seed')
        try:
            self.assertEqual(json.loads(self.call('GET', '/api/status')[2])['origin'], self.origin, 'the first helper keeps serving')
        finally:
            stop(second)
        self.assertEqual((self.library / 'templates/invoice.docx').read_bytes(), b'own')
        self.assertEqual((self.library / 'state/settings.json').read_bytes(), b'{"own":true}')
        self.assertEqual(sorted(os.listdir(self.library / 'templates')), ['contract.docx', 'invoice.docx'])

    def test_the_self_check_is_closed_unless_the_library_opens_it(self):
        # Only a script that put state/selftest.json into the library can drive the page.
        self.assertEqual(self.api('selftest/pull', {})[1]['code'], 'missing')
        self.api('library/write', {'path': 'state/selftest.json', 'content': b64(b'{"test":"word-smoke"}')})
        try:
            self.assertTrue(json.loads(self.call('GET', '/api/status')[2])['selftest'])
            self.assertEqual(self.api('selftest/pull', {}), (200, {'ok': True, 'command': None}))
            # The helper of this class has served the tests before this one: its numbers go on from where they were.
            first = self.api('selftest/push', {'do': 'tab', 'name': 'rights'})[1]['id']
            self.assertEqual(self.api('selftest/push', {'do': 'state'}), (200, {'ok': True, 'id': first + 1}))
            self.assertEqual(self.api('selftest/pull', {})[1]['command'], {'id': first, 'do': 'tab', 'name': 'rights'})
            self.assertEqual(self.api('selftest/pull', {})[1]['command'], {'id': first + 1, 'do': 'state'})
            self.assertEqual(self.api('selftest/pull', {}), (200, {'ok': True, 'command': None}), 'every command is handed out once')
            self.api('selftest/post', {'id': first + 1, 'ok': True, 'value': {'tab': 'rights', 'fields': []}})
            self.assertEqual(self.api('selftest/take', {})[1]['result'], {'id': first + 1, 'ok': True, 'value': {'tab': 'rights', 'fields': []}})
            self.assertEqual(self.api('selftest/take', {}), (200, {'ok': True, 'result': None}))
        finally:
            self.api('library/remove', {'path': 'state/selftest.json'})
        self.assertEqual(self.api('selftest/push', {'do': 'state'})[1]['code'], 'missing')

    def test_commands_go_to_the_pane_of_one_named_document_only(self):
        # Every pane of this helper polls the bridge. A library that names a document binds the
        # commands to the pane of that document; the other panes are handed nothing.
        self.api('library/write', {'path': 'state/selftest.json', 'content': b64('{"document": "Счёт.docx"}'.encode())})
        try:
            self.api('selftest/push', {'do': 'click'})
            for asked in ({}, {'document': 'Другой.docx'}, {'document': ''}):
                self.assertEqual(self.api('selftest/pull', asked), (200, {'ok': True, 'command': None}), asked)
            # The same name as macOS keeps it on disk, decomposed, is the same document.
            first = self.api('selftest/pull', {'document': unicodedata.normalize('NFD', 'Счёт.docx')})[1]['command']
            self.assertEqual(first['do'], 'click', 'commands wait for their document, oldest first')
            self.assertEqual(self.api('selftest/pull', {'document': 'Счёт.docx'}), (200, {'ok': True, 'command': None}))
        finally:
            self.api('library/remove', {'path': 'state/selftest.json'})
        self.assertEqual(self.api('selftest/pull', {'document': 'Счёт.docx'})[1]['code'], 'missing')

    def test_a_scripted_helper_opens_nothing_on_screen(self):
        self.assertEqual(self.api('pick', {})[1]['code'], 'cancelled', 'without this answer the next line would open a file in the user\'s Word')
        status, reply = self.api('library/output', {'folder': 'quiet', 'files': [{'name': 'a.docx', 'content': b64(b'x')}], 'open': True})
        self.assertEqual((status, reply['opened']), (200, False))
        self.assertEqual(self.api('library/open', {'path': 'templates/contract.docx'})[1]['opened'], False)
        self.assertEqual(self.api('library/open', {'dir': '', 'reveal': True})[1]['opened'], False)
        self.assertEqual(self.api('pick', {})[1]['code'], 'cancelled')

    @unittest.skipUnless(os.path.islink('/tmp'), 'needs /tmp to be an alias of /private/tmp, as on macOS')
    def test_a_library_under_an_aliased_folder_is_the_same_folder(self):
        # macOS writes /tmp for /private/tmp once a path is there; a library made under one name
        # must be readable under the other.
        work = Path(tempfile.mkdtemp(prefix='lb-helper-alias-', dir='/private/tmp'))
        (work / 'web').mkdir()
        (work / 'seed/state').mkdir(parents=True)
        (work / 'seed/state/settings.json').write_bytes(b'{"alias":true}')
        certificate(work / 'state')
        self.addCleanup(shutil.rmtree, work, ignore_errors=True)
        port = free_port()
        process, port = start(self.binary, work / 'web', work / 'state', Path('/tmp') / work.name / 'library', port, seed=work / 'seed')
        self.addCleanup(stop, process)
        origin, tls, shown = 'https://localhost:%d' % port, *pinned(work / 'state/cert.pem')
        self.assertEqual(api_of(port, origin, tls, shown, 'library/read', {'path': 'state/settings.json'})[1]['content'], b64(b'{"alias":true}'))
        self.assertEqual(api_of(port, origin, tls, shown, 'library/write', {'path': 'rights/x.docx', 'content': b64(b'x')}), (200, {'ok': True}))
        self.assertEqual((work / 'library/rights/x.docx').read_bytes(), b'x')

    def test_a_taken_port_is_reported(self):
        second = subprocess.run([str(self.binary), '--serve', str(self.work / 'web'), str(self.work / 'state'), str(self.library), str(self.port)],
                                capture_output=True, text=True, timeout=60)
        self.assertEqual(second.returncode, 1)
        self.assertIn('недоступен', second.stderr)
        self.assertEqual(self.call('GET', '/api/status')[0], 200, 'the helper on the port is left alone')

    # ---- the manifest ------------------------------------------------------------------------------
    def test_manifest_installs_and_takes_the_place_of_the_probe(self):
        target = self.work / 'wef'
        target.mkdir()
        (target / 'LicenseBuilderLocalProbe.xml').write_text('probe', encoding='utf-8')
        run = lambda: subprocess.run([str(self.binary), '--manifest', str(MANIFEST), str(target)], capture_output=True, text=True, timeout=60)
        self.assertEqual(run().stdout.strip(), 'installed')
        self.assertEqual(run().stdout.strip(), 'unchanged')
        self.assertEqual((target / 'LicenseBuilder.xml').read_bytes(), MANIFEST.read_bytes())
        self.assertEqual(sorted(os.listdir(target)), ['LicenseBuilder.xml'])
        fresh = str(target / 'missing/folder')
        self.assertEqual(subprocess.run([str(self.binary), '--manifest', str(MANIFEST), fresh], capture_output=True, text=True, timeout=60).stdout.strip(), 'installed', 'a folder that is not there yet is made')
        self.assertEqual(subprocess.run([str(self.binary), '--manifest', str(MANIFEST), fresh], capture_output=True, text=True, timeout=60).stdout.strip(), 'unchanged')

    def test_manifest_is_the_add_in_word_loads_from_the_helper(self):
        root = E.parse(MANIFEST).getroot()
        self.assertEqual(root.tag, APP + 'OfficeApp')
        self.assertEqual(root.findtext(APP + 'Id'), '72f2ada4-6ddb-456f-8f8d-4c409e1281c8')
        self.assertRegex(root.findtext(APP + 'Version'), r'^\d+\.\d+\.\d+\.\d+$')
        self.assertEqual(root.findtext(APP + 'Permissions'), 'ReadWriteDocument', 'the pane marks fields in the document')
        self.assertEqual(root.find(APP + 'Hosts')[0].get('Name'), 'Document')
        self.assertEqual(root.find(APP + 'DefaultSettings/' + APP + 'SourceLocation').get('DefaultValue'), 'https://localhost:43127/index.html')
        self.assertIn('https://localhost:43127', [node.text for node in root.findall(APP + 'AppDomains/' + APP + 'AppDomain')])
        button = root.find('ov:VersionOverrides/ov:Hosts/ov:Host/ov:DesktopFormFactor/ov:ExtensionPoint/ov:OfficeTab/ov:Group/ov:Control', NS)
        xsi = '{http://www.w3.org/2001/XMLSchema-instance}'
        self.assertEqual(button.get(xsi + 'type'), 'Button')
        self.assertEqual(button.find('ov:Action', NS).get(xsi + 'type'), 'ShowTaskpane')
        self.assertEqual({image.get('size') for image in button.find('ov:Icon', NS)}, {'16', '32', '80'})
        # Everything the manifest names is a file the helper serves, and nothing comes from anywhere else.
        urls = {node.get('DefaultValue') for node in root.iter() if node.get('DefaultValue', '').startswith('https://localhost:43127/')}
        self.assertEqual(urls, {'https://localhost:43127/' + name for name in ['index.html', 'commands.js', 'support.html', 'icons/icon-16.png', 'icons/icon-32.png', 'icons/icon-64.png', 'icons/icon-80.png', 'icons/icon-128.png']})
        self.assertEqual({node.get('DefaultValue') for node in root.iter() if node.get('DefaultValue', '').startswith('http')}, urls)
        for url in sorted(urls):
            path = WEB / url.split('/', 3)[3]
            self.assertTrue(path.is_file(), url)
        self.assertIn(b'"use strict"', (WEB / 'commands.js').read_bytes())


@unittest.skipUnless((Path.home() / 'Library/Application Support/LicenseBuilderPanelProbe/cert.pem').is_file(), 'needs a localhost certificate this user already trusts')
class GitHubThroughTheHelper(unittest.TestCase):
    """GitHub is replaced by a local server under the certificate the user trusts for localhost,
    which is the only way the helper's own trust check can be exercised for real."""

    def setUp(self):
        if not swift_compiler(): raise unittest.SkipTest('The Swift compiler is not installed.')
        self.binary = build()
        self.work = Path(tempfile.mkdtemp(prefix='lb-helper-github-'))
        self.addCleanup(shutil.rmtree, self.work, ignore_errors=True)
        (self.work / 'web').mkdir()
        (self.work / 'state').mkdir()
        certificate(self.work / 'state')
        self.requests = []
        self.repository = 'example/lib-' + base64.b32encode(os.urandom(5)).decode().lower()
        mock = self.start_mock()
        self.origin = 'https://localhost:%d' % mock
        self.helper, self.port = start(self.binary, self.work / 'web', self.work / 'state', self.work / 'library', free_port(), self.origin)
        self.tls, self.shown = pinned(self.work / 'state/cert.pem')
        self.addCleanup(self.tearDown)

    def tearDown(self):
        try: self.api('token/delete', {'repo': self.repository})
        except Exception: pass
        stop(self.helper)
        self.mock.shutdown(); self.mock.server_close()

    def start_mock(self):
        trusted = Path.home() / 'Library/Application Support/LicenseBuilderPanelProbe'
        test = self

        class Handler(http.server.BaseHTTPRequestHandler):
            def log_message(self, *args): pass

            def do_GET(self): self.serve()

            def do_PUT(self): self.serve()

            def do_DELETE(self): self.serve()

            def serve(self):
                body = self.rfile.read(int(self.headers.get('Content-Length') or 0))
                test.requests.append((self.command, self.path, {name.lower(): value for name, value in self.headers.items()}, body))
                status, kind, payload = test.answer(self.command, self.path, body)
                self.send_response(status)
                self.send_header('Content-Type', kind)
                self.send_header('Content-Length', str(len(payload)))
                self.end_headers()
                self.wfile.write(payload)

        self.mock = http.server.ThreadingHTTPServer(('127.0.0.1', 0), Handler)
        self.mock.daemon_threads = True
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
        context.load_cert_chain(str(trusted / 'cert.pem'), str(trusted / 'key.pem'))
        self.mock.socket = context.wrap_socket(self.mock.socket, server_side=True)
        threading.Thread(target=self.mock.serve_forever, daemon=True).start()
        return self.mock.server_address[1]

    def answer(self, method, path, body):
        """What GitHub would say: the repository of this test behaves, others fail on purpose."""
        parts = path.split('?')[0].split('/')
        if len(parts) < 4: return 404, 'application/json', b'{"message":"Not Found"}'
        if parts[3].endswith('-noauth'): return 401, 'application/json', b'{"message":"Bad credentials"}'
        if parts[3].endswith('-gone'): return 404, 'application/json', b'{"message":"Not Found"}'
        if parts[3].endswith('-raced') and method in ('PUT', 'DELETE'): return 409, 'application/json', b'{"message":"sha mismatch"}'
        if method == 'GET' and '/git/trees/' in path:
            tree = {'truncated': False, 'tree': [
                {'path': 'rights/a.docx', 'type': 'blob', 'sha': 'a' * 40}, {'path': 'rights/catalogue.json', 'type': 'blob', 'sha': 'c' * 40},
                {'path': 'output/x.docx', 'type': 'blob', 'sha': 'f' * 40}, {'path': 'backups/old.zip', 'type': 'blob', 'sha': 'e' * 40},
                {'path': 'templates', 'type': 'tree', 'sha': '0' * 40}, {'path': 'state/settings.json', 'type': 'blob', 'sha': '9' * 40}]}
            return 200, 'application/json', json.dumps(tree).encode()
        if method == 'GET' and '/contents/' in path: return 200, 'application/octet-stream', b'the remote file'
        if method == 'PUT': return 200, 'application/json', b'{"content":{"sha":"' + (b'b' * 40) + b'"}}'
        if method == 'DELETE': return 204, 'application/json', b''
        return 200, 'application/json', json.dumps({'full_name': 'example/lib-test', 'private': True, 'default_branch': 'main', 'permissions': {'pull': True, 'push': True}}).encode()

    def api(self, path, body=None):
        return api_of(self.port, 'https://localhost:%d' % self.port, self.tls, self.shown, path, body)

    def github(self, operation, **fields):
        return self.api('github/' + operation, dict({'repo': self.repository, 'branch': 'codex/word-library'}, **fields))

    def test_github_is_reached_with_the_token_of_the_repository_for_library_files_only(self):
        status, reply = self.github('tree')
        self.assertEqual((status, reply['code']), (400, 'token'))
        status, reply = self.api('token/has', {'repo': self.repository})
        self.assertEqual((status, reply['present']), (200, False))
        self.assertEqual(self.api('token/set', {'repo': self.repository, 'token': 'with space'})[0], 400)
        self.assertEqual(self.api('token/set', {'repo': self.repository, 'token': 'ghp_' + 'x' * 20}), (200, {'ok': True, 'stayed': False}))
        self.assertEqual(self.api('token/has', {'repo': self.repository}), (200, {'ok': True, 'present': True}))
        self.assertNotIn('ghp_', json.dumps(self.api('token/has', {'repo': self.repository})[1]), 'the token is never given back')

        status, reply = self.github('probe')
        self.assertEqual((status, reply), (200, {'ok': True, 'repository': {'name': 'example/lib-test', 'private': True, 'defaultBranch': 'main', 'push': True, 'pull': True}}))
        self.assertEqual(self.requests[-1][1], '/repos/' + self.repository)
        status, reply = self.github('tree')
        self.assertEqual((status, reply), (200, {'ok': True, 'files': {'rights/a.docx': 'a' * 40, 'rights/catalogue.json': 'c' * 40, 'state/settings.json': '9' * 40}}), 'only library files, not documents or backups')
        method, path, headers, body = self.requests[-1]
        self.assertEqual((method, path), ('GET', '/repos/%s/git/trees/codex%%2Fword-library?recursive=1' % self.repository), 'a branch with a slash is one path segment')
        self.assertEqual(headers['authorization'], 'Bearer ghp_' + 'x' * 20)
        self.assertEqual(headers['accept'], 'application/vnd.github+json')
        self.assertEqual(self.github('download', path='rights/a.docx'), (200, {'ok': True, 'content': b64(b'the remote file')}))
        self.assertEqual(self.requests[-1][1], '/repos/%s/contents/rights/a.docx?ref=codex%%2Fword-library' % self.repository)

        status, reply = self.github('upload', path='rights/b.docx', content=b64(b'new block'), sha='a' * 40, message='Add a block')
        self.assertEqual((status, reply), (200, {'ok': True, 'sha': 'b' * 40}))
        method, path, headers, body = self.requests[-1]
        self.assertEqual((method, path), ('PUT', '/repos/%s/contents/rights/b.docx' % self.repository))
        self.assertEqual(json.loads(body), {'message': 'Add a block', 'branch': 'codex/word-library', 'content': b64(b'new block'), 'sha': 'a' * 40})
        self.assertEqual(self.github('upload', path='rights/b.docx', content=b64(b'new block'), message='Add a block'), (200, {'ok': True, 'sha': 'b' * 40}))
        self.assertNotIn('sha', json.loads(self.requests[-1][3]), 'a new file is sent without a sha')
        self.assertEqual(self.github('remove', path='rights/a.docx', sha='a' * 40, message='Archive'), (200, {'ok': True}))
        method, path, headers, body = self.requests[-1]
        self.assertEqual((method, json.loads(body)), ('DELETE', {'message': 'Archive', 'branch': 'codex/word-library', 'sha': 'a' * 40}))
        self.assertEqual(path, '/repos/%s/contents/rights/a.docx' % self.repository)

        for path in ['output/x.docx', 'backups/old.zip', '../secrets', 'state/../rights/a.docx', 'README.md']:
            self.assertEqual(self.github('download', path=path)[0], 400, path)
            self.assertEqual(self.github('upload', path=path, content=b64(b'x'), message='x')[0], 400, path)
        self.assertEqual(len(self.requests), 6, 'nothing was asked of GitHub for a file outside the library')
        self.assertFalse(any('ghp_' in body.decode() for _, _, _, body in self.requests), 'the token travels in the header alone')

    def test_what_github_answers_is_said_in_plain_words(self):
        # Each failing repository gets its own token, so that the token check passes and the reply is what fails.
        for suffix, operation, fields, code in [('-noauth', 'tree', {}, 'auth'), ('-gone', 'tree', {}, 'missing'), ('-gone', 'download', {'path': 'rights/a.docx'}, 'missing'),
                                                ('-raced', 'upload', {'path': 'rights/a.docx', 'content': b64(b'x'), 'message': 'x'}, 'changed'), ('-raced', 'remove', {'path': 'rights/a.docx', 'sha': 'a' * 40, 'message': 'x'}, 'changed')]:
            repo = self.repository + suffix
            self.api('token/set', {'repo': repo, 'token': 'ghp_' + 'y' * 20})
            try:
                status, reply = self.api('github/' + operation, dict({'repo': repo, 'branch': 'codex/word-library'}, **fields))
                self.assertEqual((status, reply['code']), ({'auth': 401, 'missing': 404, 'changed': 409}[code], code), (operation, reply))
                self.assertNotIn('ghp_', json.dumps(reply, ensure_ascii=False))
            finally:
                try: self.assertEqual(self.api('token/delete', {'repo': repo}), (200, {'ok': True, 'stayed': False}))
                except Exception: stop(self.helper); raise  # the record is removed before anything else is said
        for target in [{'branch': 'main'}, {'branch': 'master'}, {'repo': 'example/licensebuilder', 'branch': 'data'}, {'repo': 'not a repo', 'branch': 'data'}, {'branch': 'bad branch'}]:
            self.assertEqual(self.api('github/tree', dict({'repo': self.repository}, **target))[1]['code'], 'target', target)
        self.assertEqual(self.api('github/tree', {'repo': self.repository, 'branch': 'codex/word-library'})[1]['code'], 'token')
        self.api('token/set', {'repo': self.repository, 'token': 'ghp_' + 'z' * 20})
        self.assertEqual(self.api('token/has', {'repo': self.repository})[1]['present'], True)
        self.assertEqual(self.api('token/delete', {'repo': self.repository}), (200, {'ok': True, 'stayed': False}))
        self.assertEqual(self.api('token/has', {'repo': self.repository})[1]['present'], False)

    def test_a_token_of_another_build_is_left_where_it_is_and_replaced_by_a_newer_one(self):
        # An app signed on this computer is known to the keychain by its exact build: the next build may not change or remove what the last one saved.
        # The scripted helper is told to treat the record of this repository as such a one.
        stop(self.helper)
        account = 'github:' + self.repository
        self.helper, _ = start(self.binary, self.work / 'web', self.work / 'state', self.work / 'library', self.port, self.origin, environment={'LB_TEST_OTHER_BUILD': account})
        try:
            self.another_build()
        finally:
            # Without the mark every record of the account is this build's own, and tearDown removes them.
            stop(self.helper)
            self.helper, _ = start(self.binary, self.work / 'web', self.work / 'state', self.work / 'library', self.port, self.origin)
            self.api('token/delete', {'repo': self.repository})

    def another_build(self):
        repository = self.repository
        status, reply = self.api('token/set', {'repo': repository, 'token': 'ghp_' + 'a' * 20})
        self.assertEqual((status, reply), (200, {'ok': True, 'stayed': False}), 'the first token takes the account itself')
        status, reply = self.api('token/set', {'repo': repository, 'token': 'ghp_' + 'b' * 20})
        self.assertEqual((status, reply), (200, {'ok': True, 'stayed': True}), 'the old record stays; the new token lies above it')
        self.assertEqual(self.api('github/probe', {'repo': repository, 'branch': 'codex/word-library'})[0], 200)
        self.assertEqual(self.requests[-1][2]['authorization'], 'Bearer ghp_' + 'b' * 20, 'the newest token is the one GitHub is asked with')
        status, reply = self.api('token/set', {'repo': repository, 'token': 'ghp_' + 'c' * 20})
        self.assertEqual((status, reply), (200, {'ok': True, 'stayed': True}))
        self.api('github/probe', {'repo': repository, 'branch': 'codex/word-library'})
        self.assertEqual(self.requests[-1][2]['authorization'], 'Bearer ghp_' + 'c' * 20)
        self.assertEqual(self.api('token/delete', {'repo': repository}), (200, {'ok': True, 'stayed': True}), 'what cannot be removed is made to count for nothing')
        self.assertEqual(self.api('token/has', {'repo': repository})[1]['present'], False)
        self.assertEqual(self.api('github/tree', {'repo': repository, 'branch': 'codex/word-library'})[1]['code'], 'token')
        # Without the mark the same helper removes everything of the account, as its own build would after the user allowed it.
        stop(self.helper)
        self.helper, _ = start(self.binary, self.work / 'web', self.work / 'state', self.work / 'library', self.port, self.origin)
        self.assertEqual(self.api('token/delete', {'repo': repository}), (200, {'ok': True, 'stayed': False}))
        self.assertEqual(self.api('token/set', {'repo': repository, 'token': 'ghp_' + 'd' * 20}), (200, {'ok': True, 'stayed': False}), 'and the account itself is free again')
        self.assertEqual(self.api('token/delete', {'repo': repository}), (200, {'ok': True, 'stayed': False}))


if __name__ == '__main__': unittest.main(verbosity=2)
