"""License Builder in the real Word of this Mac.

A copy of the real template is opened in Word. The pane inside Word — driven as a user drives
it, through the self-check the helper opens for a script — marks a field, links its second
occurrence, assigns the place of article 3 and saves the template. Then a licence is filled in;
when the checks pass, it is built into three documents, which are read back and rendered page
by page.

Nothing of the user's is touched. The helper works on a scratch library; the template is a
scratch copy with a name of its own; only the documents the test opened itself are closed, and
without saving. If the port of the helper is taken, the test refuses to run: it stops no process
and quits no app. The commands go to the pane of the scratch document only: the helper hands
them to no other pane, and the pane itself does nothing for another document. Selections are
made through Word's own scripting (osascript): an MCP server cannot reach Word from every
environment.

Needs Word, the helper app built by word-panel/build.sh, and the screen unlocked: behind the
lock screen Word suspends the pane.

KNOWN TO BE UNFINISHED: the template it marks holds one field and the place of article 3 only.
A licence built from it keeps its other blanks, so the checks are expected to stop the run
before the build until the other fields are marked here the way scripts/prepare-library.py
marks them. The first live run and what is left are written down in docs/word-panel-handoff.md.

    python3 tests/word_smoke.py                 the helper started by the script: opens nothing, installs nothing
    python3 tests/word_smoke.py --app           the helper app as the user runs it: macOS asks it for Word's folder
    python3 tests/word_smoke.py --keep          leaves the scratch folder to look at
"""
import argparse, base64, hashlib, http.client, json, os, shutil, signal, ssl, subprocess, sys, tempfile, time, unicodedata, zipfile
from pathlib import Path
from xml.etree import ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / 'release/word-panel/License Builder Helper.app'
HELPER = APP / 'Contents/MacOS/LicenseBuilderHelper'
BUNDLE = 'com.serebracode.licensebuilder.helper'
CERTIFICATE = Path.home() / 'Library/Application Support/LicenseBuilderHelper'
TEMPLATE = Path.home() / '_STF/Contract-Ru/STF_Базовая_offline.docx'
OUT = ROOT / 'release/word-panel/word-smoke'
PDF2PNG = ROOT.parent / 'tools/pdf2png'
PORT, ORIGIN = 43127, 'https://localhost:43127'
WORD = 'com.microsoft.Word'
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
FILL = {
    'NUMBER': 'СТФ-2026-042', 'DATE': '2 декабря 2026 года', 'FONT_NAME': 'Example Sans', 'LICENSEE': 'ООО «Ромашка»',
    'LICENSEE_REPRESENTATIVE': 'директора Иванова Ивана Ивановича', 'LICENSEE_AUTHORITY': 'Устава',
    'LICENSEE_PHONE': '+375 29 123-45-67', 'LICENSEE_EMAIL': 'info@example.by', 'LICENSEE_REQUISITES': 'УНП: 123456789\nЮридический адрес: г. Минск, пр. Независимости, 1',
    'LICENSEE_SIGNATORY': 'Иванов Иван Иванович', 'AMOUNT': '1200,5', 'INVOICE_NUMBER': 'СФ-2026-007', 'INVOICE_DATE': '03.12.2026', 'ACT_DATE': '15.12.2026',
}
RIGHTS = ['bazovaya-offline', 'veb-offline']

WORK = None          # the scratch folder of one run
OUT_RUN = None       # where the report of this run goes
SCRATCH_NAME = None  # the copy of the template, named so that no other document is called the same
TARGET = [None]      # the document the next commands are for
OPENED = []          # the documents the test opened in Word, to close and only those
PROCESSES = []       # helpers started by the script
SETTING = []         # what the setting of the library folder said before the run
BY_SCRIPT = True


class Smoke(Exception):
    pass


class Halt(Smoke):
    """The run stops here, and what follows is not tried."""
    pass


# ---- Word through its own scripting -----------------------------------------------------------------
def osa(script, *args, timeout=90):
    path = WORK / ('script-' + hashlib.sha1(script.encode()).hexdigest()[:10] + '.applescript')
    path.write_text(script, encoding='utf-8')
    try:
        done = subprocess.run(['/usr/bin/osascript', str(path), *(str(arg) for arg in args)], capture_output=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise Smoke('Word did not answer in %s s' % timeout)
    if done.returncode != 0:
        raise Smoke('Word: ' + (done.stderr.decode('utf-8', 'replace').strip() or done.stdout.decode('utf-8', 'replace').strip())[:300])
    # Decoded by hand: read as text, the paragraph marks Word writes (CR) would come back as line feeds.
    return done.stdout.decode('utf-8').rstrip('\n')


# Word for Mac answers lists unreliably: count first, then address documents by index.
DOCUMENTS = '''on run argv
  set out to ""
  with timeout of 30 seconds
    tell application id "com.microsoft.Word"
      repeat with i from 1 to (count of documents)
        set out to out & (name of document i) & linefeed
      end repeat
    end tell
  end timeout
  return out
end run
'''
TEXT = '''on run argv
  with timeout of 60 seconds
    tell application id "com.microsoft.Word" to return content of text object of document (item 1 of argv)
  end timeout
end run
'''
# Word create range positions are zero-based; the end is the first position not selected.
# Only the first single-paragraph selection has been checked in real Word.
SELECT = '''on run argv
  set docName to item 1 of argv
  set startPos to (item 2 of argv) as integer
  set endPos to (item 3 of argv) as integer
  with timeout of 30 seconds
    tell application id "com.microsoft.Word"
      tell document docName
        activate object
        set r to create range start startPos end endPos
        select r
      end tell
      delay 0.3
      return content of (text object of selection)
    end tell
  end timeout
end run
'''
ACTIVATE = '''on run argv
  with timeout of 30 seconds
    tell application id "com.microsoft.Word" to activate object document (item 1 of argv)
  end timeout
end run
'''
SAVE = '''on run argv
  with timeout of 90 seconds
    tell application id "com.microsoft.Word" to save document (item 1 of argv)
  end timeout
end run
'''
CLOSE = '''on run argv
  with timeout of 60 seconds
    tell application id "com.microsoft.Word" to close document (item 1 of argv) saving no
  end timeout
end run
'''
PDF = '''on run argv
  with timeout of 120 seconds
    tell application id "com.microsoft.Word"
      save as document (item 1 of argv) file name (item 2 of argv) file format format PDF
      close document (item 1 of argv) saving no
    end tell
  end timeout
end run
'''
FRONTMOST = 'ObjC.import("AppKit"); $.NSWorkspace.sharedWorkspace.frontmostApplication.localizedName'


def name(value):
    return unicodedata.normalize('NFC', value)


def documents():
    return [name(item) for item in osa(DOCUMENTS).split('\n') if item.strip()]


def files_of(folder):
    """The files of a folder by the name Word shows them under."""
    return {name(path.name): path for path in folder.iterdir() if not path.name.startswith('.')}


def open_document(path, name):
    """Opens a file in Word, in front: the pane of a document works only while its window is not hidden."""
    subprocess.run(['/usr/bin/open', '-b', WORD, str(path)], check=True)
    until(lambda: name in documents(), 'Word to open ' + name, 60)
    if name not in OPENED:
        OPENED.append(name)
    osa(ACTIVATE, name)


def until(condition, what, seconds, step=0.4):
    limit = time.time() + seconds
    while time.time() < limit:
        try:
            value = condition()
            if value:
                return value
        except Smoke:
            pass
        time.sleep(step)
    raise Smoke('Timed out waiting for ' + what)


def select(doc, text, needle, after=0):
    """Selects a piece of the document's text; gives back where it lies."""
    at = text.index(needle, after)
    chosen = osa(SELECT, doc, at, at + len(needle))
    if chosen != needle:
        raise Smoke('Word selected %r, wanted %r' % (chosen, needle))
    return at


# ---- the helper and its pane -------------------------------------------------------------------------
def certificate():
    file = CERTIFICATE / 'cert.pem'
    if not file.exists():
        raise Smoke('No local certificate of the helper is found: open the helper app once.')
    return b''.join(line for line in file.read_bytes().splitlines() if not line.startswith(b'-'))


def api(path, body=None, seconds=120):
    """A call to the helper, made sure to be answered by the helper and not by another program."""
    context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    context.check_hostname, context.verify_mode = False, ssl.CERT_NONE
    connection = http.client.HTTPSConnection('localhost', PORT, timeout=seconds, context=context)
    try:
        connection.request('POST', '/api/' + path, body=json.dumps(body or {}).encode(), headers={'Origin': ORIGIN, 'Content-Type': 'application/json'})
        served = hashlib.sha256(connection.sock.getpeercert(binary_form=True)).hexdigest()
        response = connection.getresponse()
        data, status = response.read(), response.status
    except OSError as error:
        raise Smoke('The helper does not answer: %s' % error)
    finally:
        connection.close()
    if served != hashlib.sha256(base64.b64decode(certificate())).hexdigest():
        raise Smoke('Another program answers on the port of the helper.')
    return status, (json.loads(data) if data else {})


def pane(command, seconds=60):
    """A command for the pane of the document the test works on, waited for until the pane answers."""
    if command.get('do') != 'state':
        command.setdefault('document', TARGET[0])
    status, reply = api('selftest/push', command, seconds=30)
    if status != 200:
        raise Smoke('The self-check is closed: %s %s' % (status, reply))
    wanted, limit = reply['id'], time.time() + seconds
    while time.time() < limit:
        status, reply = api('selftest/take', {}, seconds=30)
        result = reply.get('result') if status == 200 else None
        if isinstance(result, dict) and result.get('id') == wanted:
            if not result.get('ok'):
                raise Smoke('The pane did not do %s: %s' % (command, result.get('error')))
            return result.get('value')
        time.sleep(0.3)
    raise Smoke('The pane in Word did not answer in %s s: %s' % (seconds, command))


def state():
    return pane({'do': 'state'})


def ready(seconds=120):
    """The pane of the scratch document answers; until then it is still loading."""
    limit = time.time() + seconds
    while time.time() < limit:
        try:
            return pane({'do': 'state'}, seconds=10)
        except Smoke:
            time.sleep(1)
    raise Smoke('The pane inside Word did not answer in %s s.' % seconds)


def click(selector):
    pane({'do': 'click', 'selector': selector})
    settle()


def settle():
    pane({'do': 'settle'})


def helper_pid():
    """The process listening on the port of the helper, if any."""
    found = subprocess.run(['/usr/sbin/lsof', '-nP', '-t', '-iTCP:%d' % PORT, '-sTCP:LISTEN'], capture_output=True, text=True).stdout.split()
    return int(found[0]) if found else None


def start_helper(library, by_script):
    if by_script:
        log = open(WORK / 'helper.log', 'w', encoding='utf-8')
        PROCESSES.append(subprocess.Popen([str(HELPER), '--serve', str(APP / 'Contents/Resources/web'), str(CERTIFICATE), str(library), str(PORT), 'https://api.github.com', str(APP / 'Contents/Resources/seed')],
                                          stdout=log, stderr=subprocess.STDOUT, env=dict(os.environ, LB_TRACE='1')))
    else:
        # The app keeps the folder of its library in its settings; the setting of this computer is put back at the end.
        SETTING.append(subprocess.run(['/usr/bin/defaults', 'read', BUNDLE, 'libraryRoot'], capture_output=True, text=True).stdout.strip())
        subprocess.run(['/usr/bin/defaults', 'write', BUNDLE, 'libraryRoot', str(library)], check=True)
        subprocess.run(['/usr/bin/open', str(APP)], check=True)
    wanted = library.resolve()
    until(lambda: api('status', seconds=10)[1].get('library') and Path(api('status', seconds=10)[1]['library']).resolve() == wanted, 'the helper to serve the scratch library', 60)


def stop_own_helper():
    """Only what the test started: its own process, or the app it opened on a port that was free."""
    for process in PROCESSES:
        process.terminate()
    if not BY_SCRIPT:
        subprocess.run(['/usr/bin/osascript', '-e', 'with timeout of 20 seconds\ntell application id "%s" to quit\nend timeout' % BUNDLE], capture_output=True, timeout=40)
    until(lambda: helper_pid() is None, 'the helper of the test to stop', 20)


# ---- what the files say -----------------------------------------------------------------------------
def package(path):
    with zipfile.ZipFile(path) as archive:
        return {entry: archive.read(entry) for entry in archive.namelist()}


def said(node):
    return ''.join(item.text or '' for item in node.iter('{%s}t' % W))


def controls(path):
    """Every content control of a document: tag, title, text, and what it holds."""
    found = []
    for sdt in E.fromstring(package(path)['word/document.xml']).iter('{%s}sdt' % W):
        props = sdt.find('{%s}sdtPr' % W)
        tag = props.find('{%s}tag' % W) if props is not None else None
        title = props.find('{%s}alias' % W) if props is not None else None
        paragraphs = sdt.findall('{%s}sdtContent/{%s}p' % (W, W))
        found.append({'tag': tag.get('{%s}val' % W) if tag is not None else '', 'title': title.get('{%s}val' % W) if title is not None else '', 'text': said(sdt),
                      'paragraphs': len(paragraphs), 'numbered': bool(paragraphs) and all(p.find('{%s}pPr/{%s}numPr' % (W, W)) is not None for p in paragraphs)})
    return found


def text_of(path):
    return said(E.fromstring(package(path)['word/document.xml']))


def paragraphs_of(path):
    """The paragraphs of a document that say something: what a rights block is made of."""
    return sum(1 for p in E.fromstring(package(path)['word/document.xml']).iter('{%s}p' % W) if said(p).strip())


# ---- the test -----------------------------------------------------------------------------------------
def run(by_script, keep, template):
    global WORK, OUT_RUN, SCRATCH_NAME, BY_SCRIPT
    if helper_pid() is not None:
        raise Smoke('Port %d is taken by another process. The test stops nothing that it did not start; free the port and run again.' % PORT)
    BY_SCRIPT = by_script
    OUT_RUN = OUT / time.strftime('%Y-%m-%d %H-%M-%S')
    OUT_RUN.mkdir(parents=True, exist_ok=False)
    WORK = Path(tempfile.mkdtemp(prefix='lb-word-smoke-', dir='/private/tmp')).resolve()
    SCRATCH_NAME = 'Договор-проверка-%s.docx' % time.strftime('%H%M%S')
    TARGET[0] = SCRATCH_NAME
    library, scratch = WORK / 'library', WORK / SCRATCH_NAME
    (library / 'state').mkdir(parents=True)
    # The self-check, open for the pane of the scratch document only.
    (library / 'state/selftest.json').write_text(json.dumps({'note': 'tests/word_smoke.py', 'document': SCRATCH_NAME}, ensure_ascii=False), encoding='utf-8')
    shutil.copy(template, scratch)
    report, before = [], documents()

    def step(ok, what, detail=''):
        report.append({'ok': bool(ok), 'step': what, 'detail': detail})
        print(('✔ ' if ok else '✖ ') + what + (' — ' + str(detail) if detail != '' else ''), flush=True)
        if not ok:
            raise Halt('failed: ' + what)

    try:
        step(SCRATCH_NAME not in before, 'Word is open', '%d document(s) were open: %s' % (len(before), ', '.join(before)))
        start_helper(library, by_script)
        step(True, 'The helper serves the pane', api('status')[1]['library'])

        # 1. The real template, as a scratch copy, with the pane inside Word.
        open_document(scratch, SCRATCH_NAME)
        text = osa(TEXT, SCRATCH_NAME)
        current = ready()
        pane({'do': 'tab', 'name': 'template'})
        current = state()
        document = current.get('view', {}).get('document')
        if not document:
            raise Smoke('The pane could not read the scratch document: %s' % json.dumps(current, ensure_ascii=False))
        step(document['name'] == SCRATCH_NAME, 'The real template is open in Word with the pane', '%d characters; pane: %s' % (len(text), document['name']))

        # 2. A field is made of the first blank and named as the form names it.
        at = select(SCRATCH_NAME, text, '__')
        click('[data-action="refresh"]')
        current = state()
        step(current['view']['document']['selection'] == '__', 'The pane reads what is selected in Word', repr(current['view']['document']['selection']))
        click('[data-action="make-field"]')
        pane({'do': 'set', 'selector': '#d-title', 'value': 'Номер договора'})
        click('#dialog .primary')
        current = state()
        got = current['view']['document']['fields']
        step(got == [{'title': 'Номер договора', 'tag': 'LBV_NUMBER', 'count': 1}] and current['notice'] and current['notice']['kind'] == 'success', '«Сделать полем» made a field of the selection', got)

        # 3. The same name on another blank links it to the first field.
        quoted = text.index('«___»', at)
        select(SCRATCH_NAME, text, '___', quoted)
        click('[data-action="make-field"]')
        pane({'do': 'set', 'selector': '#d-title', 'value': 'номер договора'})
        pane({'do': 'click', 'selector': '#dialog .primary'})
        dialog = state()['dialog']
        click('#dialog .primary')
        current = state()
        got = current['view']['document']['fields']
        step(dialog and 'уже есть' in dialog['title'] and got == [{'title': 'Номер договора', 'tag': 'LBV_NUMBER', 'count': 2}], 'The second occurrence joined the first field', got)

        # 4. The place of article 3: the paragraphs of the article, selected whole, with the
        # mark of the last one. How many they are is read from what Word hands back as its text.
        first = text.index('Лицензиат вправе использовать Шрифтовое ПО для встраивания')
        last = text.index('Лицензиат обязуется обеспечить должную защиту', first)
        end = text.index('\r', last) + 1
        expected = text[first:end].count('\r')
        chosen = osa(SELECT, SCRATCH_NAME, first + 1, end + 1)
        click('[data-action="zone"]')
        current = state()
        step(current['view']['document']['zone'] is True, '«Место статьи 3» assigned the selection', '%d characters selected; %s' % (len(chosen), current['notice'] and current['notice']['message']))
        osa(SAVE, SCRATCH_NAME)
        click('[data-action="refresh"]')
        current = state()
        note = current['view']['document']['zoneNote']
        step(note and note.get('paragraphs') == expected, 'After saving, the place is counted', '%s selected; the pane says: %s' % (expected, note))

        # 5. The document becomes the template of the scratch library.
        click('[data-action="save-template"]')
        dialog = state()['dialog']
        click('#dialog .primary')
        saved = library / 'templates/contract.docx'
        marked = controls(saved)
        zone = [control for control in marked if control['tag'] == 'LBP_RIGHTS_ARTICLE_3']
        fields = {(control['tag'], control['title']) for control in marked if control['tag'].startswith('LBV_')}
        step(dialog and 'Заменить шаблон' in dialog['title'] and fields == {('LBV_NUMBER', 'Номер договора')} and len(zone) == 1 and zone[0]['paragraphs'] == expected and zone[0]['numbered'],
              'The document became the contract template of the library', '%d fields, place of article 3: %s' % (len(fields), zone and '%d paragraphs, a list: %s' % (zone[0]['paragraphs'], zone[0]['numbered'])))

        # 6. A licence is filled in and two blocks are chosen. The template marked above holds
        # one field only: the checks are expected to stop the run here until the rest is marked.
        pane({'do': 'tab', 'name': 'licence'})
        for key, value in FILL.items():
            pane({'do': 'set', 'selector': '#f-' + key, 'value': value})
        for right in RIGHTS:
            pane({'do': 'check', 'selector': '#r-' + right, 'value': True})
            settle()
        settle()
        current = state()
        problems = current['view']['verdict']['errors']
        step(current['view']['verdict']['ok'] is True, 'The filled form passes the checks', problems)
        if problems:
            raise Halt('the checks of the form did not pass, so nothing was built')

        click('[data-action="prepare"]')
        pane({'do': 'click', 'selector': '[data-action="build"]'})
        osa(ACTIVATE, SCRATCH_NAME)
        until(lambda: state()['view']['built'], 'the build', 120)
        current = state()
        folders = sorted(path for path in (library / 'output').iterdir() if path.is_dir())
        files = sorted(files_of(folders[-1])) if folders else []
        step(current['view']['built']['documents'] == ['Договор', 'Счёт', 'Акт'] and len(files) == 3, 'Договор, счёт и акт are built into the library', '%s: %s' % (folders[-1].name if folders else '-', ', '.join(files)))
        OPENED.extend(item for item in files if item in documents() and item not in OPENED)
        step(True, 'The built documents are in the library (the helper started by a script opens nothing)', ', '.join(files))

        # 7. Read back: what the files say, and what Word shows of them.
        folder = folders[-1]
        built = files_of(folder)
        contract = next(path for label, path in built.items() if label.startswith('Договор'))
        body = text_of(contract)
        checked = ['СТФ-2026-042', '«2» декабря 2026 года', 'ООО «Ромашка»', 'действующего на основании Устава']
        step(all(item in body for item in checked) and 'LBV_' not in body and 'LBP_' not in body, 'The contract says what was filled in', [item for item in checked if item not in body])
        zone = [control for control in controls(contract) if control['tag'] == 'LBP_RIGHTS_ARTICLE_3']
        held = sum(paragraphs_of(library / 'rights' / (right + '.docx')) for right in RIGHTS)
        sums = [label for label, path in built.items() if not label.startswith('Договор') and '1200,50' in text_of(path) and 'одна тысяча двести белорусских рублей 50 копеек' in text_of(path)]
        step(bool(zone) and zone[0]['paragraphs'] == held and zone[0]['numbered'] and len(sums) == 2, 'Article 3 holds the two chosen blocks as one list; the sum is in the invoice and the act',
              '%s paragraphs of %s; the sum is in: %s' % (zone[0]['paragraphs'] if zone else 0, held, ', '.join(sums)))
        for label, path in built.items():
            if label not in documents():
                open_document(path, label)
            osa(PDF, label, str(WORK / (label[:-5] + '.pdf')))
        pages = OUT_RUN / 'pages'
        for pdf in sorted(WORK.glob('*.pdf')):
            subprocess.run([str(PDF2PNG), str(pdf), str(pages / pdf.stem), '1.5'], check=True, capture_output=True)
        pictures = sorted(str(path.relative_to(ROOT)) for path in pages.rglob('*.png'))
        step(len(pictures) >= 4, 'Every page of the three documents is rendered', '%d pages in %s' % (len(pictures), pages.relative_to(ROOT)))
    except Halt as halt:
        print('— The run stops here: %s.' % halt, flush=True)
    finally:
        for item in reversed(OPENED):
            try:
                osa(CLOSE, item)
            except Smoke:
                pass
        if PROCESSES or SETTING:
            try:
                stop_own_helper()
            except Smoke:
                pass
        while SETTING:
            had = SETTING.pop()
            if had:
                subprocess.run(['/usr/bin/defaults', 'write', BUNDLE, 'libraryRoot', had], check=False)
            else:
                subprocess.run(['/usr/bin/defaults', 'delete', BUNDLE, 'libraryRoot'], check=False, capture_output=True)
        (OUT_RUN / 'report.json').write_text(json.dumps({'scripted': by_script, 'template': str(template), 'scratch': SCRATCH_NAME, 'steps': report}, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
        if not keep:
            shutil.rmtree(WORK, ignore_errors=True)
    return report


def main():
    parser = argparse.ArgumentParser(description='License Builder in the real Word of this Mac.')
    parser.add_argument('--app', dest='by_script', action='store_false', help='the helper app as the user runs it: it also connects Word, and macOS asks it for the folder of Word')
    parser.add_argument('--keep', action='store_true', help='leave the scratch folder')
    parser.add_argument('--template', type=Path, default=TEMPLATE, help='the contract to mark (a copy of it is used)')
    args = parser.parse_args()
    front = subprocess.run(['/usr/bin/osascript', '-l', 'JavaScript', '-e', FRONTMOST], capture_output=True, text=True, timeout=30).stdout.strip()
    if front == 'loginwindow':
        sys.exit('The screen is locked: Word suspends the pane behind the lock screen. Unlock it and run again.')
    if not HELPER.exists():
        subprocess.run([str(ROOT / 'word-panel/build.sh')], check=True)
    if not args.template.exists():
        sys.exit('The template is not found: %s' % args.template)
    try:
        report = run(args.by_script, args.keep, args.template)
    except Smoke as error:
        print('✖ ' + str(error))
        return 1
    print('\n%d of %d steps done in the real Word%s. Report: %s' % (sum(1 for item in report if item['ok']), len(report), '' if not args.by_script else ' (the helper started by a script)', OUT_RUN.relative_to(ROOT)))
    return 0 if all(item['ok'] for item in report) else 1


if __name__ == '__main__':
    sys.exit(main())
