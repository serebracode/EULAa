"""License Builder in the real Word of this Mac.

A copy of the real template is opened in Word. The pane inside Word — driven as a user drives
it, through the self-check the helper opens for a script — marks a field, links its second
occurrence, assigns the place of article 3 and saves the template. Then a licence is filled in;
when the checks pass, it is built into one document, which are read back and rendered page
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

The contract fields follow scripts/prepare-library.py. Live results and remaining gaps are
recorded in docs/word-panel-handoff.md.

    python3 tests/word_smoke.py                 the helper started by the script: opens nothing, installs nothing
    python3 tests/word_smoke.py --app           isolated app process, opens results in Word without changing settings
    python3 tests/word_smoke.py --keep          leaves the scratch folder to look at
"""
import argparse, base64, hashlib, http.client, json, os, shutil, signal, ssl, subprocess, sys, tempfile, time, unicodedata, zipfile
from pathlib import Path
from xml.etree import ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / 'release/word-panel/License Builder Helper.app'
HELPER = APP / 'Contents/MacOS/LicenseBuilderHelper'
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
FIND = '''on run argv
  set docName to item 1 of argv
  set needle to item 2 of argv
  with timeout of 30 seconds
    tell application id "com.microsoft.Word"
      tell document docName
        activate object
        select (create range start 0 end 0)
      end tell
      execute find (find object of selection) find text (item 3 of argv) match case true match wildcards false find format false wrap find find stop
      set r to text object of selection
      if (content of r) is not needle then error "Word did not find the selection anchor."
      return (start of content of r) as text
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
    end tell
  end timeout
end run
'''
FRONTMOST = 'ObjC.import("AppKit"); $.NSWorkspace.sharedWorkspace.frontmostApplication.localizedName'


def name(value):
    return unicodedata.normalize('NFC', value)


def documents():
    return [name(item) for item in osa(DOCUMENTS).split('\n') if item.strip()]


FULL_NAME = '''on run argv
    tell application id "com.microsoft.Word" to set p to full name of document (item 1 of argv) as text
    if p starts with "/" then return p
    if p does not contain ":" then return ""
    return POSIX path of (p as alias)
end run
'''


def matches_document(path):
    actual = name(osa(FULL_NAME, path.name))
    return actual.startswith('/') and name(str(Path(actual).resolve())) == name(str(path.resolve()))


def opened_outputs(built, before):
    current = documents()
    return (len(built) == 1 and not set(built).intersection(before)
            and all(current.count(label) == 1 and matches_document(path)
                    for label, path in built.items()))


def files_of(folder):
    """The files of a folder by the name Word shows them under."""
    return {name(path.name): path for path in folder.iterdir() if not path.name.startswith('.')}


def open_document(path, name):
    """Opens a file in Word, in front: the pane of a document works only while its window is not hidden."""
    subprocess.run(['/usr/bin/open', '-b', WORD, str(path)], check=True)
    until(lambda: name in documents(), 'Word to open ' + name, 60)
    if not matches_document(path):
        raise Smoke('Unexpected Word document path for ' + name)
    OPENED.append(path)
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


def find_position(doc, anchor):
    query = anchor.replace('^', '^^').replace('\t', '^t').replace('\r', '^p')
    return int(osa(FIND, doc, anchor, query))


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
    args = (['--serve', str(APP / 'Contents/Resources/web'), str(CERTIFICATE), str(library), str(PORT),
             'https://api.github.com', str(APP / 'Contents/Resources/seed')] if by_script
            else ['--smoke-app', str(library)])
    with open(WORK / 'helper.log', 'w', encoding='utf-8') as log:
        PROCESSES.append(subprocess.Popen([str(HELPER), *args], stdout=log, stderr=subprocess.STDOUT,
                                          env=dict(os.environ, LB_TRACE='1')))
    wanted = library.resolve()
    def ready():
        if PROCESSES[-1].poll() is not None:
            return 'exited'
        return Path(api('status', seconds=10)[1].get('library', '')).resolve() == wanted
    if until(ready, 'the helper to serve the scratch library', 60) == 'exited':
        raise Smoke('Helper exited before startup. See ' + str(WORK / 'helper.log'))


def stop_own_helper():
    while PROCESSES:
        process = PROCESSES.pop()
        if process.poll() is None:
            process.terminate()
            process.wait(timeout=20)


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
    global WORK, OUT_RUN, SCRATCH_NAME
    if helper_pid() is not None:
        raise Smoke('Port %d is taken by another process. The test stops nothing that it did not start; free the port and run again.' % PORT)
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
        text = osa(TEXT, SCRATCH_NAME)
        quoted = text.index('«___»', at)
        # Content controls can add boundary positions that Word omits from its text.
        # Locate the entire quoted day first so we never link an adjacent blank.
        for delta in (0, 1, 2, -1, -2):
            start = quoted + delta
            if osa(SELECT, SCRATCH_NAME, start, start + len('«___»')) == '«___»':
                chosen = osa(SELECT, SCRATCH_NAME, start + 1, start + 4)
                if chosen == '___':
                    break
        else:
            raise Smoke('Word did not select the blank inside the quoted day.')
        click('[data-action="make-field"]')
        pane({'do': 'set', 'selector': '#d-title', 'value': 'номер договора'})
        pane({'do': 'click', 'selector': '#dialog .primary'})
        dialog = state()['dialog']
        click('#dialog .primary')
        current = state()
        got = current['view']['document']['fields']
        step(dialog and 'уже есть' in dialog['title'] and got == [{'title': 'Номер договора', 'tag': 'LBV_NUMBER', 'count': 2}], 'The second occurrence joined the first field', got)

        # Remove the temporary link before marking the actual date.
        before_unlink = osa(TEXT, SCRATCH_NAME)
        click('[data-action="untag"][data-tag="LBV_NUMBER"]')
        click('#dialog .primary')
        step(not state()['view']['document']['fields'] and osa(TEXT, SCRATCH_NAME) == before_unlink,
             'Both temporary tags are removed without changing the text')

        def mark(key, title, anchor, value=None, rest_of_cell=False):
            live = osa(TEXT, SCRATCH_NAME)
            if live.count(anchor) != 1:
                raise Smoke('Expected exactly one selection anchor for ' + key)
            start = find_position(SCRATCH_NAME, anchor)
            if rest_of_cell:
                offset = live.index(anchor)
                # Exclude the final paragraph mark of the cell. Word may otherwise
                # select the entire cell, including text before our anchor.
                value = live[offset:live.index('\x07', offset)].removesuffix('\r')
            else:
                value = anchor if value is None else value
                start += anchor.index(value)
            if osa(SELECT, SCRATCH_NAME, start, start + len(value)) != value:
                raise Smoke('Word did not select the expected text for ' + key)
            click('[data-action="make-field"]')
            pane({'do': 'set', 'selector': '#d-title', 'value': title})
            click('#dialog .primary')
            current = state()
            step({'tag': 'LBV_' + key, 'title': title, 'count': 1} in current['view']['document']['fields'],
                 'Marked ' + key, current['notice'])

        mark('NUMBER', 'Номер договора', 'ЛИЦЕНЗИОННЫЙ ДОГОВОР №__', '__')
        mark('LICENSE_SCOPE', 'Название лицензии', '«БАЗОВАЯ»', 'БАЗОВАЯ')
        mark('CITY', 'Город', 'г. Минск\t', 'Минск')
        mark('DATE', 'Дата договора', '«___» _______________ 20__ года')
        mark('LICENSEE_PREAMBLE', 'Лицензиат в преамбуле', 'и ____________________, в лице', '____________________')
        mark('LICENSEE_REPRESENTATIVE', 'В лице', 'в лице ________________,', '________________')
        mark('LICENSEE_AUTHORITY', 'Основание полномочий', 'действующего на основании _________,', '_________')
        mark('LICENSEE_PHONE', 'Телефон лицензиата', 'от Лицензиата: телефон: ___________,', '___________')
        mark('LICENSEE_EMAIL', 'E-mail лицензиата', 'e-mail: ________________;', '________________')
        mark('LICENSEE', 'Лицензиат', '__________________________________\r\rУНП:____________', '__________________________________')
        text = osa(TEXT, SCRATCH_NAME)
        licensor = next(line for line in text.split('\r') if line.startswith('УНП: ') and line[5:].isdigit())
        mark('LICENSOR_REQUISITES', 'Реквизиты лицензиара', licensor, rest_of_cell=True)
        mark('LICENSEE_REQUISITES', 'Реквизиты лицензиата', 'УНП:____________', rest_of_cell=True)
        mark('LICENSEE_SIGNATORY', 'ФИО под подписью', '/__________________', '__________________')

        # 4. The place of article 3: the paragraphs of the article, selected whole, with the
        # mark of the last one. How many they are is read from what Word hands back as its text.
        text = osa(TEXT, SCRATCH_NAME)
        first = text.index('Лицензиат вправе использовать Шрифтовое ПО для встраивания')
        last = text.index('Лицензиат обязуется обеспечить должную защиту', first)
        end = text.index('\r', last) + 1
        article = text[first:end]
        expected = article.count('\r')
        # Ask Word for its own positions instead of counting hidden markers in Python.
        start = find_position(SCRATCH_NAME, 'Лицензиат вправе использовать Шрифтовое ПО для встраивания')
        last_start = find_position(SCRATCH_NAME, 'Лицензиат обязуется обеспечить должную защиту')
        chosen = osa(SELECT, SCRATCH_NAME, start, last_start + len(text[last:end]))
        if chosen != article:
            raise Smoke('Word did not select exactly the paragraphs of article 3 (got %d chars, expected %d).' % (len(chosen), len(article)))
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
        fields = sorted((control['tag'], control['title']) for control in marked if control['tag'].startswith('LBV_'))
        seed = controls(ROOT / 'word-panel/seed/templates/contract.docx')
        expected_fields = sorted((entry['tag'], 'В лице' if entry['tag'] == 'LBV_LICENSEE_REPRESENTATIVE' else entry['title'])
                                 for entry in seed if entry['tag'].startswith('LBV_'))
        step(dialog and 'Заменить шаблон' in dialog['title'] and fields == expected_fields and len(fields) == 13 and len(zone) == 1 and zone[0]['paragraphs'] == expected == 13 and zone[0]['numbered'],
              'The document became the contract template of the library', '%d fields, place of article 3: %s' % (len(fields), zone and '%d paragraphs, a list: %s' % (zone[0]['paragraphs'], zone[0]['numbered'])))

        # 6. Fill the licence using the templates and choose two rights blocks.
        pane({'do': 'tab', 'name': 'licence'})
        fill = dict(FILL)
        if not by_script:
            fill['NUMBER'] += '-' + WORK.name.rsplit('-', 1)[-1]
        for key, value in fill.items():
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

        before_build = documents()
        expected_names = {f"Договор {fill['NUMBER']}.docx"}
        if not by_script and expected_names.intersection(before_build):
            raise Smoke('A document with a test output name is already open. Build skipped.')
        click('[data-action="prepare"]')
        pane({'do': 'click', 'selector': '[data-action="build"]'})
        osa(ACTIVATE, SCRATCH_NAME)
        until(lambda: state()['view']['built'], 'the build', 120)
        current = state()
        result = current['view']['built']
        folder = (library / result['folder']).resolve()
        if folder.parent != (library / 'output').resolve():
            raise Smoke('The panel returned a folder outside the test output directory.')
        built = {key: path for key, path in files_of(folder).items()
                 if key.endswith('.docx') and not key.startswith('~$')}
        files = sorted(built)
        step(result['documents'] == ['Договор', 'Счёт', 'Акт'] and len(files) == 1, 'Договор, счёт и акт are built into the library', '%s: %s' % (folder.name, ', '.join(files)))
        if by_script:
            step(not result['opened'], 'The scripted helper writes files without opening them')
        else:
            step(result.get('opened') is True and set(built) == expected_names,
                 'The app requested one combined file in Word', files)
            until(lambda: opened_outputs(built, before_build), 'Word to open the exact combined output path', 60)
            OPENED.extend(built.values())
            step(True, 'Word opened one new combined document from the test library', files)

        # 7. Read back: what the files say, and what Word shows of them.
        contract = next(path for label, path in built.items() if label.startswith('Договор'))
        body = text_of(contract)
        checked = [fill['NUMBER'], '«2» декабря 2026 года', 'ООО «Ромашка»', 'действующего на основании Устава']
        step(all(item in body for item in checked) and 'LBV_' not in body and 'LBP_' not in body, 'The contract says what was filled in', [item for item in checked if item not in body])
        zone = [control for control in controls(contract) if control['tag'] == 'LBP_RIGHTS_ARTICLE_3']
        held = sum(paragraphs_of(library / 'rights' / (right + '.docx')) for right in RIGHTS)
        sections = [[]]
        for node in E.fromstring(package(contract)['word/document.xml']).find('{%s}body' % W):
            sections[-1].append(said(node))
            if node.find('{%s}pPr/{%s}sectPr' % (W, W)) is not None:
                sections.append([])
        texts = [''.join(part) for part in sections]
        step(len(texts) == 3 and fill['NUMBER'] in texts[0] and 'СФ-2026-007' in texts[1]
             and '15.12.2026' in texts[2], 'One DOCX contains contract, invoice and act in order')
        sums = [label for label, part in zip(['Счёт', 'Акт'], texts[1:]) if '1200,50' in part and 'одна тысяча двести белорусских рублей 50 копеек' in part]
        step(bool(zone) and zone[0]['paragraphs'] == held and zone[0]['numbered'] and len(sums) == 2, 'Article 3 holds the two chosen blocks as one list; the sum is in the invoice and the act',
              '%s paragraphs of %s; the sum is in: %s' % (zone[0]['paragraphs'] if zone else 0, held, ', '.join(sums)))
        pages = OUT_RUN / 'pages'
        pdfs = OUT_RUN / 'pdf'
        pdfs.mkdir()
        for index, (label, path) in enumerate(sorted(built.items()), 1):
            copy = WORK / ('Render-%s-%d.docx' % (WORK.name, index))
            shutil.copyfile(path, copy)
            open_document(copy, copy.name)
            pdf = pdfs / (Path(label).stem + '.pdf')
            osa(PDF, copy.name, str(pdf))
            step(pdf.is_file() and pdf.stat().st_size > 0, 'Word exported ' + label, str(pdf.relative_to(ROOT)))
            if PDF2PNG.is_file():
                folder = pages / pdf.stem
                subprocess.run([str(PDF2PNG), str(pdf), str(folder), '1.5'], check=True, capture_output=True)
                count = len(list(folder.glob('*.png')))
                step(count > 0, 'Rendered ' + label, '%d pages in %s' % (count, folder.relative_to(ROOT)))
        if not PDF2PNG.is_file():
            print('— PNG rendering skipped: PDF renderer not found.', flush=True)
    except Halt as halt:
        print('— The run stops here: %s.' % halt, flush=True)
    except Smoke as error:
        report.append({'ok': False, 'step': 'The smoke test stopped', 'detail': str(error)})
        raise
    finally:
        for item in reversed(OPENED):
            try:
                if matches_document(item):
                    osa(CLOSE, item.name)
            except Smoke:
                pass
        stop_own_helper()
        (OUT_RUN / 'report.json').write_text(json.dumps({'scripted': by_script, 'template': str(template), 'scratch': SCRATCH_NAME, 'steps': report}, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
        if not keep:
            shutil.rmtree(WORK, ignore_errors=True)
    return report


def main():
    parser = argparse.ArgumentParser(description='License Builder in the real Word of this Mac.')
    parser.add_argument('--app', dest='by_script', action='store_false', help='run an isolated app instance and verify auto-open in Word')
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
