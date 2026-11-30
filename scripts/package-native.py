"""Package source-only VBA as a genuine Word macro template, without running it."""
from pathlib import Path
import sys
import zipfile
from lxml import etree as ET

source, target = map(Path, sys.argv[1:3])
with zipfile.ZipFile(source) as archive:
    files = {i.filename: archive.read(i.filename) for i in archive.infolist()}
root = ET.fromstring(files['[Content_Types].xml'])
main_part = None
for item in root:
    if item.get('ContentType') == 'application/vnd.ms-word.document.macroEnabled.main+xml':
        main_part = item.get('PartName').lstrip('/')
        item.set('PartName', '/word/document.xml')
        item.set('ContentType', 'application/vnd.ms-word.template.macroEnabledTemplate.main+xml')
if not main_part or 'word/vbaProject.bin' not in files:
    raise ValueError('Compiler output is missing its Word VBA carrier')
if main_part != 'word/document.xml':
    files['word/document.xml'] = files.pop(main_part)
    old_rels = 'word/_rels/' + Path(main_part).name + '.rels'
    if old_rels in files:
        files['word/_rels/document.xml.rels'] = files.pop(old_rels)
# Remove the build machine's attached-template relationship and normalize the main part URI.
for name in list(files):
    if not name.endswith('.rels'):
        continue
    rels = ET.fromstring(files[name])
    for item in list(rels):
        if item.get('Target', '').lstrip('/') == main_part:
            item.set('Target', '/word/document.xml')
        if item.get('Type', '').endswith('/attachedTemplate'):
            rels.remove(item)
    files[name] = ET.tostring(rels, encoding='utf-8', xml_declaration=True)
settings = ET.fromstring(files['word/settings.xml'])
for item in settings.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}attachedTemplate'):
    settings.remove(item)
files['word/settings.xml'] = ET.tostring(settings, encoding='utf-8', xml_declaration=True)
files['[Content_Types].xml'] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
# Drop template-fixture author metadata from the generated add-in only.
core = ET.fromstring(files['docProps/core.xml'])
for element in core:
    if ET.QName(element).localname in ('creator', 'lastModifiedBy'):
        element.text = 'SerebroCode'
files['docProps/core.xml'] = ET.tostring(core, encoding='utf-8', xml_declaration=True)
with zipfile.ZipFile(target, 'w', compression=zipfile.ZIP_DEFLATED) as archive:
    for name, content in files.items():
        archive.writestr(name, content)
print(f'Packaged {target.name}: DOTM content type, VBA and ribbon; no build-path dependency')
