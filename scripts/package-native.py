"""Package source-only VBA as a genuine Word macro template, without running it."""
from pathlib import Path
import sys
import re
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
# Word requires supplemental macro metadata linked from the VBA project itself.
# Generic Open XML validation alone does not enforce this cross-part requirement.
wne = 'http://schemas.microsoft.com/office/word/2006/wordml'
supplement = ET.Element('{%s}vbaSuppData' % wne, nsmap={'wne': wne})
catalog = ET.SubElement(supplement, '{%s}mcds' % wne)
for module in sorted((Path(__file__).resolve().parents[1] / 'native/vba').glob('*.bas')):
    for procedure in re.findall(r'(?im)^Public Sub ([A-Za-z_][A-Za-z_0-9]*)\s*\(', module.read_text()):
        name = f'STFLicenseBuilder.{module.stem}.{procedure}'
        ET.SubElement(catalog, '{%s}mcd' % wne, {
            '{%s}macroName' % wne: name.upper(), '{%s}name' % wne: name,
            '{%s}bEncrypt' % wne: '00', '{%s}cmg' % wne: '56'})
files['word/vbaData.xml'] = ET.tostring(supplement, encoding='utf-8', xml_declaration=True)
rels_ns = 'http://schemas.openxmlformats.org/package/2006/relationships'
relations = ET.Element('{%s}Relationships' % rels_ns, nsmap={None: rels_ns})
ET.SubElement(relations, '{%s}Relationship' % rels_ns, {
    'Id': 'rIdVbaData', 'Type': 'http://schemas.microsoft.com/office/2006/relationships/wordVbaData',
    'Target': 'vbaData.xml'})
files['word/_rels/vbaProject.bin.rels'] = ET.tostring(relations, encoding='utf-8', xml_declaration=True)
ET.SubElement(root, '{http://schemas.openxmlformats.org/package/2006/content-types}Override', {
    'PartName': '/word/vbaData.xml', 'ContentType': 'application/vnd.ms-word.vbaData+xml'})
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
