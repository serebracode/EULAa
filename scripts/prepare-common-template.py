"""Article 3 assembly only. Retain the common template outside the declared slots.
The user explicitly deferred legal review and identified article 3 as the rights module.
"""
from pathlib import Path
from copy import deepcopy
import zipfile,json,hashlib
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1];OUT=ROOT/'docs/working-byn'
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';N={'w':W};q=lambda s:'{'+W+'}'+s
text=lambda p:''.join(p.xpath('.//w:t/text()',namespaces=N))
def read(p):
 with zipfile.ZipFile(p) as z:return {n:z.read(n) for n in z.namelist()}
def write(p,files):
 with zipfile.ZipFile(p,'w',zipfile.ZIP_DEFLATED) as z:
  for n,b in files.items():z.writestr(n,b)
def section(body):
 ps=list(body)
 start=next(i for i,p in enumerate(ps) if 'ПОРЯДОК И РАЗРЕШЕННЫЕ' in text(p))
 end=next(i for i,p in enumerate(ps) if i>start and 'ИСКЛЮЧЕННЫЕ СПОСОБЫ' in text(p))
 return start,end
def styles(files):
 r=E.fromstring(files['word/styles.xml'])
 for level in [1,2]:
  sid='STFLevel'+str(level)
  if r.xpath('./w:style[@w:styleId="'+sid+'"]',namespaces=N):continue
  st=E.SubElement(r,q('style'));st.set(q('type'),'paragraph');st.set(q('customStyle'),'1');st.set(q('styleId'),sid)
  E.SubElement(st,q('name')).set(q('val'),'STF Level '+str(level));E.SubElement(st,q('basedOn')).set(q('val'),'Normal')
  rp=E.SubElement(st,q('rPr'));fonts=E.SubElement(rp,q('rFonts'))
  for a in ['ascii','hAnsi','cs']:fonts.set(q(a),'Times New Roman')
  E.SubElement(rp,q('sz')).set(q('val'),'22')
 files['word/styles.xml']=E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True)
def mark(p,level):
 pp=p.find(q('pPr'))
 if pp is None:pp=E.Element(q('pPr'));p.insert(0,pp)
 st=pp.find(q('pStyle'))
 if st is None:st=E.Element(q('pStyle'));pp.insert(0,st)
 st.set(q('val'),'STFLevel'+str(level))
def meta(files,items):
 r=E.fromstring(files['word/settings.xml']);vs=r.find(q('docVars'))
 for key,val in items.items():
  old=vs.xpath('./w:docVar[@w:name="STF.'+key+'"]',namespaces=N)
  n=old[0] if old else E.SubElement(vs,q('docVar'))
  n.set(q('name'),'STF.'+key);n.set(q('val'),val)
 files['word/settings.xml']=E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True)
manifest={'common_source':'contract.docx','outside_article_3':'unchanged text except license title slot','legal_review':'deferred by user','rights_database':'user populated; no types installed'}
files=read(OUT/'contract.docx');r=E.fromstring(files['word/document.xml']);body=r.find(q('body'));a,b=section(body)
removed=[text(p) for p in list(body)[a+1:b]]
for p in list(body)[a+1:b]:body.remove(p)
p=E.Element(q('p'));run=E.SubElement(p,q('r'));E.SubElement(run,q('t')).text='{{MODULES}}';body.insert(a+1,p)
# The rest of the common contract remains a single numbered sequence.
for p in body.findall(q('p')):
 np=p.find('w:pPr/w:numPr',N)
 if np is not None:
  num=np.find(q('numId'));level=np.find(q('ilvl'))
  if num is not None and level is not None and num.get(q('val')) in ['3','4'] and level.get(q('val')) in ['0','1']:mark(p,int(level.get(q('val')))+1)
title=body.findall(q('p'))[1]
for child in list(title):
 if child.tag!=q('pPr'):title.remove(child)
run=E.SubElement(title,q('r'));rp=E.SubElement(run,q('rPr'));E.SubElement(rp,q('b'));E.SubElement(rp,q('sz')).set(q('val'),'22');E.SubElement(run,q('t')).text='{{LICENSE_SCOPE}}'
styles(files);meta(files,{'rightsAssembly':'article3','templatePack':'basic-offline-byn-2'})
files['word/document.xml']=E.tostring(r,encoding='UTF-8',xml_declaration=True,standalone=True);write(OUT/'contract-common.docx',files)
manifest['removed_article3']=removed
(OUT/'common-bindings.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2)+'\n')
print('Prepared common template with an empty article-3 insertion slot; no rights types populated')
