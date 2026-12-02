"""Patch only declared slots in retained legal DOCX. Never modify originals.
Amount-block replacement was explicitly approved by the user on 2026-12-01.
"""
from pathlib import Path
from copy import deepcopy
import hashlib, json, re, zipfile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1]
OUT=ROOT/'docs/working-byn'
NS='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
N={'w':NS}
def q(x):return '{%s}%s'%(NS,x)
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=N))
def replace(p, old, new):
    found=0
    for m in reversed(list(re.finditer(re.escape(old),text(p)))):
        start,end=m.span();at=0;inserted=False
        for t in p.xpath('.//w:t',namespaces=N):
            value=t.text or '';stop=at+len(value)
            if at<end and stop>start:
                left=max(0,start-at);right=min(len(value),end-at)
                t.text=value[:left]+(new if not inserted else '')+value[right:]
                t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
                inserted=True
            at=stop
        found+=1
    if not found:raise ValueError('Slot not found: '+repr(old))
    return found

def set_empty(p,value):
    assert not text(p),text(p)
    r=E.SubElement(p,q('r'));t=E.SubElement(r,q('t'));t.text=value

def settings(files,values):
    s=E.fromstring(files['word/settings.xml']);vs=s.find(q('docVars'))
    if vs is None:
        vs=E.Element(q('docVars'))
        # docVars precedes rsids and compatibility-era settings in the schema.
        anchor=s.find(q('rsids'))
        if anchor is not None:s.insert(s.index(anchor),vs)
        else:s.append(vs)
    for key,value in values.items():
        node=E.SubElement(vs,q('docVar'));node.set(q('name'),'STF.'+key);node.set(q('val'),value)
    files['word/settings.xml']=E.tostring(s,encoding='UTF-8',xml_declaration=True,standalone=True)

LICENSOR='Индивидуальный предприниматель Серебряков Денис Родионович'
manifest={'scope':'BYN; user-populated article-3 database; one font-complex position; no legal review', 'amount_change':'User approved full BYN wording with kopecks, replacing the complete original amount block', 'files':{}}
OUT.mkdir(exist_ok=True)
for role,name in [('contract','STF_Базовая_offline.docx'),('invoice','STF-Invoice.docx'),('act','STF-Act.docx')]:
    source=ROOT/'docs'/name
    with zipfile.ZipFile(source) as z:files={n:z.read(n) for n in z.namelist()}
    doc=E.fromstring(files['word/document.xml']);ps=doc.xpath('//w:p',namespaces=N)
    changes=[]
    def patch(index,old,new):
        count=replace(ps[index],old,new);changes.append({'paragraph':index,'from':old,'to':new,'count':count})
    if role.startswith('contract'):
        # Requisites have the same slots at different offsets in each original.
        offset=next(i for i,p in enumerate(ps) if text(p)=='УНП: 290447975')-125
        original_patch=patch
        def patch(index,old,new):
            original_patch(index+offset if index>=114 else index,old,new)
        patch(0,'№__','№{{NUMBER}}')
        patch(4,'«___» _______________ 20__ года','{{DATE}}')
        patch(6,'____________________','{{LICENSEE_PREAMBLE}}')
        patch(6,'________________','{{LICENSEE_REPRESENTATIVE}}')
        patch(6,'действующего на основании _________','{{LICENSEE_AUTHORITY}}')
        patch(next(i for i,p in enumerate(ps) if 'телефон: ___________' in text(p))-offset,'телефон: ___________','телефон: {{LICENSEE_PHONE}}');patch(next(i for i,p in enumerate(ps) if 'e-mail: ________________' in text(p))-offset,'e-mail: ________________','e-mail: {{LICENSEE_EMAIL}}')
        req='\n'.join(text(ps[i+offset]).strip() for i in [125,126,127,128,129,131])
        patch(125,'УНП: 290447975','{{LICENSOR_REQUISITES}}')
        for i in [126,127,128,129,131]:patch(i,text(ps[i+offset]),'')
        patch(132,'__________________________________','{{LICENSEE}}')
        patch(134,'УНП:____________','{{LICENSEE_REQUISITES}}')
        for i in [135,136,137,138]:patch(i,text(ps[i+offset]),'')
        patch(142,'______________/__________________','______________/{{LICENSEE_SIGNATORY}}')
        # Multiline requisites are inputs, not justified legal prose.
        for index in [125,134]:
            pr=ps[index+offset].find(q('pPr'))
            if pr is None:pr=E.Element(q('pPr'));ps[index+offset].insert(0,pr)
            jc=pr.find(q('jc'))
            if jc is None:jc=E.SubElement(pr,q('jc'))
            jc.set(q('val'),'left')

    else:
        patch(1,'№___ от __.__.____','№{{NUMBER}} от {{DATE}}')
        padding=text(ps[3])[len('г. Минск'):-len('__.__.2021')]
        patch(3,padding,'\t')
        patch(3,'__.__.2021','{{INVOICE_DATE}}' if role=='invoice' else '{{ACT_DATE}}')
        pr=ps[3].find(q('pPr'))
        if pr is None:pr=E.Element(q('pPr'));ps[3].insert(0,pr)
        tabs=pr.find(q('tabs'))
        if tabs is not None:pr.remove(tabs)
        tabs=E.Element(q('tabs'));tab=E.SubElement(tabs,q('tab'));tab.set(q('val'),'right')
        sect=doc.xpath('//w:sectPr',namespaces=N)[-1]
        size=sect.find(q('pgSz'));margins=sect.find(q('pgMar'))
        tab.set(q('pos'),str(int(size.get(q('w')))-int(margins.get(q('left')))-int(margins.get(q('right')))))
        anchor=next((v for v in pr if E.QName(v).localname in ['spacing','ind','jc','rPr']),None)
        if anchor is None:pr.append(tabs)
        else:pr.insert(pr.index(anchor),tabs)

        pi=5 if role=='invoice' else 7
        patch(pi,'№___ от __.__.____','№{{NUMBER}} от {{DATE}}')
        patch(pi,'____________________','{{LICENSEE_PREAMBLE}}');patch(pi,'________________','{{LICENSEE_REPRESENTATIVE}}');patch(pi,'действующего на основании _________','{{LICENSEE_AUTHORITY}}')
        amount_i=27 if role=='invoice' else 29
        patch(amount_i,'_____\u202c (_________) белорусских рублей','{{AMOUNT}} ({{AMOUNT_WORDS}})')
        table=doc.xpath('//w:tbl',namespaces=N)[0]
        rows=table.findall(q('tr'))
        for cell,key in zip(rows[1].findall(q('tc'))[1:],['FONT_NAME','FONT_FEATURES','AMOUNT']):
            p=cell.find(q('p'));set_empty(p,'{{'+key+'}}')
        total=rows[-1].findall(q('tc'))[-1];set_empty(total.find(q('p')),'{{AMOUNT}}')
        if role=='invoice':
            patch(0,'№__','№{{INVOICE_NUMBER}}')
            patch(40,'_______________________________','{{LICENSEE}}')
            patch(44,'_________________ /__________________','_________________ /{{LICENSEE_SIGNATORY}}')
    # Layout is intentionally normalized in working copies only (user request 2026-12-02).
    city_index=4 if role.startswith('contract') else 3
    city=ps[city_index]
    for child in list(city):
        if child.tag!=q('pPr'):city.remove(child)
    pr=city.find(q('pPr'))
    if pr is None:pr=E.Element(q('pPr'));city.insert(0,pr)
    for child in list(pr):
        if child.tag in [q('tabs'),q('ind'),q('jc')]:pr.remove(child)
    tabs=E.Element(q('tabs'));tab=E.SubElement(tabs,q('tab'));tab.set(q('val'),'right')
    sect=doc.xpath('//w:sectPr',namespaces=N)[-1];size=sect.find(q('pgSz'));margins=sect.find(q('pgMar'))
    tab.set(q('pos'),str(int(size.get(q('w')))-int(margins.get(q('left')))-int(margins.get(q('right')))))
    # pPr children are schema ordered below.
    pr.append(tabs)
    ind=E.SubElement(pr,q('ind'));ind.set(q('left'),'0');ind.set(q('right'),'0');ind.set(q('firstLine'),'0')
    E.SubElement(pr,q('jc')).set(q('val'),'left')
    r=E.SubElement(city,q('r'));E.SubElement(r,q('t')).text='г. Минск';E.SubElement(r,q('tab'))
    E.SubElement(r,q('t')).text='{{DATE}}' if role.startswith('contract') else ('{{INVOICE_DATE}}' if role=='invoice' else '{{ACT_DATE}}')
    # Record the full city/date replacement so text preservation is independently testable.
    changes=[c for c in changes if c['paragraph']!=city_index]
    with zipfile.ZipFile(source) as z:original_doc=E.fromstring(z.read('word/document.xml'))
    original_city=original_doc.xpath('//w:p',namespaces=N)[city_index]
    changes.append({'paragraph':city_index,'from':text(original_city),'to':text(city),'count':1,'layout':'city left, date right'})
    for r in doc.xpath('//w:r',namespaces=N):
        rp=r.find(q('rPr'))
        if rp is None:rp=E.Element(q('rPr'));r.insert(0,rp)
        for tag in ['sz','szCs','rFonts']:
            for old in list(rp.findall(q(tag))):rp.remove(old)
        fonts=E.Element(q('rFonts'))
        for key in ['ascii','hAnsi','eastAsia','cs']:fonts.set(q(key),'Times New Roman')
        rp.insert(0,fonts)
        E.SubElement(rp,q('sz')).set(q('val'),'22');E.SubElement(rp,q('szCs')).set(q('val'),'22')
    # A compact price table: uniform typography, no paragraph or first-line indents.
    for table in doc.xpath('//w:tbl',namespaces=N):
        for p in table.xpath('.//w:p',namespaces=N):
            pp=p.find(q('pPr'))
            if pp is None:pp=E.Element(q('pPr'));p.insert(0,pp)
            for tag in ['ind','spacing','jc']:
                for old in list(pp.findall(q(tag))):pp.remove(old)
            spacing=E.SubElement(pp,q('spacing'));spacing.set(q('before'),'0');spacing.set(q('after'),'0');spacing.set(q('line'),'240');spacing.set(q('lineRule'),'auto')
            ind=E.SubElement(pp,q('ind'));ind.set(q('left'),'0');ind.set(q('right'),'0');ind.set(q('firstLine'),'0')
            E.SubElement(pp,q('jc')).set(q('val'),'left')
        if not role.startswith('contract') and len(table.findall(q('tr'))[0].findall(q('tc')))==4:
            tp=table.find(q('tblPr'))
            width=int(size.get(q('w')))-int(margins.get(q('left')))-int(margins.get(q('right')))
            widths=[round(width*x) for x in [.045,.28,.445]];widths.append(width-sum(widths))
            for tag in ['tblW','tblInd','tblCellMar']:
                for old in list(tp.findall(q(tag))):tp.remove(old)
            tw=E.SubElement(tp,q('tblW'));tw.set(q('w'),str(width));tw.set(q('type'),'dxa')
            ti=E.SubElement(tp,q('tblInd'));ti.set(q('w'),'0');ti.set(q('type'),'dxa')
            mar=E.SubElement(tp,q('tblCellMar'))
            for side,pad in [('top',60),('left',80),('bottom',60),('right',80)]:
                n=E.SubElement(mar,q(side));n.set(q('w'),str(pad));n.set(q('type'),'dxa')
            grid=table.find(q('tblGrid'))
            for c,w in zip(grid,widths):c.set(q('w'),str(w))
            for row in table.findall(q('tr')):
                cells=row.findall(q('tc'))
                for cell,w in zip(cells,widths if len(cells)==4 else [sum(widths[:3]),widths[3]]):
                    cp=cell.find(q('tcPr'));cw=cp.find(q('tcW'))
                    if cw is None:cw=E.SubElement(cp,q('tcW'))
                    cw.set(q('w'),str(w));cw.set(q('type'),'dxa')
            for row in table.findall(q('tr')):
                trpr=row.find(q('trPr'))
                if trpr is not None:
                    for h in list(trpr.findall(q('trHeight'))):trpr.remove(h)
            tp=table.find(q('tblPr'))
            layout=tp.find(q('tblLayout'))
            if layout is None:layout=E.SubElement(tp,q('tblLayout'))
            layout.set(q('type'),'fixed')
            for cell in table.xpath('.//w:tc',namespaces=N):
                cp=cell.find(q('tcPr'))
                vm=cp.find(q('vAlign'))
                if vm is None:vm=E.SubElement(cp,q('vAlign'))
                vm.set(q('val'),'center')
    if role=='act':
        for tab in ps[5].xpath('.//w:r/w:tab',namespaces=N):tab.getparent().remove(tab)
        pp=ps[5].find(q('pPr'))
        if pp is None:pp=E.Element(q('pPr'));ps[5].insert(0,pp)
        ind=pp.find(q('ind'))
        if ind is None:ind=E.SubElement(pp,q('ind'))
        ind.set(q('firstLine'),'0');ind.set(q('left'),'0');ind.set(q('right'),'0')
    for rp in doc.xpath('//w:pPr/w:rPr',namespaces=N):
        for tag in ['sz','szCs']:
            for old in list(rp.findall(q(tag))):rp.remove(old)
            E.SubElement(rp,q(tag)).set(q('val'),'22')
    # Reorder affected property children as required by WordprocessingML.
    order=['pStyle','keepNext','keepLines','pageBreakBefore','framePr','widowControl','numPr','suppressLineNumbers','pBdr','shd','tabs','suppressAutoHyphens','kinsoku','wordWrap','overflowPunct','topLinePunct','autoSpaceDE','autoSpaceDN','bidi','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','mirrorIndents','suppressOverlap','jc','textDirection','textAlignment','textboxTightWrap','outlineLvl','divId','cnfStyle','rPr','sectPr','pPrChange']
    rorder=['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath','rPrChange']
    for prop in doc.xpath('//w:pPr|//w:rPr',namespaces=N):
        rank=order if prop.tag==q('pPr') else rorder
        prop[:]=sorted(prop,key=lambda v:rank.index(E.QName(v).localname) if E.QName(v).localname in rank else 999)
    for t in doc.xpath('//w:t',namespaces=N):
        if '\t' in (t.text or ''):
            pieces=t.text.split('\t');t.text=pieces[0]
            for piece in reversed(pieces[1:]):
                nt=E.Element(q('t'));nt.text=piece;t.addnext(nt);t.addnext(E.Element(q('tab')))
    for prop in doc.xpath('//w:tcPr|//w:tblPr',namespaces=N):
        rank=(['cnfStyle','tcW','gridSpan','hMerge','vMerge','tcBorders','shd','noWrap','tcMar','textDirection','tcFitText','vAlign','hideMark','headers','cellIns','cellDel','cellMerge','tcPrChange'] if prop.tag==q('tcPr') else ['tblStyle','tblpPr','tblOverlap','bidiVisual','tblStyleRowBandSize','tblStyleColBandSize','tblW','jc','tblCellSpacing','tblInd','tblBorders','shd','tblLayout','tblCellMar','tblLook','tblCaption','tblDescription','tblPrChange'])
        prop[:]=sorted(prop,key=lambda v:rank.index(E.QName(v).localname) if E.QName(v).localname in rank else 999)
    files['word/document.xml']=E.tostring(doc,encoding='UTF-8',xml_declaration=True,standalone=True)
    meta={'currency':'BYN','fixedLicensor':LICENSOR,'templatePack':'basic-offline-byn-2'}
    if role.startswith('contract'):meta['defaultLicensorRequisites']=req
    settings(files,meta)
    target=OUT/(role+'.docx')
    with zipfile.ZipFile(target,'w',zipfile.ZIP_DEFLATED) as z:
        for n,b in files.items():z.writestr(n,b)
    manifest['files'][role]={'source':name,'sha256':hashlib.sha256(source.read_bytes()).hexdigest(),'patches':changes,'fields':sorted(set(re.findall(r'\{\{([A-Z_]+)\}\}',text(doc))))}
(OUT/'bindings.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2)+'\n')
print('Prepared contract, invoice and act; original sources retained')

# A macro-free Word card compatible with the native builder; no invented licensee data.
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
card=Document();section=card.sections[0]
section.page_width=Cm(21);section.page_height=Cm(29.7)
section.left_margin=section.right_margin=Cm(1.6)
section.top_margin=section.bottom_margin=Cm(1.7)
style=card.styles['Normal'];style.font.name='Times New Roman';style.font.size=Pt(11)
style.paragraph_format.space_after=Pt(3)
title=card.add_paragraph('Карточка договора BYN','Title')
for run in title.runs:run.font.name='Times New Roman';run.font.size=Pt(18);run.font.color.rgb=RGBColor(0,0,0)
card.add_paragraph('Заполните пустые значения. Даты — например 2 декабря 2016 года. Также допустимы 02.12.2016 и 2016-12-02. Комплект предназначен для одной позиции шрифтового комплекса и валюты BYN. Лицензиар указан по исходному договору. Подписи ставятся в собранном документе.')
fields=[
 ('NUMBER','Номер договора',''),('DATE','Дата договора',''),('CURRENCY','Валюта','BYN'),('AMOUNT','Общая сумма',''),
 ('LICENSOR','Лицензиар',LICENSOR),('LICENSEE','Лицензиат',''),('LICENSOR_REQUISITES','Реквизиты лицензиара',req),('LICENSEE_REQUISITES','Реквизиты лицензиата',''),
 ('LICENSEE_PREAMBLE','Лицензиат в преамбуле',''),('LICENSEE_REPRESENTATIVE','В лице (кого): директора …',''),('LICENSEE_AUTHORITY','Полная фраза: действующего на основании Устава',''),('LICENSEE_PHONE','Телефон лицензиата',''),('LICENSEE_EMAIL','E-mail лицензиата',''),('LICENSEE_SIGNATORY','ФИО под подписью (без склонения)',''),
 ('INVOICE_NUMBER','Номер счёта',''),('INVOICE_DATE','Дата счёта',''),('ACT_DATE','Дата акта',''),('FONT_NAME','Шрифтовой комплекс',''),('FONT_FEATURES','Характеристики и объём использования','')]
table=card.add_table(rows=1,cols=3);table.style='Table Grid';table.autofit=False
for c,w in zip(table.columns,[4.1,9.3,4.4]):c.width=Cm(w)
for c,s in zip(table.rows[0].cells,['Поле','Значение','Код']):c.text=s
for key,label,default in fields:
 cells=table.add_row().cells
 for c,v in zip(cells,[label,default,key]):c.text=v
 for p in cells[2].paragraphs:
  for run in p.runs:run.font.size=Pt(8)
for row in table.rows:
 pr=row._tr.get_or_add_trPr();pr.append(OxmlElement('w:cantSplit'))
pr=table.rows[0]._tr.get_or_add_trPr();pr.append(OxmlElement('w:tblHeader'))
for cell in table.rows[0].cells:
 for run in cell.paragraphs[0].runs:run.bold=True
for st in ['Title','Heading 2']:
    card.styles[st].font.color.rgb=RGBColor(0,0,0)
    pr=card.styles[st]._element.find(qn('w:pPr'))
    if pr is not None:
        for border in list(pr.findall(qn('w:pBdr'))):pr.remove(border)
pr=title._p.get_or_add_pPr()
borders=OxmlElement('w:pBdr')
for side in ['top','left','bottom','right','between','bar']:
    border=OxmlElement('w:'+side);border.set(qn('w:val'),'nil');borders.append(border)
pr.append(borders)
card.add_paragraph('Модули',style='Heading 2')
card.add_paragraph('Типы статьи 3 вы создаёте и наполняете сами. Во встроенной карточке выберите нужные типы и порядок. Их текст вставляется в поле MODULES общей части договора.')
modules=card.add_table(rows=1,cols=4);modules.style='Table Grid'
for cell,v in zip(modules.rows[0].cells,['Код модуля','Название','Включить','Порядок']):cell.text=v
vs=OxmlElement('w:docVars')
for key,value in [('kind','card'),('managed','no')]:
 node=OxmlElement('w:docVar');node.set(qn('w:name'),'STF.'+key);node.set(qn('w:val'),value);vs.append(node)
anchor=card.settings._element.find(qn('w:rsids'))
if anchor is None:card.settings._element.append(vs)
else:card.settings._element.insert(card.settings._element.index(anchor),vs)
card.core_properties.author='License Builder';card.core_properties.last_modified_by='License Builder'
card.save(OUT/'card.docx')
(OUT/'card-fields.json').write_text(json.dumps([{'key':k,'label':l,'default':v} for k,l,v in fields],ensure_ascii=False,indent=2)+'\n')
