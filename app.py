from io import BytesIO
from zipfile import BadZipFile
from pptx.opc.constants import RELATIONSHIP_TYPE as PPT_REL
from pptx.oxml.ns import qn
from pathlib import Path
from datetime import datetime
import streamlit as st
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Pt
from docx import Document
from docx.shared import Pt as WordPt

def number(n, percent=False):
    if n is None:
        return '—'
    return f'{n * (100 if percent else 1):,.2f}'.replace(',', ' ').replace('.', ',') + (' %' if percent else '')

def read(file):
    return list(load_workbook(BytesIO(file.getvalue()), data_only=True).active.values)

def binary(obj):
    out = BytesIO()
    obj.save(out)
    return out.getvalue()

MODELS = Path(__file__).parent / 'modeles'

def model_input(mode):
    ppt = st.file_uploader('Déposer un modèle PowerPoint (facultatif)', type=['pptx'], key='ppt_'+mode,
        help='Le fichier remplace le modèle enregistré pour ce rapport.')
    doc = st.file_uploader('Déposer un modèle Word pour la synthèse (facultatif)', type=['docx'], key='doc_'+mode)
    st.caption('Modèle PowerPoint actif · '+(ppt.name if ppt else ('En Suite — Budget' if mode=='budget' else 'Bilan propriétaire')))
    return (BytesIO(ppt.getvalue()) if ppt else MODELS/(mode+'.pptx'),
            BytesIO(doc.getvalue()) if doc else MODELS/'synthese.docx')

def clear_slides(deck, keep=()):
    ids=deck.slides._sldIdLst
    for i in reversed(range(len(ids))):
        if i not in keep:
            item=ids[i];deck.part.drop_rel(item.rId);ids.remove(item)

def word_heading(doc, text, level):
    from docx.enum.style import WD_STYLE_TYPE
    name = 'Title' if level == 0 else f'Heading {level}'
    if name in doc.styles and doc.styles[name].type == WD_STYLE_TYPE.PARAGRAPH:
        return doc.add_paragraph(text, style=name)
    # Use the template's default font when the named paragraph style is absent.
    paragraph = doc.add_paragraph()
    paragraph.paragraph_format.keep_with_next = True
    run = paragraph.add_run(text)
    run.bold = True
    run.font.size = WordPt(22 if level == 0 else 14)
    return paragraph

def output(deck, title, sections, notes, word, docmodel):
    st.download_button('Télécharger le PowerPoint', binary(deck), 'Presentation.pptx',on_click='ignore')
    if word:
        doc=Document(docmodel)
        for node in list(doc._element.body):
            if node.tag.rsplit('}',1)[-1]!='sectPr':doc._element.body.remove(node)
        word_heading(doc,title,0)
        for label,body in sections:
            word_heading(doc,label,2)
            doc.add_paragraph(body)
        word_heading(doc,'Notes du manager',2)
        doc.add_paragraph(notes)
        st.download_button('Télécharger la synthèse Word',binary(doc),'Synthese.docx',on_click='ignore')

def budget_blocks(rows):
    hotels = {}
    hotel = period = None
    for row in rows:
        label = row[0]
        if not isinstance(label, str):
            continue
        if label[:4].isdigit() and ' | ' in label:
            period = label
            hotels[hotel][period] = {'mois':row[1:14]}
        elif not any(v is not None for v in row[1:]) and not label.startswith(('Données fictives','*')):
            hotel, period = label, None
            hotels[hotel] = {}
        elif period and any(isinstance(v,(float,int)) for v in row[1:]):
            hotels[hotel][period][label] = row[1:14]
    return {k:v for k,v in hotels.items() if v}

def budget():
    file = st.file_uploader('Classeur budgétaire',type='xlsx')
    pptmodel,docmodel=model_input('budget')
    if not file:return
    hotels = budget_blocks(read(file))
    hotel = st.selectbox('Hôtel',list(hotels))
    if not hotel:return
    blocks = hotels[hotel]
    target = st.selectbox('Budget proposé',[k for k in blocks if k.endswith('Budget proposé')])
    if not target:return
    year = int(target[:4])
    forecast = blocks[f'{year-1} | Atterrissage']
    actual = blocks[f'{year-2} | Réalisé']
    older = blocks[f'{year-3} | Réalisé']
    initial = blocks[f'{year-1} | Budget initial']
    proposed = blocks[target]
    revenue, revpar = 'CA hébergement TTC','RevPAR TTC'
    st.write('Mois prévisionnels de l’atterrissage : '+', '.join(m for m in forecast['mois'][:12] if '*' in str(m)))
    st.metric('Budget hébergement TTC',number(proposed[revenue][-1])+' €')
    first = st.checkbox('Atterrissage',True)
    second = st.checkbox('Budget proposé',True)
    analyse = st.checkbox('Ajouter une phrase d’analyse par slide',False,key='analyse_budget')
    word = st.checkbox('Ajouter une synthèse propriétaire')
    notes = st.text_area('Contexte du manager')
    if not (first or second) or not st.button('Générer la présentation'):return
    def diff(a,b):
        return [v/u-1 if u else None for v,u in zip(a[revenue],b[revenue])]
    deck = Presentation(pptmodel)
    indexes={}
    for i,slide in enumerate(deck.slides):
        for shape in slide.shapes:
            if shape.has_table:
                tab=shape.table
                labels=' '.join(tab.cell(r,0).text.upper() for r in range(len(tab.rows)))
                if len(tab.columns)>=14 and len(tab.rows)>=10:
                    if 'BUDGET TOTAL' in labels:indexes[10]=i
                    elif 'REVPAR' in labels and 'BUDGET' in labels:indexes[4]=i
    needed=([4] if first else [])+([10] if second else [])
    if any(idx not in indexes for idx in needed):
        st.error('Le modèle budget doit contenir les tableaux En Suite des rubriques cochées (12 mois et total). Utilisez le modèle enregistré ou une copie personnalisée de celui-ci.');return
    table_data = {
        4:([forecast[revenue],forecast[revpar],older[revenue],older[revpar],actual[revenue],actual[revpar],diff(forecast,older),diff(forecast,actual),diff(forecast,initial)],{6,7,8},forecast),
        10:([proposed['Taux d’occupation'],proposed['Prix moyen TTC'],proposed[revpar],proposed[revenue],proposed['CA total avec extras et taxes'],actual[revenue],forecast[revenue],diff(proposed,actual),diff(proposed,forecast)],{0,7,8},proposed)}
    selected = ([4] if first else [])+([10] if second else [])
    sections=[]
    for idx in selected:
        slide=deck.slides[indexes[idx]]
        tab=next(s.table for s in slide.shapes if s.has_table)
        data,perc,block=table_data[idx]
        for c,month in enumerate(block['mois'],1):tab.cell(0,c).text=str(month)
        for r,values in enumerate(data):
            for c,val in enumerate(values,1):
                cell=tab.cell(r+1,c);cell.text=number(val,r in perc)
                cell.text_frame.paragraphs[0].font.size=Pt(8)
        for shape in slide.shapes:
            if shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    for run in p.runs:
                        old=run.text
                        for original in range(2024,2028):
                            old=old.replace(str(original),f'@{original-2024}@')
                        for offset in range(4):old=old.replace(f'@{offset}@',str(year-3+offset))
                        run.text=old
        for r in range(1,tab.rows.__len__()):
            label=tab.cell(r,0).text
            import re
            tab.cell(r,0).text=re.sub(r'202[4-7]', lambda m:str(int(m[0])+year-2027),label)
        label='Atterrissage' if idx==4 else 'Budget proposé'
        sections.append((label,hotel+' · CA hébergement TTC : '+number(block[revenue][-1])+' €'))
        for shape in slide.shapes:
            if shape.has_text_frame and 'En Suite.' in shape.text:shape.text=hotel+' · '+str(year if idx==10 else year-1)
        if analyse:
            box=slide.shapes.add_textbox(int(deck.slide_width*.05),int(deck.slide_height*.91),int(deck.slide_width*.88),int(deck.slide_height*.04))
            box.text_frame.text=sections[-1][1]
            box.text_frame.paragraphs[0].font.size=Pt(10)
    clear_slides(deck,[indexes[i] for i in selected])
    output(deck,hotel+' — Budget '+str(year),sections,notes,word,docmodel)

def bilan():
    files=st.file_uploader('Exports activité, segmentation et typologie',type='xlsx',accept_multiple_files=True)
    pptmodel,docmodel=model_input('bilan')
    if not files:return
    tables={}
    for file in files:
        rows=read(file);key=rows[0][0]
        if key in tables:
            st.error('Deux exports ont la même structure. Fournissez un export consolidé par rubrique pour la période.');return
        tables[key]=(rows[0],rows[1:])
    if 'N' not in tables:
        st.info('Ajoutez l’export mensuel d’activité.');return
    head,rows=tables['N'];tot=next(dict(zip(head,r)) for r in rows if r[0]=='Total')
    dates=[r[0] for r in rows if isinstance(r[0],datetime)]
    hotel=st.text_input('Nom de l’hôtel et ville')
    months=sorted({(d.year,d.month) for d in dates})
    periodicity=st.radio('Périodicité',['Mensuel','Trimestriel'],index=int(len(months)>1),horizontal=True)
    if periodicity=='Trimestriel' and (len(months)!=3 or len({(y,(m-1)//3) for y,m in months})!=1):
        st.warning('Le trimestre nécessite un export consolidé couvrant ses trois mois.');return
    if periodicity=='Mensuel' and len(months)>1:
        st.warning('L’export couvre plusieurs mois. Sélectionnez une période compatible.');return
    default_period=('T'+str((dates[0].month-1)//3+1)+' '+str(dates[0].year)) if periodicity=='Trimestriel' else (dates[0].strftime('%m/%Y') if dates else '')
    per=st.text_input('Période',default_period)
    st.metric('CA hébergement TTC',number(tot['N CA TTC'])+' €')
    rm=st.text_input('Revenue Manager','Camille Guedo')
    st.subheader('Rubriques du rapport')
    choices={}
    for name,key in [('Chiffre d’affaires',None),('Volume et occupation',None),('Clientèle','Segmentation 2'),('Typologie des chambres','Categ. chambre'),('Stratégie et actions RM',None)]:
        available=not key or key in tables
        choices[name]=st.checkbox(name,value=available,disabled=not available)
    st.subheader('Comparaisons fiables à N−1')
    refs={}
    for key,label,default in [('CA TTC','CA hébergement',True),('RN','Nuitées',True),('TO','Occupation',False),('PM','Prix moyen',False)]:
        enabled=tot.get('N-1 '+key) is not None
        refs[key]=st.checkbox(label,value=default and enabled,disabled=not enabled,key='ref_'+key)
    for code,label in [('Segmentation 2','Clientèle'),('Categ. chambre','Typologie')]:
        enabled=code in tables and 'N-1 RN' in tables[code][0]
        refs[code]=st.checkbox(label+' · nuitées N−1',False,disabled=not enabled)
    analyse=st.checkbox('Ajouter une phrase d’analyse par slide',True)
    word=st.checkbox('Ajouter une synthèse propriétaire',True)
    st.text_area('Notes de pilotage internes (exclues des exports)')
    strategy=actions=''
    if choices['Stratégie et actions RM']:
        strategy=st.text_area('Stratégie générale à partager avec le propriétaire')
        actions=st.text_area('Actions du mois à partager avec le propriétaire',help='Une situation et la réponse apportée. Gardez les seuils et restrictions dans les notes internes.')
    notes=st.text_area('Contexte à partager avec le propriétaire (facultatif)')
    if not hotel or not any(choices.values()) or not st.button('Générer la présentation'):return
    sections=[];texts=[];indices=[]
    def add(idx,label,body,insight=''):
        if not choices[label]:return
        sections.append((label,body+('\n'+insight if analyse and insight else '')))
        texts.append((body,insight if analyse else ''));indices.append(idx)
    def delta(k,unit):
        if not refs[k]:return ''
        dif=tot['N '+k]-tot['N-1 '+k]
        return ' · '+('+' if dif>=0 else '')+number(dif,k=='TO').replace(' %','')+unit+' sur un an'
    add(0,'Chiffre d’affaires',number(tot['N CA TTC'])+' € TTC'+delta('CA TTC',' €'),'Le CA hébergement atteint '+number(tot['N CA TTC'])+' € TTC sur la période.')
    add(1,'Volume et occupation',str(tot['N RN'])+' nuitées'+delta('RN',' nuitées')+'\nOccupation : '+number(tot['N TO'],True)+delta('TO',' pts')+'\nPrix moyen : '+number(tot['N PM'])+' €'+delta('PM',' €'),'En moyenne, '+number(tot['N TO'],True)+' des chambres disponibles ont été vendues.')
    for idx,key,name in [(2,'Segmentation 2','Clientèle'),(3,'Categ. chambre','Typologie des chambres')]:
        if not choices[name]:continue
        h,rows=tables[key];parts=[];volumes=[]
        for row in rows:
            rec=dict(zip(h,row));current=rec.get('N RN') or 0
            if row[0]=='Total' or not (current or (refs[key] and rec.get('N-1 RN'))):continue
            category=str(row[0] or 'Non renseigné');volumes.append((current,category))
            line=category+' · '+str(current)+' nuitées'
            if idx==3:line+=' · '+number(rec.get('N PM'))+' €'
            if refs[key]:line+=' · N−1 : '+str(rec.get('N-1 RN') or 0)
            parts.append(line)
        maximum=max(volumes,default=(0,''))
        add(idx,name,'\n'.join(parts),f'{maximum[1]} représente {maximum[0]} nuitées.' if maximum[1] else '')
    add(4,'Stratégie et actions RM','\n'.join(x for x in (strategy,actions,notes) if x))
    deck=Presentation(pptmodel)
    if not len(deck.slides):
        st.error('Le modèle PowerPoint doit contenir au moins une slide de référence.');return
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.dml.color import RGBColor
    from copy import deepcopy
    # Keep model masters, backgrounds and decorative shapes, replacing sample business content.
    originals=list(deck.slides)
    for pos,(label,_) in enumerate(sections):
        idx=indices[pos];src=originals[min(idx,len(originals)-1)]
        slide=deck.slides.add_slide(src.slide_layout)
        for shape in list(slide.shapes):
            e=shape._element;e.getparent().remove(e)
        if src.background._element.bg is not None:
            background=deepcopy(src.background._element.bg)
            for el in background.iter():
                for attr in [qn('r:embed'),qn('r:link')]:
                    rid=el.get(attr)
                    if rid:
                        rel=src.part.rels[rid]
                        target=rel.target_ref if rel.is_external else rel.target_part
                        el.set(attr,slide.part.relate_to(target,rel.reltype,rel.is_external))
            slide._element.cSld.insert(0,background)
        samples=[x for x in src.shapes if x.has_text_frame and x.text.strip()]
        for shape in src.shapes:
            if shape.shape_type==MSO_SHAPE_TYPE.AUTO_SHAPE and not shape.text:
                slide.shapes._spTree.insert_element_before(deepcopy(shape._element),'p:extLst')
        def write(txt,x,y,w,h,size,sample=0,bold=False):
            shape=slide.shapes.add_textbox(int(deck.slide_width*x),int(deck.slide_height*y),int(deck.slide_width*w),int(deck.slide_height*h))
            shape.text_frame.word_wrap=True;shape.text=txt
            for para in shape.text_frame.paragraphs:
                if samples:
                    ref=samples[min(sample,len(samples)-1)].text_frame.paragraphs[0].font
                    if ref.name:para.font.name=ref.name
                    if ref.color.type is not None and str(ref.color.type).startswith('RGB'):para.font.color.rgb=ref.color.rgb
                para.font.bold=bold;para.font.size=Pt(size)
        body,insight=texts[pos]
        write(hotel,.045,.02,.9,.09,21,0,True);write(label,.045,.13,.91,.11,30,1,True)
        write(body,.05,.27,.9,.49,18 if len(body)<270 else 13,5)
        if idx==1 and dates:
            activity=[dict(zip(head,r)) for r in tables['N'][1] if isinstance(r[0],datetime)]
            counts={}
            for rec in activity:
                day=rec['N'];label=day.strftime('%m/%Y' if periodicity=='Trimestriel' else '%d/%m')
                counts[label]=counts.get(label,0)+(rec['N RN'] or 0)
            data=CategoryChartData();data.categories=list(counts);data.add_series('Nuitées',list(counts.values()))
            slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,int(deck.slide_width*.05),int(deck.slide_height*.49),int(deck.slide_width*.88),int(deck.slide_height*.29),data)
        if idx==2:
            records=[r for r in tables['Segmentation 2'][1] if r[0]!='Total' and r[tables['Segmentation 2'][0].index('N RN')]]
            if records:
                data=CategoryChartData();data.categories=[str(r[0] or 'Non renseigné') for r in records];data.add_series('Nuitées',[r[tables['Segmentation 2'][0].index('N RN')] for r in records])
                slide.shapes.add_chart(XL_CHART_TYPE.PIE,int(deck.slide_width*.60),int(deck.slide_height*.29),int(deck.slide_width*.34),int(deck.slide_height*.46),data)
        write(insight,.05,.79,.9,.10,15)
        write(per+' · '+rm,.05,.92,.9,.06,11,4)
    for idx in reversed(range(len(originals))):
        elem=deck.slides._sldIdLst[idx];deck.part.drop_rel(elem.rId);deck.slides._sldIdLst.remove(elem)
    output(deck,hotel+' — '+per,sections,notes,word,docmodel)

if __name__=='__main__':
    st.set_page_config(page_title='Reporting propriétaires')
    st.title('Reporting propriétaires')
    mode=st.radio('Objectif',['Présenter les résultats','Faire valider un budget'])
    try:
        if mode=='Présenter les résultats':bilan()
        else:budget()
    except (BadZipFile,ValueError,TypeError,KeyError,StopIteration,IndexError) as err:
        st.error('Vérifiez que le classeur reprend la structure de l’exemple. Champ concerné : '+str(err))
