from io import BytesIO
from pathlib import Path
from datetime import datetime
import streamlit as st
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Pt
from docx import Document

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

def output(deck, title, sections, notes, word):
    st.download_button('Télécharger le PowerPoint', binary(deck), 'Presentation.pptx')
    if word:
        doc = Document()
        doc.add_heading(title, 0)
        for label, body in sections:
            doc.add_heading(label, 2)
            doc.add_paragraph(body)
        doc.add_heading('Notes du manager', 2)
        doc.add_paragraph(notes)
        st.download_button('Télécharger la synthèse Word', binary(doc), 'Synthese.docx')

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
    word = st.checkbox('Ajouter une synthèse propriétaire')
    notes = st.text_area('Contexte du manager')
    if not (first or second) or not st.button('Générer la présentation'):return
    def diff(a,b):
        return [v/u-1 if u else None for v,u in zip(a[revenue],b[revenue])]
    deck = Presentation(Path(__file__).parent/'modeles/budget.pptx')
    table_data = {
        4:([forecast[revenue],forecast[revpar],older[revenue],older[revpar],actual[revenue],actual[revpar],diff(forecast,older),diff(forecast,actual),diff(forecast,initial)],{6,7,8},forecast),
        10:([proposed['Taux d’occupation'],proposed['Prix moyen TTC'],proposed[revpar],proposed[revenue],proposed['CA total avec extras et taxes'],actual[revenue],forecast[revenue],diff(proposed,actual),diff(proposed,forecast)],{0,7,8},proposed)}
    selected = ([4] if first else [])+([10] if second else [])
    sections=[]
    for idx in selected:
        slide=deck.slides[idx]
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
    ids=deck.slides._sldIdLst
    for idx in reversed(range(len(deck.slides))):
        if idx not in selected:
            elem=ids[idx];deck.part.drop_rel(elem.rId);ids.remove(elem)
    output(deck,hotel+' — Budget '+str(year),sections,notes,word)

def bilan():
    files=st.file_uploader('Exports activité, segmentation et typologie',type='xlsx',accept_multiple_files=True)
    if not files:return
    tables={}
    for file in files:
        rows=read(file);tables[rows[0][0]]=(rows[0],rows[1:])
    if 'N' not in tables:
        st.info('Ajoutez l’export mensuel d’activité.');return
    head,rows=tables['N'];tot=next(dict(zip(head,r)) for r in rows if r[0]=='Total')
    dates=[r[0] for r in rows if isinstance(r[0],datetime)]
    hotel=st.text_input('Nom de l’hôtel et ville')
    per=st.text_input('Période',dates[0].strftime('%m/%Y') if dates else '')
    st.metric('CA hébergement TTC',number(tot['N CA TTC'])+' €')
    compare=st.checkbox('Comparer les nuitées et le CA à N−1',True)
    word=st.checkbox('Ajouter une synthèse propriétaire',True)
    actions=st.text_area('Stratégie et actions validées pour le propriétaire')
    notes=st.text_area('Notes du manager')
    if not hotel or not st.button('Générer la présentation'):return
    sections=[('Chiffre d’affaires hébergement',number(tot['N CA TTC'])+' € TTC'),('Volume et occupation',str(tot['N RN'])+' nuitées · '+number(tot['N TO'],True)+' d’occupation · prix moyen '+number(tot['N PM'])+' €')]
    if compare:
        for i,k in enumerate(['CA TTC','RN']):
            a,b=sections[i];sections[i]=(a,b+'\nÉcart sur un an : '+number(tot['N '+k]-tot['N-1 '+k])+(' €' if i==0 else ' nuitées'))
    for key,name in [('Segmentation 2','Clientèle'),('Categ. chambre','Typologie de chambres')]:
        if key not in tables:continue
        h,rows=tables[key];parts=[]
        for row in rows:
            rec=dict(zip(h,row))
            if row[0]!='Total' and rec.get('N RN'):
                parts.append(str(row[0] or 'Non renseigné')+' · '+str(rec['N RN'])+' nuitées'+(' · '+number(rec['N PM'])+' €' if key=='Categ. chambre' else ''))
        sections.append((name,'\n'.join(parts)))
    if actions:sections.append(('Stratégie et actions',actions))
    deck=Presentation()
    for title,body in sections:
        slide=deck.slides.add_slide(deck.slide_layouts[1]);slide.shapes.title.text=title
        slide.placeholders[1].text=hotel+' · '+per+'\n\n'+body
    output(deck,hotel+' — '+per,sections,notes,word)

if __name__=='__main__':
    st.set_page_config(page_title='Reporting propriétaires')
    st.title('Reporting propriétaires')
    mode=st.radio('Objectif',['Présenter les résultats','Faire valider un budget'])
    try:
        if mode=='Présenter les résultats':bilan()
        else:budget()
    except (ValueError,TypeError,KeyError,StopIteration,IndexError) as err:
        st.error('Vérifiez que le classeur reprend la structure de l’exemple. Champ concerné : '+str(err))
