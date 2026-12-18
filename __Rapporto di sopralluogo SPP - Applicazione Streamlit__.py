# Rapporto di sopralluogo SPP - Mod. 77 Rev. 06 del 19.06.26
# Avvio: python -m pip install streamlit python-docx; streamlit run rapporto_sopralluogo_app.py
import streamlit as st
import json, io, zipfile
from datetime import date
from docx import Document
from docx.shared import Pt

SEZIONI = [{'name': 'DOCUMENTO DI VALUTAZIONE DEI RISCHI (PSC, DS, DUVRI, POS)', 'items': ['ELABORAZIONE E NOTIFICA AGLI ENTI COMPETENTI (SE PREVISTO)', 'STATO DI AGGIORNAMENTO', 'MESSA A DISPOSIZIONE PRESSO LE AREE PREVISTE (BACHECA AZIENDALE, SALA RIUNIONI ETC.)', 'PRESA VISIONE DA PARTE DEI DIRIGENTI, PREPOSTI E LAVORATORI', 'ASSEGNAZIONE INCARICHI E NOMINE (CAPO COMMESSA AI SENSI DEL D. LGS. 272/99, CSE ETC.)']}, {'name': 'AUTORIZZAZIONI DA PARTE DEGLI ENTI ESTERNI (CP, AP, VV. F. ETC.)', 'items': ['OTTENIMENTO AUTORIZZAZIONI (SE PREVISTO)', "MESSA IN ATTO E RISPETTO DELLE PRESCRIZIONI PREVISTE DALL'AUTORIZZAZIONE"]}, {'name': 'CONSEGNA DELLA DOCUMENTAZIONE AL COMANDO NAVE/CLIENTE', 'items': ['CONSEGNA DELLA NOTA INFORMATIVA', 'CONSEGNA DEL DOCUMENTO DI SICUREZZA AI SENSI DEL D. LGS. 272/99']}, {'name': "INFORMAZIONE PER L'ACCESSO SICURO DEL PERSONALE", 'items': ['CONSEGNA DELLA NOTA INFORMATIVA', "ESECUZIONE E TRACCIABILITA' DI FASI INFORMATIVE SPECIFICHE (SE PREVISTO)"]}, {'name': 'FORMAZIONE GENERALE E SPECIFICA E ADDESTRAMENTO DEL PERSONALE', 'items': ["DICHIARAZIONI DI IDONEITA' TECNICO PROFESSIONALE", 'ATTESTAZIONI DI FORMAZIONE GENERALE', 'ATTESTAZIONI DI FORMAZIONE SPECIFICA (PREPOSTO, SPAZI CONFINATI, CARRELLI ETC.)']}, {'name': "REGOLARITA' ASSICURATIVIA, CONTRIBUTIVA E PREVIDEZIALE DEL PERSONALE", 'items': ["PRESENZA E VALIDITA' DI DOCUMENTAZIONE SPECIFICA (DURC, F24, ASSICURAZIONE ETC.)"]}, {'name': 'GESTIONE DEI DISPOSITIVI DI PROTEZIONE INDIVIDUALE', 'items': ["PRESENZA DI DPI IDONEI ALL'ATTIVITA' DA SVOLGERE", 'CORRETTO UTILIZZO', "INTEGRITA' E COMPLETEZZA", 'INFORMAZIONE, FORMAZIONE E ADDESTRAMENTO (DPI 3° CATEGORIA ETC.)']}, {'name': 'DISPOSITIVI E IMPIANTI ANTINCENDIO FISSI E PROVVISORI', 'items': ["PRESENZA E CONFORMITA' DEGLI ESTINTORI PORTATILI E BARELLABILI (POLVERE, SCHIUMA E CO2)", 'PRESENZA E FUNZIONAMENTO DEGLI IMPIANTI FISSI E/O PROVVISORI (SE PREVISTI)', 'PRESENZA DI CARTELLONISTICA DI IDENTIFICAZIONE SPECIFICA', "POZIONAMENTO CORRETTO E ACCESSIBILITA'"]}, {'name': 'IMPIANTI ELETTRICI E DI EMERGENZA PROVVISORI', 'items': ['LIMITAZIONI DI ACCESSO AI QUADRI E ALLE CENTRALINE (PRESENZA LUCCHETTI ETC.)', 'PRESENZA DI PROTEZIONI MAGNETOTERMICHE E ISOLANTI', 'PRESENZA E FUNZIONAMENTO DELLE LUMINARIE', 'PRESENZA E FUNZIONAMENTO DELLE STAZIONI ILLUMINANTI DI EMERGENZA', "INTEGRITA' DEI CAVI E CORRETTO POSIZIONAMENTO/RASSETTO", 'PRESENZA DI CARTELLONISTICA DI IDENTIFICAZIONE SPECIFICA']}, {'name': 'MACCHINARI E MEZZI OPERATIVI', 'items': ["PRESENZA DI MARCHI E/O CERTIFICAZIONI DI CONFORMITA' ce", "INTEGRITA'", 'CORRETTO FUNZIONAMENTO', 'PRESENZA E CORRETTO UTILIZZO DEI SISTEMI E DEI DISPOSITIVI DI protezione (SE PREVISTI)', 'PRESENZA e FUNZIONAMENTO dei sistemi di ASPIRAZIONE e filtraggio connessi (se previsti)']}, {'name': 'ALTRI IMPIANTI PROVVISORI', 'items': ['PRESENZA DI VALVOLE DI INNESTO RAPIDO ANTI RITORNO DI FIAMMA (IMPIANTI OSSIACETILENICI)', 'PRESENZA E AGGIORNAMENTO DEL TAG DI CONTROLLO (IMPIANTI OSSIACETILENICI)', 'PRESENZA E FUNZIONAMENTO DI SISTEMI DI EMERGENZA/ANTINCENDIO (IMPIANTI OSSIACETILENICI)', 'PRESENZA E FUNZIONAMENTO DI SISTEMI ANTI RILASCIO ACCIDENTALE (IMPIANTI ARIA/IDRAULICI)', "INTEGRITA' DELLE MANICHETTE E CORRETTO POSIZIONAMENTO/RASSETTO", 'PRESENZA DI CARTELLONISTICA DI IDENTIFICAZIONE SPECIFICA']}, {'name': 'PONTEGGI E OPERE DI DIFESA ANTICADUTA', 'items': ['ELABORAZIONE E COSEGNA DEL PIMUS', 'ELABORAZIONE DELLA RELAZIONE TECNICA (PER PONTEGGI SPECIALI)', 'STATO DI AGGIORNAMENTO', 'PRESA VISIONE DA PARTE DEI DIRIGENTI, PREPOSTI E LAVORATORI', 'PRESENZA E AGGIORNAMENTO DEL TAG DI CONTROLLO', "integrita' delle strutture e presenza dei sistemi di difesa"]}, {'name': 'DISPOSITIVI ED ACCESSORI DI SOLLEVAMENTO', 'items': ['CORRETTA IDENTIFICAZIONE', 'CORRETTO USO', 'STATO E LOGORIO', 'RISPETTO DEL SISTEMA DI "CODICE COLORE"']}, {'name': 'GESTIONE DELLE EMERGENZE', 'items': ["PRESENZA DI PROCEDURE SPECIFICHE ALL'INTERNO DEL DOCUMENTO DI VALUTAZIONE DEI RISCHI", 'ESECUZIONE DI PROVE DI EVACUZIONE, RECUPERO, ANTINCENDIO, PRIMO SOCCORSO ETC.', "PRESENZA E VALIDITA' DELLA CASSETTA MEDICINALI", 'PRESENZA E FUNZIONAMENTO DI SISTEMI DI EMERGENZA NAVE (COMUNICATO DAL COMANDANTE)', 'PRESENZA E FUNZIONAMENTO DI SISTEMI DI ALLARME GENERALE PROVVISORI (SE PREVISTI)', 'PRESENZA E FUNZIONAMENTO DI SISTEMI DI COMUNICAZIONE PROVVISORI (SE PREVISTI)', 'PRESENZA E FUNZIONAMENTO DI SISTEMI DI ALLARME ANTINCENDIO PROVVISORI (SE PREVISTI)', 'PRESENZA DI SISTEMI DI SBLOCCO AUTOMATICO DEI SISTEMI DI CONTROLLO ACCESSI', 'PRESENZA E FUNZIONAMENTO DEL SISTEMA DI CONTROLLO E CONTEGGIO DEL PERSONALE', 'PRESENZA DI CARTELLONISTICA DI IDENTIFICAZIONE SPECIFICA', 'PRESENZA, FUNZIONAMENTO E MESSA A DISPOSIZIONE DI RADIO VHF O ALTRI SISTEMI', 'PRESENZA E AGGIORNAMENTO DELLA RUBRICA DI EMERGENZA']}, {'name': 'PROCEDURE DI GESTIONE DEGLI ASPETTI DI SALUTE E SICUREZZA SUL LAVORO', 'items': ["GESTIONE DELLE ATTIVITA' MECCANICHE", "GESTIONE DELLE ATTIVITA' IDRAULICHE", "GESTIONE DELLE ATTIVITA' ELETTRICHE ED ELETTRONICHE", "GESTIONE DELLE ATTIVITA' CON USO DI FONTI TERMICHE (CARPENTERIA, SALDATURA ETC.)", "GESTIONE DELLE ATTIVITA' ALL'INTERNO DI SPAZI ANGUSTI E/O CONFINATI", "GESTIONE DELLE ATTIVITA' IN QUOTA (PONTEGGI, OPERE DI DIFESA ETC.)", "GESTIONE DELLE ATTIVITA' DI BONIFICA DI SOSTANZE/MATERIALI PERICOLOSI (AMIANTO, FAV ETC.)", "GESTIONE DELLE ATTIVITA' DI LAVAGGIO AD ALTA O ALTISSIMA PRESSIONE", "GESTIONE DELLE ATTIVITA' DI SABBIATURA", "GESTIONE DELLE ATTIVITA' DI PITTURAZIONE A RULLO E AD AIR LESS", "GESTIONE DELLE ATTIVITA' DI LAVORAZIONE DEL LEGNO E/O DELLA VETRORESINA", "GESTIONE DELLE ATTIVITA' DI MOVIMENTAZIONE E SOLLEVAMENTO", "GESTIONE DELLE ATTIVITA' DI CONTROLLO NON DISTRUTTIVO"]}, {'name': 'GESTIONE DEGLI ASPETTI DI SECURITY', 'items': ['EMISSIONE DEI TESSIRINI DI IDENTIFICAZIONE', 'RISPETTO DELLE PROCEDURE DI VIGILANZA E CONTROLLO ACCESSI DEI VEICOLI E DEI PEDONI', 'PRESENZA E FUNZIONAMENTO DEI SISTEMI DI VIDEO SORVEGLIANZA', 'GESTIONE DEI REGISTRI DEI VISITATORI', 'PRESENZA E FUNZIONAMENTO DEI SISTEMI DI CONTROLLO ACCESSI (TORNELLI, TIMBRATIRCI ETC.)']}, {'name': 'GESTIONE DEGLI ASPETTI AMBIENTALI', 'items': ['ELABORAZIONE E AGGIORNAMENTO DELLA VALUTAZIONE DEGLI ASPETTI AMBIETALI APPLICABILI', 'CONFEZIONAMENTO, IDENTIFICAZIONE, STOCCAGGIO PROVVISORIO E SMALTIMENTO DEI RIFIUTI', 'PRODUZIONE DI RUMORE E DI VIBRAZIONI', 'EMISSIONI IN ATMOSFERA (ODORE INCLUSO) E POLVERI', 'GESTIONE DEGLI SCARICHI IDRICI', 'FLORA E FAUNA MARINE, AMBIENTE MARINO, HABITAT E DISTURBO DEI FONDALI', 'UTILIZZO E GESTIONE DI SOSTANZE LESIVE PER L’OZONO', "CONSUMO DI CARBURANTE, ELETTRICITÀ' ED ACQUA", 'UTILIZZO E GESTIONE DI SOSTANZE PERICOLOSE', 'TRAFFICO INDOTTO', 'RADIAZIONI IONIZZANTI E NON IONIZZANTI', 'EMISSIONI LUMINOSE', 'ALTERAZIONE DEL PAESAGGIO', 'GESTIONE E TRATTAMENTO ACQUE DI PRIMA PIOGGIA']}, {'name': 'GESTIONE DEL PERSONALE', 'items': ['ATTEGGIAMENTI OFFENSIVI E MALEDUCATI ADOTTATI', "APPARENTE STATO DI NON IDONEITA' PSICOFISICA ACCERTATA", 'ATTI DI VANDALISMO ACCERTATI', "RISPETTO DELL'ORARIO DI LAVORO E DELLE ISTRUZIONI ORGANIZZATIVE"]}, {'name': "GESTIONE DELL'AREA DI LAVORO", 'items': ['RISPETTO DEI DIVIETI E/O OBBLIGHI PREVISTI NELLE AREE DI LAVORO (DIVIETO DI FUMO ETC.)', "PRESENZA E IDONEITA' DELLA SEGNALETICA DI SICUREZZA E DI EMERGENZA", 'CORRETTO STATO DI RASSETO E PULIZIA', "IDONEITA' DELLE CONDIZIONI AMBIENTALI (CONDIZIONI CLIMATICHE, TEMPERATURA, UMIDITA' ETC.)", "DANNEGGIAMENTI RISCONTRATI SU BENI DI PROPRIETA'"]}, {'name': "COORDINAMENTO, SORVEGLIANZA E CONTROLLO DELLE ATTIVITA'", 'items': ['ESECUZIONE DELLA SORVEGLIANZA E DEL CONTROLLO DA PARTE DEL DIRIGENTE', 'ESECUZIONE DELLA SORVEGLIANZA E DEL CONTROLLO DA PARTE DEL PREPOSTO', 'PARTECIPAZIONE DEL PERSONALE RESPONSABILE ALLA RIUNIONE DI COORDINAMENTO', "REDAZIONE E APPROVAZIONE DEI PERMESSI DI LAVORO PER LE SPECIFICHE ATTIVITA'", 'REDAZIONE DEL VERBALE DI RIUNIONE DI COORDINAMENTO E INVIO AL SOGGETTI RESPONSABILI', 'ESECUZIONE E REGISTRAZIONE DEI TOOL BOX TALK', "CORRETTA VALUTAZIONE E GESTIONE DELLE INTERFERENZE TRA ATTIVITA'", 'REDAZIONE E FIRMA DEI VERBALI DI SOPRALLUOGO (IN CASO DI DUVRI E PSC)']}]
st.set_page_config(page_title="Rapporto sopralluogo SPP", layout="wide")
st.title("Rapporto di sopralluogo | SPP")
st.caption("Mod. 77 Rev. 06 del 19.06.26 · Checklist fedele al modello originale")

if 'data' not in st.session_state:
 st.session_state.data = {}
D = st.session_state.data

def field(label, key, value=''):
 return st.text_input(label, value=D.get(key,value), key='input_'+key, on_change=lambda: D.update({key:st.session_state['input_'+key]}))
def area(label,key):
 return st.text_area(label,value=D.get(key,''),key='input_'+key,on_change=lambda:D.update({key:st.session_state['input_'+key]}))
def select(label,key,opts):
 return st.selectbox(label,opts,index=opts.index(D.get(key,opts[0])) if D.get(key,opts[0]) in opts else 0,key='input_'+key,on_change=lambda:D.update({key:st.session_state['input_'+key]}))

with st.sidebar:
 st.header('Archivio e ripristino')
 uploaded=st.file_uploader('Carica rapporto salvato (.json)',type=['json'])
 if uploaded and st.button('Ripristina dati'):
  try:
   obj=json.load(uploaded)
   if not isinstance(obj,dict): raise ValueError('Formato non valido')
   st.session_state.data=obj
   for k in list(st.session_state):
    if k.startswith('input_'): del st.session_state[k]
   st.rerun()
  except Exception as e: st.error(str(e))
 st.download_button('Salva dati del rapporto (JSON)',json.dumps(D,ensure_ascii=False,indent=2).encode('utf-8'),file_name='sopralluogo_dati.json',mime='application/json')
 st.info('I dati restano nella sessione del browser finché non li esporti. Per conservarli, usa Salva dati del rapporto.')

p1,p2,p3=st.tabs(['1 · Anagrafica','2 · Checklist','3 · Chiusura e rapporto'])
with p1:
 a,b,c=st.columns(3)
 with a: field('N. rapporto','numero');field('Data (GG/MM/AAAA)','data',date.today().strftime('%d/%m/%Y'))
 with b: field('Esecutore (nome e cognome)','esecutore')
 with c: select('Ambito','ambito',['CANTIERE TEMPORANEO','UFFICI E OFFICINE'])
 if D.get('ambito','CANTIERE TEMPORANEO')=='CANTIERE TEMPORANEO':
  select('Tipo di cantiere','tipo_cantiere',['NAVALE','TERRESTRE'])
  field('Identificativo cantiere / nave / commessa','identificativo')
  st.subheader('Funzioni previste dal modello')
  for i,n in enumerate(['DIRETTORE TECNICO (d. lgs. 272/99)','COORDINATORE DEI LAVORI (d. lgs. 272/99)','Direttore dei lavori (d. lgs. 81/08)','responsabile dei lavori (d. lgs. 81/08)','Cse (d. lgs. 81/08)','Csp (d. lgs. 81/08)']):
   x,y=st.columns([1,2]);
   with x: select(n,'funzione_'+str(i),['N. A.','SI','NO'])
   with y: field('Nome e cognome: '+n,'funzione_nome_'+str(i))
 else:
  field('Identificativo ufficio/officina','ufficio');field('Dirigente (nome e cognome)','dirigente')
 area('Preposti interni (nome e cognome, uno per riga)','preposti')
 area('Società esterne: ragione sociale e preposti (una per riga)','societa')
 area('Aree di lavoro','aree')
with p2:
 st.info('Ogni controllo mantiene la formulazione originale. Nessuna risposta viene impostata automaticamente come OK.')
 tot=sum(len(s['items']) for s in SEZIONI)
 completed=sum(D.get('esito_'+str(i)+'_'+str(j),'') in ('OK','NO OK','N. A.') for i,s in enumerate(SEZIONI) for j,_ in enumerate(s['items']))
 st.progress(completed/tot if tot else 0,text=f'{completed} / {tot} controlli compilati')
 for i,s in enumerate(SEZIONI):
  with st.expander(f"{i+1}. {s['name']} ({len(s['items'])} controlli)"):
   for j,q in enumerate(s['items']):
    prefix=f'{i}_{j}'
    st.markdown(f'**{j+1}. {q}**')
    select('Esito', 'esito_'+prefix,['Da verificare','OK','NO OK','N. A.'])
    x,y=st.columns(2)
    with x: area('Anomalie','anomalia_'+prefix)
    with y: area('Azioni correttive','azione_'+prefix)
    st.divider()
with p3:
 st.subheader('Provvedimenti disciplinari e/o sanzioni amministrative')
 area('Preposti interni (nome e cognome)','disc_preposti')
 area('Lavoratori (nome e cognome)','disc_lavoratori')
 area('Società esterne: ragione sociale, preposti, lavoratori','disc_esterne')
 area('Altre osservazioni / disposizioni / richiami / segnalazioni','altre')
 st.subheader('Osservazioni dei responsabili')
 area('Responsabile del Servizio di Prevenzione e Protezione','rspp')
 area('Coordinatore dei lavori / Direttore tecnico (se previsto)','coord')
 st.subheader('Firme (nominativi, da sottoscrivere sul documento)')
 for label,key in [('Esecutore','firma_esecutore'),('Direzione QHSSE','firma_qhsse'),('Responsabile SPP','firma_rspp'),('Coordinatore dei lavori ex art. 38 D.Lgs. 272/99 / responsabile dei lavori','firma_coord'),('Project manager / coordinatore di produzione (dirigente di funzione)','firma_pm'),('Dirigente delegato ex art. 16 D.Lgs. 81/08','firma_delegato'),('Amministratore delegato area tecnica-operativa','firma_ad')]: field(label,key)

def make_doc():
 doc=Document(); sec=doc.sections[0]; sec.header.paragraphs[0].text='SERVIZIO DI PREVENZIONE E PROTEZIONE'
 doc.add_heading('RAPPORTO DI SOPRALLUOGO',0)
 doc.add_paragraph('Mod. 77 Rev. 06 del 19.06.26 | Trasposizione digitale')
 def line(label,key): doc.add_paragraph(label+': '+str(D.get(key,'')))
 for label,key in [('N. rapporto','numero'),('Data','data'),('Esecutore','esecutore'),('Ambito','ambito'),('Tipo cantiere','tipo_cantiere'),('Identificativo cantiere/nave','identificativo'),('Identificativo ufficio/officina','ufficio'),('Dirigente','dirigente'),('Preposti interni','preposti'),('Società esterne e preposti','societa'),('Aree di lavoro','aree')]:line(label,key)
 if D.get('ambito','CANTIERE TEMPORANEO')=='CANTIERE TEMPORANEO':
  doc.add_heading('Funzioni',level=1)
  for i,n in enumerate(['DIRETTORE TECNICO (d. lgs. 272/99)','COORDINATORE DEI LAVORI (d. lgs. 272/99)','Direttore dei lavori (d. lgs. 81/08)','responsabile dei lavori (d. lgs. 81/08)','Cse (d. lgs. 81/08)','Csp (d. lgs. 81/08)']):
   doc.add_paragraph(f"{n}: {D.get('funzione_'+str(i),'N. A.')} | {D.get('funzione_nome_'+str(i),'')}")
 doc.add_heading('Controlli',level=1)
 for i,s in enumerate(SEZIONI):
  doc.add_heading(s['name'],level=2)
  t=doc.add_table(rows=1,cols=4);t.style='Table Grid'
  for c,h in zip(t.rows[0].cells,['Tipo di controllo','Esito','Anomalie','Azioni correttive']):c.text=h
  for j,q in enumerate(s['items']):
   p=f'{i}_{j}';cells=t.add_row().cells
   for c,v in zip(cells,[q,D.get('esito_'+p,'Da verificare'),D.get('anomalia_'+p,''),D.get('azione_'+p,'')]):c.text=v
 doc.add_heading('Provvedimenti disciplinari e/o sanzioni amministrative',level=1)
 for label,key in [('Preposti interni','disc_preposti'),('Lavoratori','disc_lavoratori'),('Società esterne','disc_esterne'),('Altre osservazioni/disposizioni/richiami/segnalazioni','altre'),('Osservazioni RSPP','rspp'),('Osservazioni coordinatore dei lavori/direttore tecnico','coord')]:line(label,key)
 doc.add_heading('Firme',level=1)
 for label,key in [('Esecutore','firma_esecutore'),('Direzione QHSSE','firma_qhsse'),('Responsabile SPP','firma_rspp'),('Coordinatore dei lavori / responsabile dei lavori','firma_coord'),('Project manager / coordinatore di produzione','firma_pm'),('Dirigente delegato','firma_delegato'),('Amministratore delegato area tecnica-operativa','firma_ad')]:
  line(label,key);doc.add_paragraph('Firma: _____________________________________')
 out=io.BytesIO();doc.save(out);return out.getvalue()
with p3:
 st.download_button('Genera rapporto Word (.docx)',make_doc(),file_name='Rapporto_sopralluogo_SPP.docx',mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document')
 st.caption('Le firme sono predisposte per la sottoscrizione; non sono firme elettroniche.')
