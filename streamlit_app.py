from __future__ import annotations

import hashlib
import io
import json
import sqlite3
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_JUSTIFY
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

APP_VERSION = "0.1.0"
DB_PATH = Path("lex360.db")
MODULES = [
    "Visão Executiva", "Cadastro & QSA", "Linha do Tempo", "Obrigações", "Estúdio de Atos",
    "Livros Societários", "Inscrições & Licenças", "Atos Junta Comercial", "Due Diligence",
    "Filiais", "e-BEF", "Tarefas", "Cofre", "Hub & LGPD", "BI & Auditoria",
]

st.set_page_config(page_title="Lex Societário 360º", page_icon="⚖️", layout="wide")
st.markdown("""
<style>
:root{--bordo:#6A1040;--azul:#2A296C;--rosa:#EB2364;--roxo:#9525FF;--cinza:#F4F2F5}
.stApp{background:linear-gradient(145deg,#f8f7f9,#eef0f8)}
[data-testid=stSidebar]{background:linear-gradient(180deg,#2A296C,#160f38);color:white}
.lex-head{padding:24px;border-radius:20px;background:linear-gradient(120deg,#6A1040,#2A296C);color:white;margin-bottom:18px;box-shadow:0 12px 30px #2a296c33}
.lex-head h1{margin:0;font-size:2rem}.lex-head p{margin:.35rem 0 0;color:#eadce6}
.lex-card{background:white;border:1px solid #e6e1e7;border-radius:16px;padding:16px;box-shadow:0 6px 20px #2a296c12;margin-bottom:10px}
.lex-kpi{background:white;border-left:5px solid #6A1040;border-radius:14px;padding:14px;min-height:108px}.lex-kpi b{font-size:1.7rem;color:#2A296C}
.lex-risk-critico{color:#b00020;font-weight:700}.lex-risk-atencao{color:#b26a00;font-weight:700}.lex-risk-regular{color:#087f5b;font-weight:700}
.stButton>button{border-radius:10px;border:0;background:#6A1040;color:white;font-weight:700}.stButton>button:hover{background:#922765;color:white}
</style>
""", unsafe_allow_html=True)


def conn() -> sqlite3.Connection:
    c = sqlite3.connect(DB_PATH, check_same_thread=False)
    c.row_factory = sqlite3.Row
    c.executescript("""
    PRAGMA foreign_keys=ON;
    CREATE TABLE IF NOT EXISTS entities(id TEXT PRIMARY KEY, legal_name TEXT NOT NULL, trade_name TEXT, cnpj TEXT, nire TEXT, legal_nature TEXT, capital REAL, address TEXT, city TEXT, state TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS stakeholders(id TEXT PRIMARY KEY, entity_id TEXT, name TEXT, person_type TEXT, document TEXT, role TEXT, participation REAL, voting REAL, signature_rule TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS obligations(id TEXT PRIMARY KEY, entity_id TEXT, title TEXT, category TEXT, due_date TEXT, status TEXT, owner TEXT, legal_basis TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS events(id TEXT PRIMARY KEY, entity_id TEXT, event_date TEXT, event_type TEXT, title TEXT, description TEXT, source TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS tasks(id TEXT PRIMARY KEY, entity_id TEXT, title TEXT, workflow TEXT, stage TEXT, status TEXT, due_date TEXT, owner TEXT, hours REAL, created_at TEXT);
    CREATE TABLE IF NOT EXISTS documents(id TEXT PRIMARY KEY, entity_id TEXT, title TEXT, document_type TEXT, status TEXT, file_name TEXT, checksum TEXT, metadata TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS books(id TEXT PRIMARY KEY, entity_id TEXT, book_type TEXT, order_number INTEGER, mode TEXT, status TEXT, opening_date TEXT, closing_date TEXT, authentication TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS licenses(id TEXT PRIMARY KEY, entity_id TEXT, name TEXT, authority TEXT, number TEXT, due_date TEXT, status TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS branches(id TEXT PRIMARY KEY, entity_id TEXT, legal_name TEXT, cnpj TEXT, nire TEXT, city TEXT, state TEXT, status TEXT, created_at TEXT);
    CREATE TABLE IF NOT EXISTS dd_items(id TEXT PRIMARY KEY, entity_id TEXT, category TEXT, title TEXT, ai_risk TEXT, final_risk TEXT, finding TEXT, recommendation TEXT, human_review INTEGER, created_at TEXT);
    CREATE TABLE IF NOT EXISTS ebef_nodes(id TEXT PRIMARY KEY, entity_id TEXT, parent_id TEXT, name TEXT, identifier TEXT, node_type TEXT, participation REAL, country TEXT, final_beneficiary INTEGER, created_at TEXT);
    CREATE TABLE IF NOT EXISTS audit_log(id INTEGER PRIMARY KEY AUTOINCREMENT, actor TEXT, action TEXT, resource_type TEXT, resource_id TEXT, payload TEXT, created_at TEXT);
    """)
    c.commit()
    return c


def uid(prefix: str) -> str:
    return f"{prefix}_{datetime.utcnow().strftime('%Y%m%d%H%M%S%f')}"


def audit(c: sqlite3.Connection, action: str, resource_type: str, resource_id: str, payload: dict | None = None) -> None:
    c.execute("INSERT INTO audit_log(actor,action,resource_type,resource_id,payload,created_at) VALUES(?,?,?,?,?,?)", ("demo@lbca.com.br", action, resource_type, resource_id, json.dumps(payload or {}, ensure_ascii=False), datetime.utcnow().isoformat()))


def insert(table: str, values: dict) -> str:
    allowed = {"entities","stakeholders","obligations","events","tasks","documents","books","licenses","branches","dd_items","ebef_nodes"}
    if table not in allowed: raise ValueError("Tabela não autorizada")
    record = dict(values); record.setdefault("id", uid(table[:3])); record.setdefault("created_at", datetime.utcnow().isoformat())
    c=conn(); cols=",".join(record); marks=",".join("?" for _ in record)
    c.execute(f"INSERT INTO {table}({cols}) VALUES({marks})", tuple(record.values())); audit(c,"create",table,record["id"],record); c.commit(); c.close(); return record["id"]


def update(table: str, record_id: str, values: dict) -> None:
    record={k:v for k,v in values.items() if k not in {"id"}}; c=conn(); assignments=",".join(f"{k}=?" for k in record)
    c.execute(f"UPDATE {table} SET {assignments} WHERE id=?", (*record.values(),record_id)); audit(c,"update",table,record_id,record); c.commit(); c.close()


def rows(table: str, entity_id: str | None = None, order: str = "created_at DESC") -> list[dict]:
    c=conn(); q=f"SELECT * FROM {table}"; args=()
    if entity_id: q += " WHERE entity_id=?"; args=(entity_id,)
    q += f" ORDER BY {order}"; result=[dict(r) for r in c.execute(q,args).fetchall()]; c.close(); return result


def seed() -> None:
    c=conn(); count=c.execute("SELECT COUNT(*) FROM entities").fetchone()[0]; c.close()
    if count: return
    eid=insert("entities",{"legal_name":"LEX DEMONSTRAÇÃO PARTICIPAÇÕES S.A.","trade_name":"Lex Demo","cnpj":"12.345.678/0001-95","nire":"35300678901","legal_nature":"Sociedade Anônima Fechada","capital":5000000.0,"address":"Av. Paulista, 1000","city":"São Paulo","state":"SP"})
    insert("stakeholders",{"entity_id":eid,"name":"ALPHA HOLDING LTDA.","person_type":"PJ","document":"11.111.111/0001-11","role":"Acionista","participation":70.0,"voting":70.0,"signature_rule":"Representação isolada"})
    insert("stakeholders",{"entity_id":eid,"name":"BETA INVESTIMENTOS LTDA.","person_type":"PJ","document":"22.222.222/0001-22","role":"Acionista","participation":30.0,"voting":30.0,"signature_rule":"Representação conjunta"})
    for title,days,cat,basis in [("AGO anual",20,"Governança","Art. 132 da Lei 6.404/1976"),("Renovação de certidão fiscal",8,"Certidões","Política interna"),("Revisão e-BEF",55,"Cadastral","IN RFB 2.119/2022")]:
        insert("obligations",{"entity_id":eid,"title":title,"category":cat,"due_date":(date.today()+timedelta(days=days)).isoformat(),"status":"pendente","owner":"Societário","legal_basis":basis})
    insert("events",{"entity_id":eid,"event_date":date.today().isoformat(),"event_type":"Constituição","title":"Base societária criada","description":"Entidade demonstrativa inicializada.","source":"Sistema"})


def risk(due: str) -> str:
    delta=(date.fromisoformat(due)-date.today()).days
    return "critico" if delta < 0 or delta <= 7 else "atencao" if delta <= 30 else "regular"


def pdf_document(entity: dict, title: str, body: str, stakeholders: list[dict]) -> bytes:
    out=io.BytesIO(); styles=getSampleStyleSheet(); story=[]
    styles.add(ParagraphStyle(name="LegalTitle",parent=styles["Heading1"],alignment=TA_CENTER,textColor=colors.HexColor("#105264"),fontSize=14,spaceAfter=12))
    styles.add(ParagraphStyle(name="LegalBody",parent=styles["BodyText"],alignment=TA_JUSTIFY,fontSize=10,leading=16,firstLineIndent=20))
    def footer(canvas,doc):
        canvas.saveState(); canvas.setFont("Helvetica",8); canvas.drawString(20*mm,10*mm,entity["legal_name"]); canvas.drawRightString(190*mm,10*mm,f"Página {doc.page}"); canvas.restoreState()
    doc=SimpleDocTemplate(out,pagesize=A4,rightMargin=20*mm,leftMargin=25*mm,topMargin=20*mm,bottomMargin=18*mm,title=title,author="LBCA - Lex Societário 360º")
    story += [Paragraph(title.upper(),styles["LegalTitle"]),Paragraph(f"<b>{entity['legal_name']}</b><br/>CNPJ {entity.get('cnpj','')} · NIRE {entity.get('nire','')}",styles["BodyText"]),Spacer(1,10)]
    for paragraph in [x.strip() for x in body.split("\n") if x.strip()]: story += [Paragraph(paragraph,styles["LegalBody"]),Spacer(1,7)]
    if stakeholders:
        data=[["Nome","Qualificação","Participação"]]+[[s["name"],s.get("role","") or "",f"{s.get('participation',0):.2f}%"] for s in stakeholders]
        table=Table(data,repeatRows=1,colWidths=[85*mm,55*mm,30*mm]); table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#E5E5E5")),("TEXTCOLOR",(0,0),(-1,0),colors.HexColor("#105264")),("GRID",(0,0),(-1,-1),.5,colors.grey),("FONTSIZE",(0,0),(-1,-1),8),("VALIGN",(0,0),(-1,-1),"MIDDLE")]))
        story += [Spacer(1,10),table]
    story += [Spacer(1,30),Paragraph("________________________________________<br/>Representante legal",styles["BodyText"])]
    doc.build(story,onFirstPage=footer,onLaterPages=footer); return out.getvalue()


def docx_document(entity: dict, title: str, body: str) -> bytes:
    d=Document(); d.add_heading(title,0); d.add_paragraph(entity["legal_name"]); d.add_paragraph(f"CNPJ {entity.get('cnpj','')} · NIRE {entity.get('nire','')}")
    for p in [x.strip() for x in body.split("\n") if x.strip()]: d.add_paragraph(p)
    out=io.BytesIO(); d.save(out); return out.getvalue()


seed(); entities=rows("entities",order="legal_name"); labels={f"{e['legal_name']} · {e.get('cnpj','')}":e for e in entities}
selected=st.sidebar.selectbox("Sociedade ativa",list(labels)); entity=labels[selected]; eid=entity["id"]
module=st.sidebar.radio("Navegação",MODULES)
st.sidebar.caption(f"Versão {APP_VERSION} · ambiente demonstrativo")
st.markdown(f"<div class='lex-head'><h1>Lex Societário 360º</h1><p>Corporate OS · {entity['legal_name']} · Let’s shape the future</p></div>",unsafe_allow_html=True)
summary={t:rows(t,eid) for t in ["stakeholders","obligations","events","tasks","documents","books","licenses","branches","dd_items","ebef_nodes"]}

if module=="Visão Executiva":
    open_obs=[o for o in summary["obligations"] if o["status"] not in {"concluida","cumprida"}]; critical=sum(risk(o["due_date"])=="critico" for o in open_obs); attention=sum(risk(o["due_date"])=="atencao" for o in open_obs); score=max(0,100-critical*20-attention*5)
    for col,(lab,val,hint) in zip(st.columns(5),[("Conformidade",f"{score}%","Matriz legal"),("Críticos",critical,"Ação imediata"),("Atenção",attention,"Até 30 dias"),("Tarefas",len([t for t in summary['tasks'] if t['status']!='concluida']),"Fluxo"),("Documentos",len(summary['documents']),"Cofre")]): col.markdown(f"<div class='lex-kpi'>{lab}<br><b>{val}</b><br><small>{hint}</small></div>",unsafe_allow_html=True)
    st.subheader("Radar de obrigações")
    for o in sorted(summary["obligations"],key=lambda x:x["due_date"]): st.markdown(f"<div class='lex-card'><b>{o['title']}</b><br>{o['category']} · {o['due_date']} · <span class='lex-risk-{risk(o['due_date'])}'>{risk(o['due_date']).upper()}</span><br><small>{o.get('legal_basis','')}</small></div>",unsafe_allow_html=True)

elif module=="Cadastro & QSA":
    a,b=st.tabs(["Identidade","QSA"])
    with a:
        with st.form("entity"):
            c1,c2=st.columns(2); name=c1.text_input("Razão social",entity["legal_name"]); cnpj=c2.text_input("CNPJ",entity.get("cnpj","") or ""); nature=c1.text_input("Natureza jurídica",entity.get("legal_nature","") or ""); capital=c2.number_input("Capital social",0.0,value=float(entity.get("capital",0))); address=st.text_input("Endereço",entity.get("address","") or "")
            if st.form_submit_button("Salvar",type="primary"): update("entities",eid,{"legal_name":name.upper(),"cnpj":cnpj,"legal_nature":nature,"capital":capital,"address":address}); st.success("Cadastro atualizado"); st.rerun()
    with b:
        st.dataframe(pd.DataFrame(summary["stakeholders"]),use_container_width=True,hide_index=True)
        with st.form("stakeholder"):
            c1,c2,c3=st.columns(3); name=c1.text_input("Nome"); role=c2.text_input("Papel"); participation=c3.number_input("Participação %",0.0,100.0)
            if st.form_submit_button("Adicionar integrante") and name: insert("stakeholders",{"entity_id":eid,"name":name.upper(),"person_type":"PF/PJ","document":"","role":role,"participation":participation,"voting":participation,"signature_rule":""}); st.rerun()

elif module=="Linha do Tempo":
    q=st.text_input("Pesquisar evento").lower(); filtered=[e for e in summary["events"] if q in (e["title"]+e["description"]+e["event_type"]).lower()]
    for e in filtered: st.markdown(f"<div class='lex-card'><b>{e['event_date']} · {e['title']}</b><br>{e['event_type']} · {e['description']}<br><small>Fonte: {e['source']}</small></div>",unsafe_allow_html=True)

elif module=="Obrigações":
    st.dataframe(pd.DataFrame(summary["obligations"]),use_container_width=True,hide_index=True)
    with st.form("obligation"):
        c1,c2,c3=st.columns(3); title=c1.text_input("Obrigação"); category=c2.selectbox("Categoria",["Governança","Cadastral","Certidões","Tributária","Licenças"]); due=c3.date_input("Vencimento",date.today()+timedelta(days=30)); basis=st.text_input("Base legal")
        if st.form_submit_button("Criar obrigação") and title: insert("obligations",{"entity_id":eid,"title":title,"category":category,"due_date":due.isoformat(),"status":"pendente","owner":"Societário","legal_basis":basis}); st.rerun()

elif module=="Estúdio de Atos":
    kind=st.selectbox("Tipo de documento",["Ata de Assembleia Geral Ordinária","Alteração Contratual","Estatuto Social Consolidado","Deliberação de Diretoria","Procuração"]); title=st.text_input("Título",kind); body=st.text_area("Conteúdo estruturado",height=280,value="Aos dias do mês corrente, reuniram-se os acionistas da sociedade.\n\nApós exame das matérias da ordem do dia, foram aprovadas as deliberações registradas neste instrumento.")
    c1,c2=st.columns(2)
    if c1.button("Gerar PDF e registrar",use_container_width=True):
        pdf=pdf_document(entity,title,body,summary["stakeholders"]); checksum=hashlib.sha256(pdf).hexdigest(); name=f"{uid('ato')}.pdf"; did=insert("documents",{"entity_id":eid,"title":title,"document_type":kind,"status":"emitido","file_name":name,"checksum":checksum,"metadata":json.dumps({"bytes":len(pdf),"renderer":"ReportLab controlado"})}); insert("events",{"entity_id":eid,"event_date":date.today().isoformat(),"event_type":"Documento","title":f"Emissão: {title}","description":f"SHA-256 {checksum}","source":"Estúdio de Atos"}); st.download_button("Baixar PDF",pdf,name,"application/pdf",use_container_width=True)
    if c2.button("Gerar DOCX",use_container_width=True): st.download_button("Baixar DOCX",docx_document(entity,title,body),f"{uid('ato')}.docx","application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)
    st.info("Produção definitiva deve usar Gotenberg/Chromium no backend, PDF/A, fontes incorporadas, cabeçalho/rodapé independentes e validação humana antes da emissão.")

elif module=="Livros Societários":
    st.dataframe(pd.DataFrame(summary["books"]),use_container_width=True,hide_index=True)
    with st.form("book"):
        c1,c2,c3=st.columns(3); book_type=c1.selectbox("Livro",["Registro de Ações Nominativas","Transferência de Ações","Atas de Assembleia Geral","Atas do Conselho de Administração","Presença de Acionistas"]); order=c2.number_input("Ordem",1,999,1); mode=c3.selectbox("Modalidade",["Livro pleno","Livro em branco"])
        if st.form_submit_button("Instanciar livro"): insert("books",{"entity_id":eid,"book_type":book_type,"order_number":order,"mode":mode,"status":"rascunho","opening_date":date.today().isoformat(),"closing_date":"","authentication":""}); st.rerun()
    if st.button("Emitir termo de abertura demonstrativo"):
        body=f"TERMO DE ABERTURA\n\nEste livro, de ordem 1, destina-se à escrituração societária de {entity['legal_name']}, CNPJ {entity.get('cnpj','')}.\n\nDeclara-se a responsabilidade pela autenticidade e integridade das informações."; pdf=pdf_document(entity,"Termo de Abertura",body,[]); st.download_button("Baixar termo",pdf,"termo-abertura.pdf","application/pdf")

elif module=="Inscrições & Licenças":
    st.dataframe(pd.DataFrame(summary["licenses"]),use_container_width=True,hide_index=True)
    with st.form("license"):
        c1,c2,c3=st.columns(3); name=c1.text_input("Licença/inscrição"); authority=c2.text_input("Órgão"); due=c3.date_input("Validade",date.today()+timedelta(days=90))
        if st.form_submit_button("Cadastrar") and name: insert("licenses",{"entity_id":eid,"name":name,"authority":authority,"number":"","due_date":due.isoformat(),"status":"vigente"}); st.rerun()

elif module=="Atos Junta Comercial":
    acts=[e for e in summary["events"] if e["event_type"] in {"Junta Comercial","Constituição"}]; st.dataframe(pd.DataFrame(acts),use_container_width=True,hide_index=True)
    with st.form("junta"):
        title=st.text_input("Ato/protocolo"); protocol=st.text_input("Descrição e número de protocolo"); event_date=st.date_input("Data")
        if st.form_submit_button("Registrar ato") and title: insert("events",{"entity_id":eid,"event_date":event_date.isoformat(),"event_type":"Junta Comercial","title":title,"description":protocol,"source":"Junta Comercial"}); st.rerun()

elif module=="Due Diligence":
    st.warning("A classificação de IA é preliminar. O risco final exige confirmação expressa de profissional habilitado.")
    st.dataframe(pd.DataFrame(summary["dd_items"]),use_container_width=True,hide_index=True)
    with st.form("dd"):
        c1,c2=st.columns(2); category=c1.selectbox("Área",["Societário","Fiscal","Trabalhista","Contratual","Regulatório"]); title=c2.text_input("Item/documento"); finding=st.text_area("Achado"); ai=c1.selectbox("Risco sugerido pela IA",["regular","atencao","critico"]); final=c2.selectbox("Risco final humano",["pendente","regular","atencao","critico"]); review=st.checkbox("Confirmo revisão humana")
        if st.form_submit_button("Registrar análise") and title: insert("dd_items",{"entity_id":eid,"category":category,"title":title,"ai_risk":ai,"final_risk":final if review else "pendente","finding":finding,"recommendation":"","human_review":1 if review else 0}); st.rerun()

elif module=="Filiais":
    st.dataframe(pd.DataFrame(summary["branches"]),use_container_width=True,hide_index=True)
    with st.form("branch"):
        c1,c2,c3=st.columns(3); name=c1.text_input("Razão social da filial"); cnpj=c2.text_input("CNPJ"); state=c3.text_input("UF",max_chars=2)
        if st.form_submit_button("Cadastrar filial") and name: insert("branches",{"entity_id":eid,"legal_name":name.upper(),"cnpj":cnpj,"nire":"","city":"","state":state.upper(),"status":"ativa"}); st.rerun()

elif module=="e-BEF":
    st.dataframe(pd.DataFrame(summary["ebef_nodes"]),use_container_width=True,hide_index=True)
    with st.form("ebef"):
        c1,c2,c3=st.columns(3); name=c1.text_input("Pessoa/entidade"); identifier=c2.text_input("Identificador"); participation=c3.number_input("Participação %",0.0,100.0); node_type=c1.selectbox("Tipo",["Pessoa jurídica","Pessoa natural","Veículo estrangeiro"]); country=c2.text_input("País","Brasil"); final=c3.checkbox("Beneficiário final")
        if st.form_submit_button("Adicionar nó") and name: insert("ebef_nodes",{"entity_id":eid,"parent_id":"","name":name.upper(),"identifier":identifier,"node_type":node_type,"participation":participation,"country":country,"final_beneficiary":1 if final else 0}); st.rerun()
    total=sum(n.get("participation",0) or 0 for n in summary["ebef_nodes"]); st.metric("Participações mapeadas",f"{total:.2f}%"); st.caption("A cadeia deve terminar em pessoa natural ou em hipótese legalmente justificada.")

elif module=="Tarefas":
    st.dataframe(pd.DataFrame(summary["tasks"]),use_container_width=True,hide_index=True)
    with st.form("task"):
        c1,c2,c3=st.columns(3); title=c1.text_input("Demanda"); workflow=c2.selectbox("Fluxo",["Constituição","Alteração societária","AGO","Livro digital","Due Diligence","e-BEF"]); due=c3.date_input("Prazo",date.today()+timedelta(days=10)); owner=st.text_input("Responsável")
        if st.form_submit_button("Criar demanda") and title: insert("tasks",{"entity_id":eid,"title":title,"workflow":workflow,"stage":"Triagem","status":"aberta","due_date":due.isoformat(),"owner":owner,"hours":0.0}); st.rerun()

elif module=="Cofre":
    st.dataframe(pd.DataFrame(summary["documents"]),use_container_width=True,hide_index=True); st.caption("Cada emissão registra checksum SHA-256, versão, status e trilha de auditoria. Armazenamento de produção deve usar object storage privado e URLs temporárias.")

elif module=="Hub & LGPD":
    opportunities=[]
    if len(summary["branches"])>=3: opportunities.append("Auditoria multissites e consolidação de licenças")
    if any(s.get("person_type")=="PJ" for s in summary["stakeholders"]): opportunities.append("Revisão de cadeia de controle e beneficiário final")
    if float(entity.get("capital",0) or 0)>1000000: opportunities.append("Revisão de governança, poderes e política de alçadas")
    for item in opportunities or ["Complete o cadastro para o motor identificar oportunidades."]: st.markdown(f"<div class='lex-card'><b>{item}</b><br><small>Sugestão baseada em regras transparentes; requer validação comercial.</small></div>",unsafe_allow_html=True)
    st.subheader("Controles LGPD"); st.checkbox("Mascaramento de documentos pessoais",True); st.checkbox("Minimização antes de IA",True); st.checkbox("Não retenção no provedor de IA",True); st.checkbox("Revisão humana obrigatória",True)

elif module=="BI & Auditoria":
    c=conn(); audit_rows=[dict(r) for r in c.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT 300").fetchall()]; c.close(); st.subheader("Trilha de auditoria"); st.dataframe(pd.DataFrame(audit_rows),use_container_width=True,hide_index=True)
    counts=pd.Series({"QSA":len(summary["stakeholders"]),"Obrigações":len(summary["obligations"]),"Eventos":len(summary["events"]),"Tarefas":len(summary["tasks"]),"Documentos":len(summary["documents"]),"Livros":len(summary["books"])}); st.bar_chart(counts)
    st.subheader("Diagnóstico de produção"); st.markdown("""
    - **Viável**, desde que o protótipo monolítico seja tratado como validação funcional, não como arquitetura final.
    - Produção exige PostgreSQL com RLS, autenticação corporativa, object storage, filas assíncronas, gateway de IA e observabilidade.
    - Emissão oficial exige Gotenberg/Chromium, PDF/A, fontes incorporadas, assinatura PAdES/ICP-Brasil e testes contra portais das Juntas.
    - O produto deve ser lançado por ondas: cadastro/agenda/cofre; atos e documentos; livros; DD/e-BEF/IA; integrações externas.
    """)
