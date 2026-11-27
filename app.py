python
from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, FileResponse, StreamingResponse
from pydantic import BaseModel
from typing import List, Optional
from sqlalchemy import create_engine, Column, Integer, String, Float, Text, DateTime
from sqlalchemy.orm import declarative_base, sessionmaker
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from datetime import datetime
import numpy as np
import requests
import pandas as pd
import io
import os
import json
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# --- CONFIGURAÇÃO DE PASTAS E BANCO DE DADOS ---
os.makedirs("documentos_gerados", exist_ok=True)
SQLALCHEMY_DATABASE_URL = "sqlite:///./banco_precos_ro.db"
engine = create_engine(SQLALCHEMY_DATABASE_URL, connect_args={"check_same_thread": False})
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

class ProcessoSalvo(Base):
    __tablename__ = "processos"
    id = Column(Integer, primary_key=True, index=True)
    numero_processo = Column(String, index=True)
    secretaria = Column(String)
    objeto = Column(Text)
    valor_global = Column(Float)
    dados_json = Column(Text)
    arquivo_docx = Column(String)
    criado_em = Column(DateTime, default=datetime.utcnow)

Base.metadata.create_all(bind=engine)

def salvar_processo_db(numero: str, secretaria: str, objeto: str, valor_global: float, payload: dict, arquivo: str):
    db = SessionLocal()
    try:
        novo = ProcessoSalvo(
            numero_processo=numero,
            secretaria=secretaria,
            objeto=objeto,
            valor_global=valor_global,
            dados_json=json.dumps(payload, ensure_ascii=False),
            arquivo_docx=arquivo
        )
        db.add(novo)
        db.commit()
        db.refresh(novo)
        return novo.id
    finally:
        db.close()

def listar_processos_db():
    db = SessionLocal()
    try:
        return db.query(ProcessoSalvo).order_by(ProcessoSalvo.criado_em.desc()).all()
    finally:
        db.close()

# --- MOTOR JURÍDICO E GERADOR DOCX ---
def adicionar_hyperlink(paragrafo, url, texto):
    part = paragrafo.part
    r_id = part.relate_to(url, "http://openxmlformats.org", is_external=True)
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)
    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    c = OxmlElement('w:color')
    c.set(qn('w:val'), '0563C1')
    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(c)
    rPr.append(u)
    new_run.append(rPr)
    new_run.text = texto
    hyperlink.append(new_run)
    paragrafo._p.append(hyperlink)

def calcular_estatisticas(item: dict):
    amostras = item.get("amostras", [])
    validas = [float(a["valor_unitario"]) for a in amostras if not a.get("desconsiderado", False)]
    if not validas:
        raise ValueError(f"O item '{item['descricao']}' não possui amostras válidas.")

    media = float(np.mean(validas))
    mediana = float(np.median(validas))
    menor_preco = float(np.min(validas))
    desvio = float(np.std(validas))
    cv = (desvio / media * 100) if media > 0 else 0.0

    metodo = item.get("metodo_escolhido", "menor_preco")
    mapa = {"media": media, "mediana": mediana, "menor_preco": menor_preco}
    valor_ref = mapa.get(metodo, menor_preco)

    if len(validas) < 3:
        status = "ALERTA DE CONFORMIDADE: Menos de 3 preços válidos (Exige justificativa - IN 65/21 e Decreto 3.884/24)."
    elif cv > 25.0:
        status = f"ALERTA ESTATÍSTICO: CV elevado ({cv:.2f}% > 25%). Recomenda-se MEDIANA ou MENOR PREÇO."
    else:
        status = f"CONFORME: Cesta homogênea (CV: {cv:.2f}%) com {len(validas)} amostras válidas."

    return {
        "qtd_validas": len(validas),
        "media": round(media, 2),
        "mediana": round(mediana, 2),
        "menor_preco": round(menor_preco, 2),
        "cv": round(cv, 2),
        "metodo": metodo,
        "valor_unitario": round(valor_ref, 2),
        "valor_total": round(valor_ref * float(item["quantidade"]), 2),
        "status": status
    }

def gerar_documento_completo(dados: dict):
    doc = Document()
    titulo = doc.add_heading("MUNICÍPIO DE RIO DAS OSTRAS - RJ", 0)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub = doc.add_paragraph(f"{dados['secretaria_solicitante'].upper()}\nProcesso Administrativo nº {dados['numero_processo']}")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("Enquadramento Legal: Lei Federal nº 14.133/2021, IN SEGES/ME nº 65/2021 e Decreto Municipal nº 3.884/2024 (Rio das Ostras).")

    itens_calculados = []
    valor_global = 0.0
    for item in dados["itens"]:
        stats = calcular_estatisticas(item)
        valor_global += stats["valor_total"]
        itens_calculados.append((item, stats))

    if dados.get("gerar_etp"):
        doc.add_page_break()
        doc.add_heading("ESTUDO TÉCNICO PRELIMINAR (ETP)", level=1)
        doc.add_heading("1. Descrição da Necessidade", level=2)
        doc.add_paragraph(dados["justificativa_necessidade"])
        doc.add_heading("2. Objeto e Requisitos", level=2)
        doc.add_paragraph(f"Objeto: {dados['objeto']}. Entrega/execução no Município de Rio das Ostras/RJ.")
        doc.add_heading("3. Levantamento de Mercado", level=2)
        doc.add_paragraph(f"Pesquisa conforme IN 65/2021 e Decreto nº 3.884/2024. Valor estimado: R$ {valor_global:,.2f}.")
        doc.add_heading("4. Viabilidade", level=2)
        doc.add_paragraph("Declara-se VIÁVEL a contratação.")

    if dados.get("gerar_mapa_risco"):
        doc.add_page_break()
        doc.add_heading("MAPA DE ANÁLISE E GERENCIAMENTO DE RISCOS", level=1)
        riscos = [
            ("Planejamento", "Distorção na pesquisa de preços.", "Média", "Alto", "Saneamento estatístico e consulta a fontes oficiais.", "Exclusão de outliers com justificativa."),
            ("Seleção", "Licitação deserta ou fracassada.", "Baixa", "Alto", "Especificação padronizada e ampla divulgação.", "Revisão do TR e republicação."),
            ("Gestão", "Atraso ou desconformidade na entrega.", "Média", "Médio", "Fiscalização formal do contrato.", "Notificação e sanções da Lei 14.133/2021.")
        ]
        tabela = doc.add_table(rows=1, cols=6)
        tabela.style = 'Table Grid'
        for i, h in enumerate(["Fase", "Evento de Risco", "Prob.", "Impacto", "Ação Preventiva", "Contingência"]):
            tabela.rows.cells[i].text = h
        for r in riscos:
            row = tabela.add_row().cells
            for i, val in enumerate(r):
                row[i].text = val

    if dados.get("gerar_tr"):
        doc.add_page_break()
        doc.add_heading("TERMO DE REFERÊNCIA (TR)", level=1)
        doc.add_heading("1. Objeto", level=2)
        doc.add_paragraph(dados["objeto"])
        doc.add_heading("2. Justificativa", level=2)
        doc.add_paragraph(dados["justificativa_necessidade"])
        doc.add_heading("3. Planilha Estimativa", level=2)
        tab_tr = doc.add_table(rows=1, cols=5)
        tab_tr.style = 'Table Grid'
        for i, h in enumerate(["Item", "Descrição", "Unid.", "Qtd.", "Total Estimado"]):
            tab_tr.rows.cells[i].text = h
        for idx, (item, stats) in enumerate(itens_calculados, 1):
            r = tab_tr.add_row().cells
            r.text = str(idx)
            r.text = item["descricao"]
            r.text = item["unidade"]
            r.text = str(item["quantidade"])
            r.text = f"R$ {stats['valor_total']:,.2f}"

    if dados.get("gerar_etp") or dados.get("gerar_mapa_risco") or dados.get("gerar_tr"):
        doc.add_page_break()

    doc.add_heading("RELATÓRIO DE CONSOLIDAÇÃO DAS PESQUISAS DE PREÇOS", level=1)
    doc.add_paragraph("Memória de cálculo analítica e links oficiais das fontes pesquisadas (Lei 14.133/21, IN 65/21 e Decreto 3.884/24):")

    for idx, (item, stats) in enumerate(itens_calculados, 1):
        doc.add_heading(f"Item {idx}: {item['descricao']}", level=2)
        doc.add_paragraph(f"Unidade: {item['unidade']} | Quantidade: {item['quantidade']} | CATMAT: {item.get('codigo_catmat') or 'N/I'}")
        tab_am = doc.add_table(rows=1, cols=6)
        tab_am.style = 'Table Grid'
        for i, h in enumerate(["Fonte", "Órgão / Fornecedor", "Data", "Valor Unit.", "Link da Fonte", "Situação"]):
            tab_am.rows.cells[i].text = h
        for am in item["amostras"]:
            r = tab_am.add_row().cells
            r.text = am["fonte"]
            r.text = am["orgao_ou_fornecedor"]
            r.text = am["data_coleta"]
            r.text = f"R$ {float(am['valor_unitario']):,.2f}"
            url_fonte = am.get("link_fonte", "").strip()
            p_link = r.paragraphs
            if url_fonte.startswith("http"):
                adicionar_hyperlink(p_link, url_fonte, "Acessar Fonte Oficial")
            else:
                p_link.text = url_fonte or "Cotação Direta"
            r.text = f"DESCONSIDERADO: {am.get('justificativa_descarte') or 'Outlier'}" if am.get("desconsiderado") else "VÁLIDO"

        p_stats = doc.add_paragraph()
        p_stats.add_run("\nMemória Estatística:\n").bold = True
        p_stats.add_run(
            f"• Amostras Válidas: {stats['qtd_validas']} | Média: R$ {stats['media']:,.2f} | "
            f"Mediana: R$ {stats['mediana']:,.2f} | Menor Preço: R$ {stats['menor_preco']:,.2f}\n"
            f"• CV: {stats['cv']}% | Critério: {stats['metodo'].upper()} | Unitário: R$ {stats['valor_unitario']:,.2f} | Total: R$ {stats['valor_total']:,.2f}\n"
            f"• Parecer: {stats['status']}"
        )

    p_total = doc.add_paragraph()
    run_tot = p_total.add_run(f"\nVALOR GLOBAL CONSOLIDADO: R$ {valor_global:,.2f}")
    run_tot.bold = True
    run_tot.font.size = Pt(12)
