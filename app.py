from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.responses import HTMLResponse, FileResponse, StreamingResponse
from pydantic import BaseModel
from typing import List, Optional
import requests
import pandas as pd
import io
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

from database import salvar_processo_db, listar_processos_db
from gerador_doc import gerar_documento_completo

app = FastAPI(title="Banco de Preços & Planejamento - Rio das Ostras")

# --- MODELOS ---
class AmostraSchema(BaseModel):
    fonte: str
    orgao_ou_fornecedor: str
    data_coleta: str
    valor_unitario: float
    link_fonte: Optional[str] = ""
    desconsiderado: bool = False
    justificativa_descarte: Optional[str] = ""

class ItemSchema(BaseModel):
    codigo_catmat: Optional[str] = ""
    descricao: str
    unidade: str
    quantidade: float
    metodo_escolhido: str = "menor_preco"
    amostras: List[AmostraSchema]

class ProcessoSchema(BaseModel):
    numero_processo: str
    secretaria_solicitante: str
    objeto: str
    justificativa_necessidade: str
    gerar_etp: bool = False
    gerar_mapa_risco: bool = False
    gerar_tr: bool = False
    itens: List[ItemSchema]

class CotacaoEmailSchema(BaseModel):
    smtp_host: str
    smtp_port: int
    smtp_user: str
    smtp_pass: str
    destinatarios: List[str]
    numero_processo: str
    secretaria: str
    prazo_resposta: str
    itens_texto: str

# --- 1. PESQUISA OFICIAL COM LINKS DIRETOS PARA AS FONTES ---
@app.get("/api/pesquisar")
def pesquisar_fontes_oficiais(termo: str = "", catmat: str = ""):
    resultados = []

    # Fonte 1: PNCP (Gera o link direto para o edital/contratação no portal oficial)
    if termo:
        try:
            resp_pncp = requests.get(
                "https://pncp.gov.br/api/consulta/v1/contratacoes/publicacao",
                params={"q": termo, "pagina": 1, "tamanhoPagina": 10},
                timeout=12
            )
            if resp_pncp.status_code == 200:
                for item in resp_pncp.json().get("data", []):
                    valor = item.get("valorTotalHomologado") or item.get("valorTotalEstimado") or 0
                    cnpj = item.get("orgaoEntidade", {}).get("cnpj", "")
                    ano = item.get("anoCompra", "")
                    seq = item.get("sequencialCompra", "")
                    link_oficial = f"https://pncp.gov.br/app/editais/{cnpj}/{ano}/{seq}" if (cnpj and ano and seq) else "https://pncp.gov.br/app/editais"
                    
                    if valor > 0:
                        resultados.append({
                            "fonte": "PNCP",
                            "orgao": f"{item.get('orgaoEntidade', {}).get('razaoSocial')} ({item.get('unidadeOrgao', {}).get('ufSigla')})",
                            "descricao": item.get("objetoCompra"),
                            "data": (item.get("dataPublicacaoPncp") or "")[:10],
                            "valor": float(valor),
                            "link_fonte": link_oficial
                        })
        except Exception:
            pass

    # Fonte 2: Compras.gov.br (Preços Praticados CATMAT com link oficial de consulta)
    if catmat and catmat.isdigit():
        try:
            resp_cg = requests.get(
                "https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial",
                params={"codigoItemCatalogo": int(catmat), "pagina": 1, "tamanhoPagina": 10},
                timeout=12
            )
            if resp_cg.status_code == 200:
                for item in resp_cg.json().get("resultado", []):
                    valor_u = item.get("precoUnitario") or 0
                    id_compra = item.get("idCompra", "")
                    link_cg = f"https://dadosabertos.compras.gov.br/modulo-pesquisa-preco/1_consultarMaterial?codigoItemCatalogo={catmat}"
                    if valor_u > 0:
                        resultados.append({
                            "fonte": f"Compras.gov (CATMAT {catmat})",
                            "orgao": f"{item.get('nomeUasg')} ({item.get('uf')})",
                            "descricao": item.get("descricaoItem"),
                            "data": (item.get("dataCompra") or "")[:10],
                            "valor": float(valor_u),
                            "link_fonte": link_cg
                        })
        except Exception:
            pass

    return {"resultados": resultados}

# --- 2. IMPORTAÇÃO E MODELO DE PLANILHA EXCEL ---
@app.get("/api/modelo-planilha")
def baixar_modelo_planilha():
    df = pd.DataFrame([
        {"codigo_catmat": "461515", "descricao": "Notebook Corporativo i7 16GB SSD 512GB", "unidade": "UN", "quantidade": 10, "metodo_escolhido": "menor_preco"},
        {"codigo_catmat": "284122", "descricao": "Papel Sulfite A4 75g Caixa com 10 Resmas", "unidade": "CX", "quantidade": 50, "metodo_escolhido": "mediana"}
    ])
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name="Itens_Pesquisa")
    buffer.seek(0)
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": "attachment; filename=modelo_itens_rio_das_ostras.xlsx"}
    )

@app.post("/api/importar-planilha")
async def importar_planilha(file: UploadFile = File(...)):
    try:
        conteudo = await file.read()
        if file.filename.endswith(".csv"):
            df = pd.read_csv(io.BytesIO(conteudo))
        else:
            df = pd.read_excel(io.BytesIO(conteudo))
        
        df = df.fillna("")
        itens = []
        for _, row in df.iterrows():
            if str(row.get("descricao")).strip():
                itens.append({
                    "codigo_catmat": str(row.get("codigo_catmat", "")).replace(".0", ""),
                    "descricao": str(row.get("descricao")),
                    "unidade": str(row.get("unidade", "UN")),
                    "quantidade": float(row.get("quantidade", 1)),
                    "metodo_escolhido": str(row.get("metodo_escolhido", "menor_preco")),
                    "amostras": []
                })
        return {"itens": itens}
    except Exception as e:
        raise HTTPException(status_code=400, detail=f"Erro ao ler planilha: {str(e)}")

# --- 3. DISPARO DE COTAÇÃO POR E-MAIL PARA FORNECEDORES ---
@app.post("/api/enviar-cotacao-email")
def enviar_cotacao_email(dados: CotacaoEmailSchema):
    try:
        server = smtplib.SMTP(dados.smtp_host, dados.smtp_port, timeout=15)
        server.starttls()
        server.login(dados.smtp_user, dados.smtp_pass)

        corpo = f"""
Prezados Senhores,

A {dados.secretaria} do Município de Rio das Ostras/RJ, em atendimento ao Art. 23 da Lei Federal nº 14.133/2021, 
à IN SEGES/ME nº 65/2021 e ao Decreto Municipal nº 3.884/2024, solicita cotação formal de preços para instrução 
do Processo Administrativo nº {dados.numero_processo}.

ITENS SOLICITADOS:
{dados.itens_texto}

INSTRUÇÕES PARA ENVIO DA PROPOSTA:
1. Informar Razão Social, CNPJ, endereço, telefone e e-mail;
2. Informar valor unitário, valor total, marca/modelo (quando aplicável) e validade mínima de 60 dias;
3. Prazo para envio da proposta: até {dados.prazo_resposta}.

Atenciosamente,
Equipe de Planejamento e Compras - {dados.secretaria}
Prefeitura Municipal de Rio das Ostras/RJ
        """

        enviados = 0
        for email_dest in dados.destinatarios:
            email_dest = email_dest.strip()
            if email_dest:
                msg = MIMEMultipart()
                msg['From'] = dados.smtp_user
                msg['To'] = email_dest
                msg['Subject'] = f"Solicitação de Cotação de Preços - Proc. {dados.numero_processo} - Rio das Ostras/RJ"
                msg.attach(MIMEText(corpo, 'plain', 'utf-8'))
                server.send_message(msg)
                enviados += 1

        server.quit()
        return {"mensagem": f"Solicitação enviada com sucesso para {enviados} fornecedor(es)!"}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Falha no envio SMTP: {str(e)}")

# --- 4. GERAÇÃO DE DOCUMENTOS E HISTÓRICO ---
@app.post("/api/gerar-processo")
def criar_processo(payload: ProcessoSchema):
    try:
        dados_dict = payload.model_dump()
        caminho_arquivo, valor_global = gerar_documento_completo(dados_dict)
        proc_id = salvar_processo_db(
            numero=payload.numero_processo,
            secretaria=payload.secretaria_solicitante,
            objeto=payload.objeto,
            valor_global=valor_global,
            payload=dados_dict,
            arquivo=caminho_arquivo
        )
        return {"id": proc_id, "valor_global": valor_global, "arquivo": os.path.basename(caminho_arquivo)}
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro interno: {str(e)}")

@app.get("/api/download/{nome_arquivo}")
def baixar_arquivo(nome_arquivo: str):
    caminho = os.path.join("documentos_gerados", nome_arquivo)
    if not os.path.exists(caminho):
        raise HTTPException(status_code=404, detail="Arquivo não encontrado.")
    return FileResponse(caminho, filename=nome_arquivo, media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.get("/api/historico")
def obter_historico():
    lista = listar_processos_db()
    return [
        {
            "id": p.id,
            "numero": p.numero_processo,
            "secretaria": p.secretaria,
            "objeto": p.objeto,
            "valor_global": p.valor_global,
            "arquivo": os.path.basename(p.arquivo_docx),
