"""
Gerador de RPS-e (Recibo Provisório de Serviço - RPSe v1.0, modelo da Prefeitura do Rio)
Qualquer empresa pode usar: preencha os dados da sua empresa na aba "Minha empresa" (uma vez só),
depois faça as notas na aba "Nova nota" e clique em "Gerar PDF".

Como usar:
1) Instale a biblioteca (uma vez só):   pip install reportlab
2) Rode o programa:                     python gerador_rpse.py
3) O PDF é salvo na pasta "notas", ao lado do programa (ou em Documentos > Gerador RPS-e, no .exe).
"""

import base64
import io
import re
import sqlite3
import unicodedata
import json
import os
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

from reportlab.lib.colors import black
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

# ---------------------------------------------------------------
# 1) DADOS FIXOS  (troque aqui se algo mudar)
# ---------------------------------------------------------------
SIMPLES_PADRAO = "Optante - Microempresa ou Empresa de Pequeno Porte (ME/EPP)"
REGIME_PADRAO = "Regime de apuração dos tributos federais e municipal pelo Simples Nacional"

FIXOS = {
    "cod_nacional": "-",
    "cod_municipal": "-",
    "local_prestacao": "-",
    "pais_prestacao": "-",
    "trib_issqn": "Operação Tributável",
    "pais_resultado": "-",
    "mun_incidencia": "-",
    "regime_especial": "Nenhum",
    "tipo_imunidade": "-",
    "suspensao": "Não",
    "num_processo": "-",
    "beneficio": "-",
    "calculo_bm": "-",
    "retencao": "Não Retido",
}

SERIE_DPS_PADRAO = "1"
LIMITE_DESCRICAO = 600       # máximo de caracteres da descrição do serviço
LIMITE_OBS = 300             # máximo de caracteres da observação
IBGE_PADRAO = ""  # ex.: "33.04557" (Rio de Janeiro). Deixe vazio para digitar sempre.
OBS_PADRAO = ""
PASTA_SAIDA = "notas"
ARQUIVO_NUMERO = "ultimo_numero.txt"
ARQUIVO_EMPRESA = "empresa.json"       # dados da empresa (preenchidos na aba "Minha empresa")   # guarda o último número usado (fica ao lado do programa)
ULTIMO_NUMERO_INICIAL = 0              # a primeira nota será a 1 (você pode digitar outro número)

if getattr(sys, "frozen", False):  # rodando como programa (.exe): guarda tudo em Documentos
    PASTA_PROGRAMA = os.path.join(os.path.expanduser("~"), "Documents", "Gerador RPS-e")
else:
    PASTA_PROGRAMA = os.path.dirname(os.path.abspath(__file__))

# Logos do modelo, embutidos no código (NFS-e e Prefeitura do Rio)
LOGO_NFSE_B64 = (
    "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"
    "YII="
)
LOGO_PREF_B64 = (
    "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"
    "c04gfgAAAABJRU5ErkJggg=="
)


# ---------------------------------------------------------------
# 2) FUNÇÕES AUXILIARES
# ---------------------------------------------------------------
def brl(valor):
    """1234.5 -> '1.234,50'"""
    texto = f"{valor:,.2f}"
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


def reais(valor):
    return "R$ " + brl(valor)


def reais_ou_traco(valor):
    return reais(valor) if valor else "-"


def ler_numero(texto):
    """'1.234,50' ou '150,5' -> número. Vazio vira 0. Erro -> ValueError."""
    texto = texto.strip().replace("R$", "").strip()
    if texto == "":
        return 0.0
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    return float(texto)


def quebrar_texto(texto, fonte, tam, largura):
    """Quebra o texto em linhas que cabem na largura (palavras gigantes também são cortadas)."""
    linhas = []
    atual = ""
    for palavra in texto.split():
        while stringWidth(palavra, fonte, tam) > largura:  # palavra maior que a linha inteira
            i = len(palavra)
            while i > 1 and stringWidth(palavra[:i], fonte, tam) > largura:
                i -= 1
            if atual:
                linhas.append(atual)
                atual = ""
            linhas.append(palavra[:i])
            palavra = palavra[i:]
        teste = (atual + " " + palavra).strip()
        if stringWidth(teste, fonte, tam) <= largura:
            atual = teste
        else:
            linhas.append(atual)
            atual = palavra
    if atual:
        linhas.append(atual)
    return linhas or [""]


def ler_ultimo_numero():
    """Lê o último número de NFS-e usado. Se o arquivo não existir, usa o valor inicial."""
    try:
        with open(os.path.join(PASTA_PROGRAMA, ARQUIVO_NUMERO), encoding="utf-8") as arq:
            return int(arq.read().strip())
    except (OSError, ValueError):
        return ULTIMO_NUMERO_INICIAL


def salvar_ultimo_numero(numero):
    try:
        os.makedirs(PASTA_PROGRAMA, exist_ok=True)
        with open(os.path.join(PASTA_PROGRAMA, ARQUIVO_NUMERO), "w", encoding="utf-8") as arq:
            arq.write(str(numero))
    except OSError:
        pass  # se não der para salvar, o programa continua normalmente


def ler_json(caminho):
    try:
        with open(caminho, encoding="utf-8") as arq:
            return json.load(arq)
    except (OSError, ValueError):
        return {}


def salvar_json(caminho, dados):
    try:
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        with open(caminho, "w", encoding="utf-8") as arq:
            json.dump(dados, arq, ensure_ascii=False, indent=1)
    except OSError:
        pass


def vazio_vira_traco(texto):
    texto = (texto or "").strip()
    return texto if texto else "-"


def abrir_arquivo(caminho):
    try:
        if sys.platform.startswith("win"):
            os.startfile(caminho)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            os.system(f'open "{caminho}"')
        else:
            os.system(f'xdg-open "{caminho}"')
    except Exception:
        pass


# ---------------------------------------------------------------
# 3) DESENHO DO PDF (layout RPSe v1.0)
# ---------------------------------------------------------------
def gerar_pdf(d, caminho_pdf):
    largura, altura = A4
    L, R = 30, largura - 30            # margem de 30 pt nas laterais
    W = R - L
    X = [L, L + 124, L + 266, L + 396, R]   # posição das 4 colunas

    c = canvas.Canvas(caminho_pdf, pagesize=A4)
    FX = dict(FIXOS)
    FX.update(d.get("fixos", {}))
    c.setTitle("RPSe v1.0 - Documento Auxiliar da NFS-e")
    c.setLineWidth(0.7)

    def texto_cabe(texto, fonte, tam, largura_max):
        """Diminui a letra se o texto não couber na coluna."""
        while tam > 4.8 and stringWidth(texto, fonte, tam) > largura_max:
            tam -= 0.3
        return tam

    def cel(col, y, rotulo, valor="", ate=None, quebra=False, negrito=False):
        """Uma célula: rótulo pequeno em negrito e o valor embaixo. Retorna nº de linhas."""
        x = X[col]
        x_fim = X[ate] if ate is not None else X[col + 1]
        larg = x_fim - x - 6
        c.setFont("Helvetica-Bold", texto_cabe(rotulo, "Helvetica-Bold", 6.3, larg))
        c.drawString(x + 4, y - 7.5, rotulo)
        fonte = "Helvetica-Bold" if negrito else "Helvetica"
        if quebra:
            linhas = simpleSplit(valor, fonte, 7, larg) or [""]
            c.setFont(fonte, 7)
            for i, parte in enumerate(linhas):
                c.drawString(x + 4, y - 15.5 - 8 * i, parte)
            return len(linhas)
        c.setFont(fonte, texto_cabe(valor, fonte, 7, larg))
        c.drawString(x + 4, y - 15.5, valor)
        return 1

    def linha(y):
        c.line(L, y, R, y)

    def titulo(y, texto):
        """Linha de título de seção (negrito) com linha em cima."""
        linha(y)
        c.setFont("Helvetica-Bold", 7.5)
        c.drawString(X[0] + 4, y - 9, texto)
        return y - 12

    def logo(b64, x, y_topo, larg_max, alt_max):
        img = ImageReader(io.BytesIO(base64.b64decode(b64)))
        w, h = img.getSize()
        esc = min(larg_max / w, alt_max / h)
        c.drawImage(img, x, y_topo - h * esc, width=w * esc, height=h * esc)

    topo = altura - 22
    y = topo

    # ----- cabeçalho -----
    logo(LOGO_NFSE_B64, L + 6, y - 5, 92, 20)
    c.setFont("Helvetica-Bold", 7.5)
    c.drawCentredString(largura / 2, y - 12, "RPSe v1.0")
    c.drawCentredString(largura / 2, y - 22, "Documento Auxiliar da NFS-e")
    logo(LOGO_PREF_B64, R - 112, y - 4, 106, 22)
    y -= 27
    linha(y)
    c.setFont("Helvetica", 7)
    c.drawString(X[0] + 4, y - 9, "RECIBO PROVISÓRIO DE SERVIÇO - RPS é o documento regulamentado pela SMF")
    y -= 12
    linha(y)

    # ----- números e datas (com o logo da empresa à direita, se houver) -----
    y_numeros = y
    y -= 4
    cel(0, y, "Número da NFS-e", d["numero"])
    cel(1, y, "Competência da NFS-e", d["competencia"])
    cel(2, y, "Data e Hora da Emissão da NFS-e", d["data_hora"])
    y -= 17.5
    cel(0, y, "Número da DPS", d["numero_dps"])
    cel(1, y, "Série da DPS", d["serie_dps"])
    cel(2, y, "Data e Hora da Emissão da DPS", d["data_hora"])
    y -= 17.5
    if d.get("logo") and os.path.exists(d["logo"]):  # logo da empresa (opcional)
        try:
            img = ImageReader(d["logo"])
            w, h = img.getSize()
            esc = min(112 / w, 34 / h)
            c.drawImage(img, X[3] + 8, y_numeros - 4 - h * esc, width=w * esc, height=h * esc, mask="auto")
        except Exception:
            pass

    # ----- emitente (dados da sua empresa) -----
    p = d["prestador"]
    linha(y)
    cel(0, y, "EMITENTE DA NFS-e", p["emitente"])
    cel(1, y, "CNPJ / CPF / NIF", p["cnpj"])
    cel(2, y, "Inscrição Municipal", p["inscricao_municipal"])
    cel(3, y, "Telefone", p["telefone"])
    y -= 18.5
    cel(0, y, "Nome / Nome Empresarial", p["nome"], ate=2)
    cel(2, y, "E-mail", p["email"], ate=4)
    y -= 18.5
    cel(0, y, "Endereço", p["endereco"], ate=2)
    cel(2, y, "Município", p["municipio"])
    cel(3, y, "CEP", p["cep"])
    y -= 18.5
    cel(0, y, "Simples Nacional na Data de Competência", p["simples"], ate=2)
    cel(2, y, "Regime de Apuração Tributária pelo SN", p["regime_sn"], ate=4)
    y -= 18.5

    # ----- tomador -----
    t = d["tomador"]
    linha(y)
    cel(0, y, "TOMADOR DO SERVIÇO", "")
    cel(1, y, "CNPJ / CPF / NIF", t["cnpj"])
    cel(2, y, "Inscrição Municipal", t["inscricao_municipal"])
    cel(3, y, "Telefone", t["telefone"])
    y -= 18.5
    cel(0, y, "Nome / Nome Empresarial", t["nome"], ate=2)
    cel(2, y, "E-mail", t["email"], ate=4)
    y -= 18.5
    cel(0, y, "Endereço", t["endereco"], ate=2)
    cel(2, y, "Município", t["municipio"])
    cel(3, y, "Código IBGE / CEP", t["ibge_cep"])
    y -= 18.5

    # ----- intermediário -----
    linha(y)
    c.setFont("Helvetica", 7)
    c.drawCentredString(largura / 2, y - 9, "INTERMEDIÁRIO DO SERVIÇO NÃO IDENTIFICADO NA RPS-e")
    y -= 12

    # ----- serviço prestado -----
    y = titulo(y, "SERVIÇO PRESTADO")
    n1 = cel(0, y, "Código de Tributação Nacional", FX["cod_nacional"], ate=1, quebra=True)
    n2 = cel(1, y, "Código de Tributação Municipal", FX["cod_municipal"], quebra=True)
    cel(2, y, "Local da Prestação", FX["local_prestacao"])
    cel(3, y, "País da Prestação", FX["pais_prestacao"])
    y -= 11 + 8 * max(n1, n2, 1)
    c.setFont("Helvetica-Bold", 6.3)
    c.drawString(X[0] + 4, y - 7.5, "Descrição do Serviço")
    c.setFont("Helvetica", 7)
    yy = y - 16
    for paragrafo in (d["descricao"] + "\n" + d["obs"]).split("\n"):
        if not paragrafo.strip():
            continue
        for parte in quebrar_texto(paragrafo, "Helvetica", 7, W - 12):
            c.drawString(X[0] + 4, yy, parte)
            yy -= 8.5
    y = yy + 8.5 - 5

    # ----- tributação municipal -----
    y = titulo(y, "TRIBUTAÇÃO MUNICIPAL")
    cel(0, y, "Tributação do ISSQN", FX["trib_issqn"])
    cel(1, y, "Pais Resultado da Prestação do Serviço", FX["pais_resultado"])
    cel(2, y, "Município de Incidência do ISSQN", FX["mun_incidencia"])
    cel(3, y, "Regime Especial de Tributação", FX["regime_especial"])
    y -= 17.5
    cel(0, y, "Tipo de Imunidade", FX["tipo_imunidade"])
    cel(1, y, "Suspensão da Exigibilidade do ISSQN", FX["suspensao"])
    cel(2, y, "Número Processo Suspensão", FX["num_processo"])
    cel(3, y, "Benefício Municipal", FX["beneficio"])
    y -= 17.5
    cel(0, y, "Valor do Serviço", reais(d["valor"]), negrito=True)
    cel(1, y, "Desconto Incondicionado", reais_ou_traco(d["desc_incond"]))
    cel(2, y, "Total Deduções/Reduções", "-")
    cel(3, y, "Cálculo do BM", FX["calculo_bm"])
    y -= 17.5
    cel(0, y, "BC ISSQN", "-")
    cel(1, y, "Alíquota Aplicada", "-")
    cel(2, y, "Retenção do ISSQN", FX["retencao"])
    cel(3, y, "ISSQN Apurado", "-")
    y -= 17.5

    # ----- tributação federal -----
    y = titulo(y, "TRIBUTAÇÃO FEDERAL")
    cel(0, y, "IRRF", "-")
    cel(1, y, "Contribuição Previdenciária - Retida", "-")
    cel(2, y, "Contribuição Sociais - Retidas", "-")
    cel(3, y, "Descrição Contrib. Sociais - Retidas", "-")
    y -= 17.5
    cel(0, y, "PIS - Débito Apuração Própria", "-")
    cel(1, y, "CONFINS - Débito Apuração Própria", "-")
    y -= 17.5

    # ----- valor total -----
    liquido = max(d["valor"] - d["desc_incond"] - d["desc_cond"], 0.0)
    y = titulo(y, "VALOR TOTAL DA NFS-e")
    cel(0, y, "Valor do Serviço", reais(d["valor"]), negrito=True)
    cel(1, y, "Desconto Condicionado", reais_ou_traco(d["desc_cond"]))
    cel(2, y, "Desconto Incondicionado", reais_ou_traco(d["desc_incond"]))
    cel(3, y, "ISSQN Retido", "-")
    y -= 17.5
    cel(0, y, "Total das Retenções Federais", "-")
    cel(1, y, "PIS/CONFINS - Débito Apur. Própria", "-")
    cel(3, y, "Valor Líquido da NFS-e", reais(liquido), negrito=True)
    y -= 17.5

    # ----- totais aproximados dos tributos -----
    y = titulo(y, "TOTAIS APROXIMADOS DOS TRIBUTOS")
    for i, rotulo in enumerate(("Federais", "Estaduais", "Municipais")):
        centro = L + W * (2 * i + 1) / 6
        c.setFont("Helvetica-Bold", 6.8)
        c.drawCentredString(centro, y - 8, rotulo)
        c.setFont("Helvetica", 7)
        c.drawCentredString(centro, y - 16, "-")
    y -= 17.5

    # ----- informações complementares -----
    y = titulo(y, "INFORMAÇÕES COMPLEMENTARES")
    c.setFont("Helvetica", 7)
    c.drawCentredString(largura / 2, y - 7,
                        "Totais aproximados dos Tributos cfe. Lei n° 12.741/2012: "
                        "Federais: -; Estaduais: -; Municipais: -;")
    y -= 12

    # ----- moldura da página (com espaço em branco embaixo, como no modelo) -----
    base = min(26, y - 8)  # a moldura vai quase até o fim da página
    c.rect(L, base, W, topo - base)

    c.showPage()
    c.save()


# ---------------------------------------------------------------
# 4) JANELA DO APLICATIVO
# ---------------------------------------------------------------
COR_FUNDO = "#f3f5f9"
COR_AZUL = "#1f4e8c"
COR_AZUL_ESCURO = "#163a68"


# ---------------------------------------------------------------
# 3b) CONTRATANTES SALVOS (banco SQLite)
# ---------------------------------------------------------------
ARQUIVO_BANCO = "contratantes.db"  # fica na pasta de dados (ao lado do programa; em Documentos no .exe)
CAMPOS_CONTRATANTE = ("doc", "nome", "inscricao_municipal", "telefone", "email", "endereco",
                      "municipio", "uf", "cep", "ibge", "descricao", "observacao")


def so_digitos(texto):
    return re.sub(r"\D", "", texto or "")


def sem_acento(texto):
    base = unicodedata.normalize("NFKD", (texto or "").lower())
    return "".join(ch for ch in base if not unicodedata.combining(ch))


def formatar_doc(texto):
    d = so_digitos(texto)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return texto or ""


class BancoContratantes:
    """Guarda os contratantes num arquivo SQLite. O CPF/CNPJ (só números) é único."""

    def __init__(self, caminho):
        self.caminho = caminho
        os.makedirs(os.path.dirname(caminho), exist_ok=True)
        self._executar(
            "CREATE TABLE IF NOT EXISTS contratantes ("
            "id INTEGER PRIMARY KEY AUTOINCREMENT, doc TEXT NOT NULL UNIQUE, nome TEXT NOT NULL, "
            "inscricao_municipal TEXT DEFAULT '', telefone TEXT DEFAULT '', email TEXT DEFAULT '', "
            "endereco TEXT DEFAULT '', municipio TEXT DEFAULT '', uf TEXT DEFAULT '', cep TEXT DEFAULT '', "
            "ibge TEXT DEFAULT '', descricao TEXT DEFAULT '', observacao TEXT DEFAULT '', "
            "criado_em TEXT, atualizado_em TEXT)")

    def _executar(self, sql, params=(), buscar=False):
        con = sqlite3.connect(self.caminho)
        con.row_factory = sqlite3.Row
        try:
            cur = con.execute(sql, params)
            linhas = [dict(l) for l in cur.fetchall()] if buscar else None
            con.commit()
            return linhas
        finally:
            con.close()

    def buscar_por_doc(self, doc):
        achados = self._executar("SELECT * FROM contratantes WHERE doc = ?", (so_digitos(doc),), buscar=True)
        return achados[0] if achados else None

    def listar(self, termo=""):
        linhas = self._executar("SELECT * FROM contratantes ORDER BY nome COLLATE NOCASE", buscar=True)
        texto, numeros = sem_acento(termo).strip(), so_digitos(termo)
        if not texto:
            return linhas
        return [l for l in linhas if texto in sem_acento(l["nome"]) or (numeros and numeros in l["doc"])]

    def inserir(self, dados):
        agora = datetime.now().isoformat(timespec="seconds")
        colunas = ", ".join(CAMPOS_CONTRATANTE)
        marcas = ", ".join("?" for _ in CAMPOS_CONTRATANTE)
        try:
            self._executar(f"INSERT INTO contratantes ({colunas}, criado_em, atualizado_em) VALUES ({marcas}, ?, ?)",
                           tuple(dados.get(c, "") for c in CAMPOS_CONTRATANTE) + (agora, agora))
        except sqlite3.IntegrityError:
            raise ValueError("Já existe um contratante com este CPF/CNPJ.")

    def atualizar(self, id_, dados):
        agora = datetime.now().isoformat(timespec="seconds")
        sets = ", ".join(f"{c} = ?" for c in CAMPOS_CONTRATANTE)
        try:
            self._executar(f"UPDATE contratantes SET {sets}, atualizado_em = ? WHERE id = ?",
                           tuple(dados.get(c, "") for c in CAMPOS_CONTRATANTE) + (agora, id_))
        except sqlite3.IntegrityError:
            raise ValueError("Já existe outro contratante com este CPF/CNPJ.")

    def excluir(self, id_):
        self._executar("DELETE FROM contratantes WHERE id = ?", (id_,))


class JanelaEditarContratante(tk.Toplevel):
    CAMPOS = (("nome", "Nome/Razão Social"), ("doc", "CPF/CNPJ"), ("inscricao_municipal", "Insc. Municipal"),
              ("telefone", "Telefone"), ("email", "E-mail"), ("endereco", "Endereço"), ("municipio", "Município"),
              ("uf", "UF"), ("cep", "CEP"), ("ibge", "Cód. IBGE"))

    def __init__(self, pai, banco, registro, ao_salvar):
        super().__init__(pai)
        self.banco, self.registro, self.ao_salvar = banco, registro, ao_salvar
        self.title("Editar contratante")
        self.geometry("560x620")
        self.configure(bg=COR_FUNDO)
        self.transient(pai)
        corpo = ttk.Frame(self, padding=14)
        corpo.pack(fill="both", expand=True)
        corpo.columnconfigure(1, weight=1)
        self.vars = {}
        for linha, (chave, rotulo) in enumerate(self.CAMPOS):
            ttk.Label(corpo, text=rotulo).grid(row=linha, column=0, sticky="w", padx=(0, 10), pady=4)
            valor = formatar_doc(registro[chave]) if chave == "doc" else (registro[chave] or "")
            var = tk.StringVar(value=valor)
            ttk.Entry(corpo, textvariable=var).grid(row=linha, column=1, sticky="ew", pady=4)
            self.vars[chave] = var
        self.textos = {}
        for i, (chave, rotulo) in enumerate((("descricao", "Descrição do serviço"), ("observacao", "Observação"))):
            linha = len(self.CAMPOS) + i
            ttk.Label(corpo, text=rotulo).grid(row=linha, column=0, sticky="nw", padx=(0, 10), pady=4)
            caixa = tk.Text(corpo, height=3, wrap="word", font=("Segoe UI", 10), relief="solid", borderwidth=1)
            caixa.grid(row=linha, column=1, sticky="ew", pady=4)
            caixa.insert("1.0", registro[chave] or "")
            self.textos[chave] = caixa
        botoes = ttk.Frame(corpo)
        botoes.grid(row=len(self.CAMPOS) + 2, column=0, columnspan=2, sticky="e", pady=(12, 0))
        ttk.Button(botoes, text="Salvar alterações", style="Principal.TButton", command=self._salvar).pack(side="right")
        ttk.Button(botoes, text="Cancelar", command=self.destroy).pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())

    def _salvar(self):
        dados = {c: v.get().strip() for c, v in self.vars.items()}
        dados["doc"] = so_digitos(dados["doc"])
        dados["uf"] = dados["uf"].upper()
        for chave, caixa in self.textos.items():
            dados[chave] = caixa.get("1.0", "end-1c").strip()
        if not dados["nome"]:
            messagebox.showwarning("Atenção", "Preencha o nome do contratante.", parent=self)
            return
        if len(dados["doc"]) not in (11, 14):
            messagebox.showwarning("Atenção", "Informe o CPF (11 números) ou o CNPJ (14 números).", parent=self)
            return
        try:
            self.banco.atualizar(self.registro["id"], dados)
        except ValueError as erro:
            messagebox.showwarning("Atenção", str(erro), parent=self)
            return
        except sqlite3.Error as erro:
            messagebox.showerror("Erro", f"Não foi possível salvar:\n{erro}", parent=self)
            return
        messagebox.showinfo("Pronto!", "Dados do contratante atualizados.", parent=self)
        self.ao_salvar()
        self.destroy()


class JanelaContratantes(tk.Toplevel):
    def __init__(self, pai, banco, ao_selecionar):
        super().__init__(pai)
        self.banco, self.ao_selecionar = banco, ao_selecionar
        self.mapa = {}
        self.title("Contratantes Salvos")
        self.geometry("780x500")
        self.minsize(640, 380)
        self.configure(bg=COR_FUNDO)
        self.transient(pai)

        topo = ttk.Frame(self, padding=(14, 12, 14, 6))
        topo.pack(fill="x")
        ttk.Label(topo, text="Pesquisar (nome ou CPF/CNPJ):").pack(side="left")
        self.var_busca = tk.StringVar()
        entrada = ttk.Entry(topo, textvariable=self.var_busca)
        entrada.pack(side="left", fill="x", expand=True, padx=8)
        self.var_busca.trace_add("write", lambda *a: self._atualizar())
        entrada.focus_set()

        meio = ttk.Frame(self, padding=(14, 0, 14, 0))
        meio.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(meio, columns=("nome", "doc", "municipio"), show="headings", height=12)
        self.tree.heading("nome", text="Nome / Razão social")
        self.tree.heading("doc", text="CPF/CNPJ")
        self.tree.heading("municipio", text="Município")
        self.tree.column("nome", width=360, anchor="w")
        self.tree.column("doc", width=150, anchor="w")
        self.tree.column("municipio", width=170, anchor="w")
        barra = ttk.Scrollbar(meio, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=barra.set)
        self.tree.pack(side="left", fill="both", expand=True)
        barra.pack(side="right", fill="y")
        self.tree.bind("<Double-1>", lambda e: self._selecionar())

        rodape = ttk.Frame(self, padding=14)
        rodape.pack(fill="x")
        self.lbl_qtd = ttk.Label(rodape, text="")
        self.lbl_qtd.pack(side="left")
        ttk.Button(rodape, text="Selecionar", style="Principal.TButton", command=self._selecionar).pack(side="right")
        ttk.Button(rodape, text="Excluir", command=self._excluir).pack(side="right", padx=8)
        ttk.Button(rodape, text="Editar", command=self._editar).pack(side="right")
        ttk.Button(rodape, text="Fechar", command=self.destroy).pack(side="right", padx=8)
        self.bind("<Escape>", lambda e: self.destroy())
        self._atualizar()

    def _atualizar(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        try:
            linhas = self.banco.listar(self.var_busca.get())
        except sqlite3.Error as erro:
            messagebox.showerror("Erro", f"Não foi possível ler os contratantes:\n{erro}", parent=self)
            linhas = []
        self.mapa = {}
        for l in linhas:
            iid = str(l["id"])
            self.mapa[iid] = l
            cidade = f"{l['municipio']} - {l['uf']}" if l["municipio"] and l["uf"] else (l["municipio"] or "")
            self.tree.insert("", "end", iid=iid, values=(l["nome"], formatar_doc(l["doc"]), cidade))
        self.lbl_qtd.config(text=f"{len(linhas)} contratante(s)")

    def _registro_selecionado(self):
        marcados = self.tree.selection()
        if not marcados:
            messagebox.showinfo("Contratantes Salvos", "Clique em um contratante da lista primeiro.", parent=self)
            return None
        return self.mapa.get(marcados[0])

    def _selecionar(self):
        registro = self._registro_selecionado()
        if registro:
            self.destroy()
            self.ao_selecionar(registro)

    def _editar(self):
        registro = self._registro_selecionado()
        if registro:
            JanelaEditarContratante(self, self.banco, registro, self._atualizar)

    def _excluir(self):
        registro = self._registro_selecionado()
        if not registro:
            return
        if not messagebox.askyesno("Excluir contratante",
                                   f"Excluir o contratante\n\n{registro['nome']}\n\n"
                                   "As notas (PDF) já emitidas não são afetadas. Deseja excluir?", parent=self):
            return
        try:
            self.banco.excluir(registro["id"])
        except sqlite3.Error as erro:
            messagebox.showerror("Erro", f"Não foi possível excluir:\n{erro}", parent=self)
            return
        self._atualizar()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self._db = None  # banco de contratantes (criado na hora de usar)
        self.title("Gerador de RPS-e")
        self.geometry("940x880")
        self.minsize(880, 800)
        self.configure(bg=COR_FUNDO)
        self.abrir_ao_gerar = tk.BooleanVar(value=True)
        self.campos = {}

        self._estilo()
        self._topo()
        self._corpo()
        self._rodape()
        self._carregar_empresa()
        self._preencher_padrao()
        self._atualizar_total()
        try:
            self._banco()  # cria o banco de contratantes na primeira vez
        except (sqlite3.Error, OSError):
            pass

    # ---------- visual ----------
    def _estilo(self):
        s = ttk.Style(self)
        try:
            s.theme_use("clam")
        except tk.TclError:
            pass
        s.configure(".", background=COR_FUNDO, font=("Segoe UI", 10))
        s.configure("TLabel", background=COR_FUNDO)
        s.configure("TLabelframe", background=COR_FUNDO, bordercolor="#c9d1de")
        s.configure("TLabelframe.Label", background=COR_FUNDO, foreground=COR_AZUL,
                    font=("Segoe UI", 10, "bold"))
        s.configure("TCheckbutton", background=COR_FUNDO)
        s.configure("TButton", padding=6)
        s.configure("Principal.TButton", font=("Segoe UI", 11, "bold"),
                    foreground="white", background=COR_AZUL, padding=(18, 10))
        s.map("Principal.TButton", background=[("active", COR_AZUL_ESCURO)])
        s.configure("Total.TLabel", font=("Segoe UI", 14, "bold"), foreground=COR_AZUL)

    def _topo(self):
        topo = tk.Frame(self, bg="white")
        topo.pack(fill="x")
        ttk.Button(topo, text="Abrir pasta das notas",
                   command=self._abrir_pasta).pack(side="right", padx=20)
        textos = tk.Frame(topo, bg="white")
        textos.pack(side="left", fill="y", padx=20, pady=10)
        tk.Label(textos, text="Gerador de RPS-e", bg="white", fg=COR_AZUL,
                 font=("Segoe UI", 18, "bold")).pack(anchor="w")
        tk.Label(textos, text="Recibo Provisório de Serviço (RPSe v1.0) • Prefeitura do Rio de Janeiro",
                 bg="white", fg="#5a6577", font=("Segoe UI", 9)).pack(anchor="w")
        tk.Frame(self, bg=COR_AZUL, height=4).pack(fill="x")

    def _campo(self, pai, rotulo, chave, linha, coluna, largura=1):
        ttk.Label(pai, text=rotulo).grid(row=linha, column=coluna, sticky="w", padx=(0, 6), pady=4)
        var = tk.StringVar()
        ttk.Entry(pai, textvariable=var).grid(row=linha, column=coluna + 1, columnspan=largura,
                                              sticky="ew", padx=(0, 14), pady=4)
        self.campos[chave] = var

    def _corpo(self):
        corpo = ttk.Frame(self, padding=(16, 12, 16, 0))
        corpo.pack(fill="both", expand=True)
        self.nb = ttk.Notebook(corpo)
        self.nb.pack(fill="both", expand=True)
        aba_nota = ttk.Frame(self.nb, padding=(0, 10, 0, 0))
        aba_emp = ttk.Frame(self.nb, padding=(0, 10, 0, 0))
        self.nb.add(aba_nota, text="   Nova nota   ")
        self.nb.add(aba_emp, text="   Minha empresa   ")
        corpo = aba_nota  # o resto monta a aba "Nova nota"

        q1 = ttk.LabelFrame(corpo, text="  Dados da nota (o nº da NFS-e já vem preenchido)  ", padding=10)
        q1.pack(fill="x")
        for col in (1, 3, 5):
            q1.columnconfigure(col, weight=1)
        self._campo(q1, "Nº da NFS-e", "numero", 0, 0)
        self._campo(q1, "Nº da DPS", "numero_dps", 0, 2)
        self._campo(q1, "Série da DPS", "serie_dps", 0, 4)
        self._campo(q1, "Competência", "competencia", 1, 0)
        self._campo(q1, "Data/hora emissão", "data_hora", 1, 2, largura=3)

        q2 = ttk.LabelFrame(corpo, text="  Tomador do serviço (cliente)  ", padding=10)
        q2.pack(fill="x", pady=(12, 0))
        for col in (1, 3, 5):
            q2.columnconfigure(col, weight=1)
        self._campo(q2, "CNPJ/CPF", "t_cnpj", 0, 0)
        self._campo(q2, "Insc. Municipal", "t_im", 0, 2)
        self._campo(q2, "Telefone", "t_tel", 0, 4)
        self._campo(q2, "Nome/Empresa", "t_nome", 1, 0, largura=3)
        self._campo(q2, "E-mail", "t_email", 1, 4)
        self._campo(q2, "Endereço", "t_endereco", 2, 0, largura=5)
        self._campo(q2, "Município", "t_municipio", 3, 0)
        self._campo(q2, "UF", "t_uf", 3, 2)
        self._campo(q2, "CEP", "t_cep", 3, 4)
        self._campo(q2, "Cód. IBGE", "t_ibge", 4, 0)
        barra_contr = ttk.Frame(q2)
        barra_contr.grid(row=4, column=2, columnspan=4, sticky="e")
        ttk.Button(barra_contr, text="Contratantes Salvos", command=self._abrir_contratantes).pack(side="right")
        ttk.Button(barra_contr, text="Salvar Contratante", command=self._salvar_contratante).pack(side="right", padx=8)

        q3 = ttk.LabelFrame(corpo, text="  Serviço e valores  ", padding=10)
        q3.pack(fill="both", expand=True, pady=(12, 0))
        for col in (1, 3, 5):
            q3.columnconfigure(col, weight=1)
        ttk.Label(q3, text="Descrição do\nserviço").grid(row=0, column=0, sticky="nw", padx=(0, 6), pady=4)
        self.txt_desc = tk.Text(q3, height=3, wrap="word", font=("Segoe UI", 10),
                                relief="solid", borderwidth=1)
        self.txt_desc.grid(row=0, column=1, columnspan=5, sticky="ew", padx=(0, 14), pady=4)
        self.lbl_cont_desc = ttk.Label(q3, text="")
        self.lbl_cont_desc.grid(row=0, column=6, sticky="ne")
        self.txt_desc.bind("<KeyRelease>", lambda e: self._limitar(self.txt_desc, LIMITE_DESCRICAO, self.lbl_cont_desc))
        ttk.Label(q3, text="Observação").grid(row=1, column=0, sticky="nw", padx=(0, 6), pady=4)
        self.txt_obs = tk.Text(q3, height=3, wrap="word", font=("Segoe UI", 10),
                               relief="solid", borderwidth=1)
        self.txt_obs.grid(row=1, column=1, columnspan=5, sticky="ew", padx=(0, 14), pady=4)
        self.lbl_cont_obs = ttk.Label(q3, text="")
        self.lbl_cont_obs.grid(row=1, column=6, sticky="ne")
        self.txt_obs.bind("<KeyRelease>", lambda e: self._limitar(self.txt_obs, LIMITE_OBS, self.lbl_cont_obs))
        self._campo(q3, "Valor (R$)", "valor", 2, 0)
        self._campo(q3, "Desc. incond. (R$)", "desc_incond", 2, 2)
        self._campo(q3, "Desc. cond. (R$)", "desc_cond", 2, 4)
        for chave in ("valor", "desc_incond", "desc_cond"):
            self.campos[chave].trace_add("write", lambda *a: self._atualizar_total())
        # se o usuário mudar o nº da NFS-e, o nº da DPS acompanha (a não ser que ele tenha editado a DPS)
        self._numero_anterior = ""
        self.campos["numero"].trace_add("write", self._sincronizar_dps)
        self._aba_empresa(aba_emp)

    def _rodape(self):
        rodape = ttk.Frame(self, padding=(16, 10, 16, 14))
        rodape.pack(fill="x")
        self.lbl_total = ttk.Label(rodape, text="", style="Total.TLabel")
        self.lbl_total.pack(side="left")
        ttk.Button(rodape, text="Gerar PDF", style="Principal.TButton",
                   command=self._gerar).pack(side="right")
        ttk.Button(rodape, text="Nova nota", command=self._limpar).pack(side="right", padx=10)
        ttk.Checkbutton(rodape, text="Abrir o PDF ao gerar",
                        variable=self.abrir_ao_gerar).pack(side="right", padx=10)

    # ---------- ações ----------
    def _preencher_padrao(self):
        agora = datetime.now()
        proximo = str(ler_ultimo_numero() + 1)
        self.campos["numero"].set(proximo)      # número da NFS-e automático
        self.campos["numero_dps"].set(proximo)  # a DPS acompanha o número da nota
        self.campos["serie_dps"].set(self.campos["e_serie"].get() or SERIE_DPS_PADRAO)
        self.campos["competencia"].set(agora.strftime("%d/%m/%Y"))
        self.campos["data_hora"].set(agora.strftime("%d/%m/%Y %H:%M"))
        self.campos["t_municipio"].set(self.campos["e_mun"].get())
        self.campos["t_uf"].set(self.campos["e_uf"].get())
        self.campos["t_ibge"].set(IBGE_PADRAO)
        self.campos["valor"].set("0,00")
        self.campos["desc_incond"].set("0,00")
        self.campos["desc_cond"].set("0,00")
        self.txt_obs.delete("1.0", "end")
        self.txt_obs.insert("1.0", OBS_PADRAO)
        self._limitar(self.txt_desc, LIMITE_DESCRICAO, self.lbl_cont_desc)
        self._limitar(self.txt_obs, LIMITE_OBS, self.lbl_cont_obs)

    def _aba_empresa(self, aba):
        q4 = ttk.LabelFrame(aba, text="  Dados da sua empresa (prestador do serviço) - preencha uma vez  ", padding=10)
        q4.pack(fill="x")
        for col in (1, 3, 5):
            q4.columnconfigure(col, weight=1)
        self._campo(q4, "Nome/Empresa", "e_nome", 0, 0, largura=3)
        self._campo(q4, "CNPJ", "e_cnpj", 0, 4)
        self._campo(q4, "Insc. Municipal", "e_im", 1, 0)
        self._campo(q4, "Telefone", "e_tel", 1, 2)
        self._campo(q4, "E-mail", "e_email", 1, 4)
        self._campo(q4, "Endereço", "e_end", 2, 0, largura=5)
        self._campo(q4, "Município", "e_mun", 3, 0)
        self._campo(q4, "UF", "e_uf", 3, 2)
        self._campo(q4, "CEP", "e_cep", 3, 4)
        self._campo(q4, "Simples Nac.", "e_simples", 4, 0, largura=5)
        self._campo(q4, "Regime apur.", "e_regime", 5, 0, largura=5)

        q5 = ttk.LabelFrame(aba, text="  Serviço padrão (aparece em todas as notas)  ", padding=10)
        q5.pack(fill="x", pady=(12, 0))
        for col in (1, 3):
            q5.columnconfigure(col, weight=1)
        self._campo(q5, "Cód. Trib. Nacional", "e_cod_nac", 0, 0, largura=3)
        self._campo(q5, "Cód. Trib. Municipal", "e_cod_mun", 1, 0, largura=3)
        self._campo(q5, "Local da prestação", "e_local", 2, 0)
        self._campo(q5, "Série da DPS", "e_serie", 2, 2)

        q6 = ttk.LabelFrame(aba, text="  Logo da empresa (opcional, aparece no canto do PDF)  ", padding=10)
        q6.pack(fill="x", pady=(12, 0))
        self.campos["e_logo"] = tk.StringVar()
        ttk.Button(q6, text="Escolher logo...", command=self._escolher_logo).pack(side="left")
        ttk.Button(q6, text="Remover logo", command=lambda: self.campos["e_logo"].set("")).pack(side="left", padx=8)
        ttk.Label(q6, textvariable=self.campos["e_logo"]).pack(side="left", padx=8)
        ttk.Button(aba, text="Salvar dados da empresa", style="Principal.TButton",
                   command=self._salvar_empresa_msg).pack(anchor="e", pady=(14, 0))

    def _escolher_logo(self):
        caminho = filedialog.askopenfilename(title="Escolha o logo da empresa",
                                             filetypes=[("Imagens", "*.png *.jpg *.jpeg"), ("Todos", "*.*")])
        if caminho:
            self.campos["e_logo"].set(caminho)

    def _carregar_empresa(self):
        salvos = ler_json(os.path.join(PASTA_PROGRAMA, ARQUIVO_EMPRESA))
        padrao = {"e_simples": SIMPLES_PADRAO, "e_regime": REGIME_PADRAO, "e_serie": SERIE_DPS_PADRAO}
        for chave, valor in {**padrao, **salvos}.items():
            if chave in self.campos:
                self.campos[chave].set(str(valor))

    def _salvar_empresa(self):
        dados = {k: v.get().strip() for k, v in self.campos.items() if k.startswith("e_")}
        salvar_json(os.path.join(PASTA_PROGRAMA, ARQUIVO_EMPRESA), dados)

    def _salvar_empresa_msg(self):
        self._salvar_empresa()
        messagebox.showinfo("Pronto!", "Dados da empresa salvos. Agora é só ir na aba 'Nova nota'.")

    # ---------- contratantes salvos ----------
    def _banco(self):
        if getattr(self, "_db", None) is None:
            self._db = BancoContratantes(os.path.join(PASTA_PROGRAMA, ARQUIVO_BANCO))
        return self._db

    def _dados_contratante_tela(self):
        g = lambda chave: self.campos[chave].get().strip()
        return {
            "doc": so_digitos(g("t_cnpj")), "nome": g("t_nome"), "inscricao_municipal": g("t_im"),
            "telefone": g("t_tel"), "email": g("t_email"), "endereco": g("t_endereco"),
            "municipio": g("t_municipio"), "uf": g("t_uf").upper(), "cep": g("t_cep"), "ibge": g("t_ibge"),
            "descricao": self.txt_desc.get("1.0", "end-1c").strip(),
            "observacao": self.txt_obs.get("1.0", "end-1c").strip(),
        }

    def _salvar_contratante(self):
        dados = self._dados_contratante_tela()
        if not dados["nome"]:
            messagebox.showwarning("Atenção", "Preencha o Nome/Empresa do contratante antes de salvar.")
            return
        if len(dados["doc"]) not in (11, 14):
            messagebox.showwarning("Atenção", "Informe o CPF (11 números) ou o CNPJ (14 números) do contratante.")
            return
        try:
            banco = self._banco()
            existente = banco.buscar_por_doc(dados["doc"])
            if existente:
                if not messagebox.askyesno("Contratante já cadastrado",
                                           f"{existente['nome']}\nCPF/CNPJ {formatar_doc(existente['doc'])}\n\n"
                                           "Este contratante já está salvo. Deseja atualizar o cadastro "
                                           "com os dados que estão na tela?"):
                    return
                banco.atualizar(existente["id"], dados)
                messagebox.showinfo("Pronto!", f"Cadastro atualizado:\n{dados['nome']}")
            else:
                banco.inserir(dados)
                messagebox.showinfo("Pronto!", f"Contratante salvo:\n{dados['nome']}")
        except (sqlite3.Error, OSError, ValueError) as erro:
            messagebox.showerror("Erro", f"Não foi possível salvar o contratante:\n{erro}")

    def _abrir_contratantes(self):
        try:
            JanelaContratantes(self, self._banco(), self._aplicar_contratante)
        except (sqlite3.Error, OSError) as erro:
            messagebox.showerror("Erro", f"Não foi possível abrir os contratantes:\n{erro}")

    def _aplicar_contratante(self, registro):
        """Preenche o formulário com o contratante escolhido (data, horário e valor ficam como estão)."""
        mapa = {"t_cnpj": formatar_doc(registro["doc"]), "t_nome": registro["nome"],
                "t_im": registro["inscricao_municipal"], "t_tel": registro["telefone"],
                "t_email": registro["email"], "t_endereco": registro["endereco"],
                "t_municipio": registro["municipio"], "t_uf": registro["uf"],
                "t_cep": registro["cep"], "t_ibge": registro["ibge"]}
        for chave, valor in mapa.items():
            self.campos[chave].set(valor or "")
        if registro.get("descricao"):
            self.txt_desc.delete("1.0", "end")
            self.txt_desc.insert("1.0", registro["descricao"])
            self._limitar(self.txt_desc, LIMITE_DESCRICAO, self.lbl_cont_desc)
        if registro.get("observacao"):
            self.txt_obs.delete("1.0", "end")
            self.txt_obs.insert("1.0", registro["observacao"])
            self._limitar(self.txt_obs, LIMITE_OBS, self.lbl_cont_obs)
        if getattr(self, "nb", None) is not None:
            self.nb.select(0)
        self._atualizar_total()
        messagebox.showinfo("Contratante carregado",
                            f"{registro['nome']}\n\nAgora é só conferir a data, o horário e o valor do serviço.")

    def _abrir_pasta(self):
        pasta = os.path.join(PASTA_PROGRAMA, PASTA_SAIDA)
        os.makedirs(pasta, exist_ok=True)
        abrir_arquivo(pasta)

    def _sincronizar_dps(self, *args):
        novo = self.campos["numero"].get()
        if self.campos["numero_dps"].get() in ("", self._numero_anterior):
            self.campos["numero_dps"].set(novo)
        self._numero_anterior = novo

    def _limitar(self, caixa, limite, rotulo):
        """Corta o que passar do limite de caracteres e mostra o contador."""
        texto = caixa.get("1.0", "end-1c")
        if len(texto) > limite:
            caixa.delete(f"1.0+{limite}c", "end")
            texto = caixa.get("1.0", "end-1c")
        rotulo.config(text=f"{len(texto)}/{limite}")

    def _valor(self, chave):
        return ler_numero(self.campos[chave].get())

    def _atualizar_total(self):
        try:
            liquido = max(self._valor("valor") - self._valor("desc_incond") - self._valor("desc_cond"), 0.0)
            self.lbl_total.config(text=f"Valor líquido da NFS-e: {reais(liquido)}")
        except ValueError:
            self.lbl_total.config(text="Valor líquido da NFS-e: confira os valores")

    def _limpar(self):
        if not messagebox.askyesno("Nova nota", "Apagar os dados da tela para fazer uma nova nota?"):
            return
        for chave, var in self.campos.items():
            if not chave.startswith("e_"):  # os dados da empresa não são apagados
                var.set("")
        self.txt_desc.delete("1.0", "end")
        self._preencher_padrao()
        self._atualizar_total()

    def _gerar(self):
        f = {k: v.get().strip() for k, v in self.campos.items()}
        descricao = self.txt_desc.get("1.0", "end").strip()
        obs = self.txt_obs.get("1.0", "end").strip()

        if f["e_nome"] == "" or f["e_cnpj"] == "":
            self.nb.select(1)
            messagebox.showwarning("Atenção", "Preencha o nome e o CNPJ da sua empresa na aba 'Minha empresa'.")
            return
        if f["t_nome"] == "":
            messagebox.showwarning("Atenção", "Preencha o Nome/Empresa do tomador.")
            return
        if descricao == "":
            messagebox.showwarning("Atenção", "Preencha a descrição do serviço.")
            return
        try:
            valor = self._valor("valor")
            desc_incond = self._valor("desc_incond")
            desc_cond = self._valor("desc_cond")
        except ValueError:
            messagebox.showwarning("Atenção", "Confira os valores. Exemplo: 1.172,15")
            return
        if valor <= 0:
            messagebox.showwarning("Atenção", "Informe o valor do serviço.")
            return
        if "dd/mm/aaaa" in obs:
            if not messagebox.askyesno("Observação", "A observação ainda tem 'dd/mm/aaaa'.\n"
                                       "Gerar o PDF assim mesmo?"):
                return

        municipio = f["t_municipio"]
        if municipio and f["t_uf"]:
            municipio = f"{municipio} - {f['t_uf'].upper()}"

        dados = {
            "numero": f["numero"],
            "numero_dps": f["numero_dps"] or f["numero"],
            "serie_dps": f["serie_dps"],
            "competencia": f["competencia"],
            "data_hora": f["data_hora"],
            "tomador": {
                "cnpj": vazio_vira_traco(f["t_cnpj"]),
                "inscricao_municipal": vazio_vira_traco(f["t_im"]),
                "telefone": vazio_vira_traco(f["t_tel"]),
                "nome": f["t_nome"],
                "email": vazio_vira_traco(f["t_email"]),
                "endereco": vazio_vira_traco(f["t_endereco"]),
                "municipio": vazio_vira_traco(municipio),
                "ibge_cep": f"{vazio_vira_traco(f['t_ibge'])} / {vazio_vira_traco(f['t_cep'])}",
            },
            "descricao": descricao,
            "obs": obs,
            "valor": valor,
            "desc_incond": desc_incond,
            "desc_cond": desc_cond,
        }

        mun_emp = f["e_mun"]
        if mun_emp and f["e_uf"]:
            mun_emp = f"{mun_emp} - {f['e_uf'].upper()}"
        dados["prestador"] = {
            "emitente": "Prestador do Serviço", "cnpj": f["e_cnpj"],
            "inscricao_municipal": vazio_vira_traco(f["e_im"]), "telefone": vazio_vira_traco(f["e_tel"]),
            "nome": f["e_nome"], "email": vazio_vira_traco(f["e_email"]), "endereco": vazio_vira_traco(f["e_end"]),
            "municipio": vazio_vira_traco(mun_emp), "cep": vazio_vira_traco(f["e_cep"]),
            "simples": vazio_vira_traco(f["e_simples"]), "regime_sn": vazio_vira_traco(f["e_regime"]),
        }
        dados["fixos"] = {
            "cod_nacional": vazio_vira_traco(f["e_cod_nac"]), "cod_municipal": vazio_vira_traco(f["e_cod_mun"]),
            "local_prestacao": vazio_vira_traco(f["e_local"]), "mun_incidencia": vazio_vira_traco(f["e_local"]),
        }
        dados["logo"] = f["e_logo"]
        self._salvar_empresa()  # guarda os dados da empresa para a próxima vez

        agora = datetime.now()
        nome_arquivo = f"RPSe_{f['numero'] or 'sem-numero'}_{agora.strftime('%Y%m%d_%H%M%S')}.pdf"
        pasta = os.path.join(PASTA_PROGRAMA, PASTA_SAIDA)
        try:
            os.makedirs(pasta, exist_ok=True)
            caminho = os.path.join(pasta, nome_arquivo)
            gerar_pdf(dados, caminho)
        except Exception as erro:
            messagebox.showerror("Erro", f"Não foi possível gerar o PDF:\n{erro}")
            return

        if f["numero"].isdigit():
            salvar_ultimo_numero(int(f["numero"]))  # a próxima nota será este + 1

        if self.abrir_ao_gerar.get():
            abrir_arquivo(caminho)
        messagebox.showinfo("Pronto!", f"PDF salvo em:\n{caminho}")


if __name__ == "__main__":
    App().mainloop()
