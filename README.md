# Gerador de RPS-e (Rio de Janeiro)

Programa em Python, com janela, que gera em **PDF** o **RPS-e** (Recibo Provisório de Serviço, modelo **RPSe v1.0** da Prefeitura do Rio de Janeiro). Cada empresa cadastra seus próprios dados uma vez e emite os recibos com **numeração automática**.

> ⚠️ **Aviso:** esta ferramenta apenas monta o PDF no layout do RPS-e. Ela **não emite nota fiscal** e o documento gerado **não tem validade fiscal por si só**. A NFS-e oficial deve ser emitida pelos canais da Prefeitura / Portal Nacional da NFS-e.

## O que faz

- Janela simples (Tkinter) com duas abas: **Minha empresa** e **Nova nota**.
- Dados da empresa (prestador) preenchidos uma vez e **salvos** para as próximas notas.
- **Contratantes salvos**: botões *Salvar Contratante* e *Contratantes Salvos* guardam os clientes num banco SQLite (`contratantes.db`), com busca, edição e exclusão. Ao selecionar um cliente, o formulário é preenchido e só falta ajustar data, horário e valor.
- **Logo da empresa** opcional no canto do PDF.
- **Número da NFS-e automático**: continua de onde parou.
- Descrição do serviço com **limite de caracteres** e quebra de linha automática dentro da moldura do PDF.
- Cálculo do valor líquido com descontos condicionado e incondicionado.
- Botão **Abrir pasta das notas** e abertura automática do PDF gerado.
- Pode virar um **programa `.exe`** para Windows, que abre com dois cliques (sem precisar do Python no computador que vai usar).

## Requisitos

- Windows 10 ou 11 (o código também roda em outros sistemas com Python e Tkinter).
- Python 3.10 ou superior.
- Biblioteca [ReportLab](https://pypi.org/project/reportlab/).

## Como usar (com Python)

```bash
pip install reportlab
python gerador_rpse.py
```

1. Abra a aba **Minha empresa**, preencha os dados e clique em **Salvar dados da empresa**.
2. Na aba **Nova nota**, preencha o cliente, a descrição e o valor.
3. Clique em **Gerar PDF**.

## Como criar o programa (.exe) no Windows

1. Coloque `gerador_rpse.py` e `criar_exe.bat` na mesma pasta.
2. Dê dois cliques em `criar_exe.bat`. Ele instala o que falta (inclusive o Python, se necessário) e cria o programa **Gerador RPS-e** na Área de Trabalho.
3. Para usar outro ícone, coloque um arquivo `icone.ico` na pasta antes de rodar.

## Onde ficam os arquivos

| Rodando como | PDFs | Empresa, contador e contratantes |
|---|---|---|
| `python gerador_rpse.py` | pasta `notas`, ao lado do programa | `empresa.json`, `ultimo_numero.txt` e `contratantes.db`, ao lado do programa |
| `.exe` | `Documentos\Gerador RPS-e\notas` | `Documentos\Gerador RPS-e` |

## Limitações

- O layout segue o modelo **RPSe v1.0 do município do Rio de Janeiro**. Outros municípios usam outros modelos.
- Os textos fixos do modelo (por exemplo, tributação) seguem o padrão de uma empresa optante pelo Simples Nacional.

## Direitos de imagem

Os logotipos da NFS-e e da Prefeitura da Cidade do Rio de Janeiro pertencem aos seus respectivos titulares e aparecem apenas por fazerem parte do modelo do documento. Este projeto **não é afiliado** a nenhum órgão público.

## Licença

MIT. Veja o arquivo `LICENSE`.
