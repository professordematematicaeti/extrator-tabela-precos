# Extrator de tabelas de preço (protótipo)

PDF do fornecedor -> planilha com produto, variação e preço, com conferência humana só no que tem dúvida.

## Como funciona
1. **Leitura pela IA**: transcreve o PDF em JSON (`preco` como impresso; errata e promoções à parte).
2. **Segunda leitura sem IA generativa**: texto do PDF (pdfplumber) e OCR (Tesseract) na página digitalizada.
3. **Regras em código**: divergência entre leituras, errata, validade, proporção entre grades, formato.
4. **Planilha**: abas Preços, Revisão, Importação, Condições e Controle.

## Rodar
    pip install -r requirements.txt      # instale também: tesseract-ocr e poppler-utils
    python extrator.py Case_IA_Tabela_de_Precos_Exemplo.pdf
    ANTHROPIC_API_KEY=... python extrator.py tabela.pdf --ao-vivo

## Transparência e limites
- `leitura_ia.json` é a leitura feita pelo Claude em uma conversa e salva para reproduzir o resultado sem chave de API.
- O modo `--ao-vivo` **não foi testado** (não havia chave no ambiente de desenvolvimento).
- A segunda leitura e a identificação da página em duas colunas são específicas deste layout.
  Para outros fornecedores, o plano é usar uma segunda leitura por outro modelo.
- O limite de 12% na proporção entre grades foi calibrado em um único exemplo.

## Ferramentas
Python, Claude, pdfplumber, Tesseract (pytesseract), pdf2image, openpyxl.
