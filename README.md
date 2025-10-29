# Classificador de Documentos Rodoviários

Este projeto automatiza a classificação de documentos técnicos (PDF, Word e planilhas) relacionados a obras rodoviárias. O fluxo principal (`app.py`) percorre uma pasta de origem, extrai texto dos arquivos com OCR opcional e consulta múltiplas APIs de IA (Gemini, Groq e OpenRouter) até encontrar uma categoria adequada. O script de apoio (`falhas.py`) reprocessa itens que não foram classificados inicialmente, incluindo um fallback baseado em palavras-chave.

## Funcionalidades
- Varredura recursiva da pasta de origem e cópia do arquivo para a pasta de destino conforme a categoria encontrada.
- Suporte a múltiplas tentativas, alternando entre as APIs configuradas e registrando as respostas.
- Extração de texto de PDF, DOCX, XLS e XLSX, com OCR opcional para PDF com pouco texto.
- Reprocessamento de falhas com fallback por palavras-chave e pasta específica para itens sem classificação.
- Logs detalhados de classificação (`classificacao.log`) e reprocessamento (`reprocessamento.log`).

## Estrutura do Projeto
- `app.py`: fluxo principal de classificação automática.
- `falhas.py`: reprocessamento dos arquivos que falharam anteriormente.
- `classificacao.log` e `reprocessamento.log`: histórico de execuções.
- `.env`: chaves das APIs (não versionado).
- `requirements.txt`: dependências Python.

## Pré-requisitos
- Python 3.10 ou superior com `pip`.
- [Tesseract OCR](https://github.com/tesseract-ocr/tesseract) instalado e disponível no PATH.
- [Poppler](https://github.com/oschwartz10612/poppler-windows) para conversão de PDF em imagens (necessário para OCR).
- Acesso válido às APIs que serão usadas (Gemini, Groq, OpenRouter).

### Instalação opcional (Windows)
1. Instale o Tesseract: baixe o instalador oficial e marque a opção para adicionar ao PATH.
2. Instale o Poppler e inclua a pasta `bin` no PATH ou informe o caminho no código (ver comentário em `app.py`).
3. Se estiver usando WSL, os caminhos Windows são convertidos automaticamente por `converter_caminho_wsl`.

## Configuração
1. Crie e ative um ambiente virtual:
    ```bash
    python -m venv venv
    source venv/bin/activate  # Linux/WSL
    # venv\Scripts\activate   # Windows PowerShell
    ```
2. Instale as dependências:
    ```bash
    pip install -r requirements.txt
    ```
3. Crie um arquivo `.env` com as chaves de API disponíveis:
    ```ini
    GEMINI_API_KEY="sua_chave_principal"
    GEMINI_API_KEY_2="sua_chave_backup"
    GROQ_API_KEY="sua_chave_groq"
    OPENROUTER_API_KEY="sua_chave_openrouter"
    ```
   - O script funciona mesmo que apenas uma das chaves esteja definida; ele usa todas as APIs disponíveis.
4. Ajuste os caminhos no topo de `app.py` e `falhas.py`:
    ```python
    PASTA_ORIGEM = r"C:\Users\...\Downloads\BR-407-PE"
    PASTA_DESTINO = r"C:\Users\...\documentos_classificados"
    ```
   - Use cadeias raw (`r"..."`) para caminhos Windows.
   - No reprocessamento, `PASTA_NAO_CLASSIFICADOS` aponta para o local onde ficam os itens persistentes.

## Uso
### Classificação inicial
```bash
python app.py
```
- O script percorre a pasta de origem, lê o conteúdo e distribui os arquivos nas subpastas das categorias definidas em `CATEGORIAS_VALIDAS`.
- Falhas de leitura ou classificação são registradas e os arquivos permanecem na origem.

### Reprocessamento de falhas
```bash
python falhas.py
```
- Lê `classificacao.log`, tenta classificar novamente e usa um fallback por palavras-chave quando as APIs não respondem satisfatoriamente.
- Arquivos que ainda falham são copiados para `documentos_nao_classificados`.

## Categorias e Pastas
- `app.py` usa `CATEGORIAS_VALIDAS` para definir as pastas de destino (`Construção_Rodoviária`, `OAE`, `Rodovia_Normal`, `Nao_Classificado`).
- `falhas.py` define destinos customizados (`1_Construcao_Rodoviaria`, `2_OAE`, `3_Operacao_Rodoviaria`) e um fallback por palavras-chave.
- Ajuste as listas de alias, descrições e destinos conforme necessário para refletir seu acervo.

## Logs e Monitoramento
- `classificacao.log`: eventos da execução principal (sucessos, erros de leitura, falhas de API).
- `reprocessamento.log`: histórico do reprocessamento e do fallback por palavras-chave.
- Limpe ou compacte os logs periodicamente para manter o desempenho.

## Dicas e Solução de Problemas
- **OCR**: se o OCR não estiver retornando texto, verifique se o Tesseract está instalado e no PATH correto.
- **Poppler**: caso o `convert_from_path` falhe, configure `poppler_path` explicitamente (ver comentário em `ler_conteudo_arquivo`).
- **Limite de tokens**: arquivos muito grandes são truncados a cada API; ajuste o parâmetro `limite_conteudo` se necessário.
- **Pastas de origem/destino**: o script copia os arquivos classificados; revise os caminhos antes de executar para evitar cópia indevida.

## Próximos Passos Sugeridos
1. Adicionar testes automatizados para as funções de leitura e classificação.
2. Centralizar a configuração (caminhos e categorias) em um arquivo dedicado ou arquivo YAML/JSON.
3. Incluir uma interface simples (CLI ou web) para acompanhar o progresso da classificação.

