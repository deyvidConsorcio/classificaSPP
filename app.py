# -*- coding: utf-8 -*-
import os
import shutil
import google.generativeai as genai
import groq
import openai # Importa a biblioteca do OpenAI, usada para o OpenRouter
import re
import time
import platform
from datetime import datetime
from PyPDF2 import PdfReader
from dotenv import load_dotenv
import pytesseract
from pdf2image import convert_from_path
import pandas as pd
import docx


# from categoria_utils import (
#     carregar_categorias,
#     classificar_por_palavras_chave, # Esta função não parece estar sendo usada na função main()
#     criar_mapa_alias,
#     interpretar_resposta_ia,
#     montar_prompt_classificacao,
# )

# --- CONFIGURAÇÃO ---
PASTA_ORIGEM = r"C:\Users\Deyvid\Downloads\BR-407-PE"
PASTA_DESTINO = r"C:\Users\Deyvid\Documents\OneDrive - DNIT\1-CDs\BR-407-PE\documentos_classificados"
LOG_FILE = "classificacao.log"
MAX_TENTATIVAS = 3



EXTENSOES_VALIDAS = ('.pdf', '.docx', '.xls', '.xlsx')


# Define manualmente as categorias válidas para verificação de arquivos e pastas.
# Os nomes canônicos (usados para criar pastas) não devem ter espaços.
CATEGORIAS_VALIDAS = ["Construção_Rodoviária", "OAE", "Rodovia_Normal", "Nao_Classificado"]
# ------------------------------------

def registrar_log(mensagem):
    """Registra uma mensagem no arquivo de log com data e hora."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(LOG_FILE, 'a', encoding='utf-8') as f:
        f.write(f"[{timestamp}] {mensagem}\n")

def converter_caminho_wsl(caminho_windows):
    """Converte um caminho do Windows para o formato WSL se estiver rodando em Linux."""
    if platform.system() == "Linux" and re.match(r"^[A-Za-z]:\\", caminho_windows):
        drive = caminho_windows[0].lower()
        resto_caminho = caminho_windows[2:].replace("\\", "/")
        return f"/mnt/{drive}{resto_caminho}"
    return caminho_windows

def get_api_keys():
    """Obtém as chaves das APIs do arquivo .env."""
    gemini_key_1 = os.getenv("GEMINI_API_KEY")
    gemini_key_2 = os.getenv("GEMINI_API_KEY_2")
    groq_key = os.getenv("GROQ_API_KEY")
    openrouter_key = os.getenv("OPENROUTER_API_KEY")
    return gemini_key_1, gemini_key_2, groq_key, openrouter_key

def sanitizar_nome(nome):
    """Limpa um nome para ser um nome de pasta válido."""
    # Remove caracteres inválidos e substitui espaços por underscore
    nome_limpo = re.sub(r'[\\/*?:"<>|]', "", nome)
    return nome_limpo.replace(" ", "_")

def ler_conteudo_arquivo(caminho_arquivo):
    """Lê o conteúdo de diversos tipos de arquivos, com suporte a OCR."""
    print("  - Lendo conteúdo do arquivo...")
    if os.path.basename(caminho_arquivo).startswith('~$'):
        print("  - AVISO: Ignorando arquivo temporário do Office.")
        return None
        
    conteudo = ""
    extensao = os.path.splitext(caminho_arquivo)[1].lower()
    try:
        if extensao == '.pdf':
            with open(caminho_arquivo, 'rb') as f:
                reader = PdfReader(f)
                for page in reader.pages:
                    conteudo += page.extract_text() or ""
            # Tenta OCR se o conteúdo extraído for muito curto
            if len(conteudo.strip()) < 200:
                print("  - Texto extraído curto. Tentando OCR...")
                # Você pode precisar do poppler_path aqui se não estiver no PATH do sistema
                # paginas_imagem = convert_from_path(caminho_arquivo, poppler_path=r"C:\caminho\para\poppler\bin")
                paginas_imagem = convert_from_path(caminho_arquivo)
                conteudo_ocr = "".join(pytesseract.image_to_string(p, lang='por') + "\n" for p in paginas_imagem)
                if len(conteudo_ocr.strip()) > len(conteudo.strip()):
                    print("  - OCR obteve mais texto.")
                    conteudo = conteudo_ocr
        elif extensao in ['.xls', '.xlsx']:
            xls = pd.ExcelFile(caminho_arquivo)
            for sheet_name in xls.sheet_names:
                df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
                if not df.empty:
                    conteudo += f"--- Planilha: {sheet_name} ---\n{df.to_string(index=False)}\n\n"
        elif extensao == '.docx':
            document = docx.Document(caminho_arquivo)
            conteudo = "\n".join(para.text for para in document.paragraphs)
            
        return conteudo.strip() or None
        
    except Exception as e:
        print(f"  - ERRO ao ler o arquivo '{os.path.basename(caminho_arquivo)}': {e}.")
        registrar_log(f"ERRO_LEITURA: {caminho_arquivo} | Erro: {e}")
        return None

# --- Funções Substitutas do categoria_utils ---

def get_configuracao_categorias():
    """Define as categorias e o mapa de alias manualmente."""
    # Define a estrutura principal de categorias.
    # Os nomes canônicos (chaves) são usados para criar as pastas.
    categorias = {
        "Construção_Rodoviária": {
            "descricao": "Documentos relacionados a projetos, construção e manutenção de estradas e rodovias.",
            "alias": ["Construção Rodoviária", "Estradas", "Rodovia"]
        },
        "OAE": {
            "descricao": "Documentos sobre Obras de Arte Especiais, como pontes, viadutos e túneis.",
            "alias": ["OAE", "Pontes", "Viadutos", "Tuneis"]
        },
        "Rodovia_Normal": {
            "descricao": "Documentos gerais sobre a operação normal da rodovia, sinalização, tráfego, etc., que não sejam grandes construções ou OAEs.",
            "alias": ["Rodovia Normal", "Sinalização", "Tráfego"]
        }
    }
    
    # Cria um mapa de alias reverso para interpretação
    # Ex: "ponte" -> "OAE", "rodovia" -> "Construção_Rodoviária"
    alias_map = {}
    for nome_canonic, config in categorias.items():
        # Adiciona o nome canônico (ex: "OAE")
        alias_map[nome_canonic.lower()] = nome_canonic
        # Adiciona os alias (ex: "Pontes")
        for alias in config.get("alias", []):
            alias_map[alias.lower().replace(" ", "_")] = nome_canonic
            alias_map[alias.lower()] = nome_canonic # Com espaço
            
    # Garante que os nomes das categorias válidas estejam no mapa
    alias_map["construção_rodoviária"] = "Construção_Rodoviária"
    alias_map["oae"] = "OAE"
    alias_map["rodovia_normal"] = "Rodovia_Normal"
    alias_map["nao_classificado"] = "Nao_Classificado"
    alias_map["não_classificado"] = "Nao_Classificado"
    
    return categorias, alias_map

def montar_prompt_classificacao(conteudo, categorias, limite_conteudo=10000):
    """Cria o prompt para a IA classificar o documento."""
    
    # Trunca o conteúdo para evitar exceder limites da API
    if len(conteudo) > limite_conteudo:
        conteudo = conteudo[:limite_conteudo] + "\n... (conteúdo truncado)"
        
    # Lista as categorias para a IA
    lista_categorias = []
    for nome, config in categorias.items():
        lista_categorias.append(f"- {nome}: {config['descricao']}")
    
    categorias_str = "\n".join(lista_categorias)
    
    prompt = f"""
    **Tarefa:** Você é um assistente de engenharia civil especializado em infraestrutura de transportes (DNIT/SICRO).
    Sua tarefa é classificar o documento abaixo em UMA das seguintes categorias:

    {categorias_str}
    - Nao_Classificado: Se o documento não se encaixa em nenhuma das categorias acima.

    **Instruções:**
    1.  Analise o conteúdo do documento.
    2.  Responda APENAS com o nome exato da categoria (ex: "OAE", "Construção_Rodoviária", "Nao_Classificado").
    3.  Não inclua nenhuma outra palavra, explicação ou pontuação na sua resposta.

    **Conteúdo do Documento:**
    ---
    {conteudo}
    ---

    **Categoria (responda apenas com o nome):**
    """
    return prompt

def interpretar_resposta_ia(resposta, alias_map):
    """Interpreta a resposta da IA e retorna a categoria canônica."""
    if not resposta:
        return None
        
    # Limpa a resposta: remove espaços extras, converte para minúsculo, substitui espaço por underscore
    resposta_limpa = resposta.strip().lower().replace(" ", "_").replace(".", "")
    
    # Tenta correspondência direta com o mapa de alias (que já contém minúsculas e underscores)
    if resposta_limpa in alias_map:
        return alias_map[resposta_limpa]
        
    # Tenta varrer o mapa de alias para ver se a resposta *contém* um alias
    
    for alias, categoria_canonica in alias_map.items():
        if alias in resposta_limpa:
            print(f"  - AVISO: Resposta da IA ('{resposta}') continha alias '{alias}'. Mapeando para '{categoria_canonica}'.")
            return categoria_canonica

    print(f"  - ERRO: Resposta da IA não reconhecida: '{resposta}' (Limpa: '{resposta_limpa}')")
    return "Nao_Classificado" # Se não entender a resposta, classifica como não classificado

# --- Funções de API (Sem alterações, mas definições de função ajustadas) ---

def classificar_com_gemini(conteudo, modelo, categorias, alias_map):
    """Tenta classificar o documento usando um modelo Gemini."""
    try:
        prompt = montar_prompt_classificacao(conteudo, categorias, limite_conteudo=15000)
        response = modelo.generate_content(prompt)
        return interpretar_resposta_ia(response.text, alias_map)
    except Exception as e:
        print(f"  - ERRO na API do Gemini: {e}")
        return None

def classificar_com_groq(conteudo, cliente, categorias, alias_map):
    """Tenta classificar o documento usando a API do Groq."""
    try:
        prompt = montar_prompt_classificacao(conteudo, categorias, limite_conteudo=8000)
        chat_completion = cliente.chat.completions.create(
            messages=[{"role": "user", "content": prompt}],
            model="mixtral-8x7b-32768", 
        )
        resposta = chat_completion.choices[0].message.content.strip()
        return interpretar_resposta_ia(resposta, alias_map)
    except Exception as e:
        print(f"  - ERRO na API do Groq: {e}")
        return None

def classificar_com_openrouter(conteudo, cliente, categorias, alias_map):
    """Tenta classificar o documento usando a API do OpenRouter."""
    try:
        prompt = montar_prompt_classificacao(conteudo, categorias, limite_conteudo=4000)
        chat_completion = cliente.chat.completions.create(
            extra_headers={
                "HTTP-Referer": "http://localhost", 
                "X-Title": "Classificador de Documentos",
            },
            messages=[{"role": "user", "content": prompt}],
            model="mistralai/mistral-7b-instruct",
        )
        resposta = chat_completion.choices[0].message.content.strip()
        return interpretar_resposta_ia(resposta, alias_map)
    except Exception as e:
        print(f"  - ERRO na API do OpenRouter: {e}")
        return None

def main():
    """Função principal que orquestra a classificação inicial."""
    load_dotenv()
    registrar_log("--- INÍCIO DA EXECUÇÃO DO SCRIPT DE CLASSIFICAÇÃO ---")
    print("--- Sistema de Classificação de Documentos (Multi-API) ---")

    pasta_origem_final = converter_caminho_wsl(PASTA_ORIGEM)
    pasta_destino_final = converter_caminho_wsl(PASTA_DESTINO)
    
    gemini_key_1, gemini_key_2, groq_key, openrouter_key = get_api_keys()
    
    api_clients = []
    # Configuração das APIs
    if gemini_key_1:
        try:
            api_clients.append({'name': 'Gemini_1', 'type': 'gemini', 'client': genai.GenerativeModel('gemini-2.5-flash'), 'key': gemini_key_1})
            print("API do Gemini 1 (gemini-2.5-flash) configurada.")
        except Exception as e: print(f"ERRO ao configurar Gemini 1: {e}")
    if gemini_key_2:
        try:
            api_clients.append({'name': 'Gemini_2', 'type': 'gemini', 'client': genai.GenerativeModel('gemini-2.5-flash'), 'key': gemini_key_2})
            print("API do Gemini 2 (gemini-2.5-flash) configurada.")
        except Exception as e: print(f"ERRO ao configurar Gemini 2: {e}")
    if groq_key:
        try:
            api_clients.append({'name': 'Groq', 'type': 'groq', 'client': groq.Groq(api_key=groq_key)})
            print("API do Groq configurada.")
        except Exception as e: print(f"ERRO ao configurar Groq: {e}")
    if openrouter_key:
        try:
            cliente_openrouter = openai.OpenAI(base_url="https://openrouter.ai/api/v1", api_key=openrouter_key)
            api_clients.append({'name': 'OpenRouter', 'type': 'openrouter', 'client': cliente_openrouter})
            print("API do OpenRouter configurada.")
        except Exception as e: print(f"ERRO ao configurar OpenRouter: {e}")

    if not api_clients:
        print("ERRO CRÍTICO: Nenhuma API pôde ser configurada.")
        return

    if not os.path.isdir(pasta_origem_final):
        print(f"ERRO CRÍTICO: A pasta de origem '{pasta_origem_final}' não existe.")
        registrar_log(f"ERRO_CRITICO: Pasta de origem não encontrada: {pasta_origem_final}")
        return
    os.makedirs(pasta_destino_final, exist_ok=True)

    # <<< PARCEIRO DE PROGRAMAÇÃO: INÍCIO DA OBSERVAÇÃO >>>
    # Ponto de atenção 3 (RESOLVIDO):
    # As categorias e o mapa de alias agora são carregados manualmente
    # usando a função local get_configuracao_categorias().
    # <<< PARCEIRO DE PROGRAMAÇÃO: FIM DA OBSERVAÇÃO >>>
    
    print("Carregando configuração de categorias...")
    categorias, alias_map = get_configuracao_categorias()
    # CATEGORIAS_VALIDAS já está definida globalmente no topo do arquivo.
    print(f"Categorias carregadas: {list(categorias.keys())}")


    arquivos_a_processar = []
    print("\nProcurando arquivos...")
    for root, _, files in os.walk(pasta_origem_final):
        for file in files:
            if file.lower().endswith(EXTENSOES_VALIDAS) and not file.startswith('~'):
                arquivos_a_processar.append(os.path.join(root, file))

    if not arquivos_a_processar:
        print("Nenhum arquivo compatível encontrado para classificar.")
        return
        
    start_api_index = 0
    arquivos_falhados = []

    for i, caminho_origem in enumerate(arquivos_a_processar):
        nome_arquivo = os.path.basename(caminho_origem)
        print(f"\n[{i+1}/{len(arquivos_a_processar)}] Processando: '{caminho_origem}'")

        # <<< PARCEIRO DE PROGRAMAÇÃO: INÍCIO DA OBSERVAÇÃO >>>
        # Ponto de atenção 4 (RESOLVIDO):
        # A linha abaixo foi descomentada pois CATEGORIAS_VALIDAS
        # foi definida manualmente no início do arquivo.
        # <<< PARCEIRO DE PROGRAMAÇÃO: FIM DA OBSERVAÇÃO >>>
        
        # Verifica se o arquivo já existe em alguma das pastas de categoria
        # Usa sanitizar_nome para garantir que o nome da categoria corresponde ao nome da pasta
        pastas_destino_existentes = [sanitizar_nome(cat) for cat in CATEGORIAS_VALIDAS]
        if any(os.path.exists(os.path.join(pasta_destino_final, cat_pasta, nome_arquivo)) for cat_pasta in pastas_destino_existentes):
            print("  - AVISO: Arquivo já classificado.")
            continue

        conteudo = ler_conteudo_arquivo(caminho_origem)
        if not conteudo:
            arquivos_falhados.append(caminho_origem)
            continue
            
        categoria = None
        tentativa = 1
        while categoria is None and tentativa <= MAX_TENTATIVAS:
            print(f"  - Tentativa #{tentativa}/{MAX_TENTATIVAS}.")
            for j in range(len(api_clients)):
                api_info = api_clients[(start_api_index + j) % len(api_clients)]
                print(f"    - Usando API: {api_info['name']}")
                
                # <<< PARCEIRO DE PROGRAMAÇÃO: INÍCIO DA OBSERVAÇÃO >>>
                # Ponto de atenção 5 (RESOLVIDO):
                # As variáveis 'categorias' e 'alias_map' estão sendo
                # passadas para as funções de classificação.
                # <<< PARCEIRO DE PROGRAMAÇÃO: FIM DA OBSERVAÇÃO >>>
                
                try:
                    if api_info['type'] == 'gemini':
                        # Configura a chave específica para esta chamada
                        genai.configure(api_key=api_info['key']) 
                        categoria = classificar_com_gemini(conteudo, api_info['client'], categorias, alias_map)
                    elif api_info['type'] == 'groq':
                        categoria = classificar_com_groq(conteudo, api_info['client'], categorias, alias_map)
                    elif api_info['type'] == 'openrouter':
                        categoria = classificar_com_openrouter(conteudo, api_info['client'], categorias, alias_map)
                
                except Exception as e:
                    print(f"  - ERRO inesperado durante a classificação com {api_info['name']}: {e}")
                    registrar_log(f"ERRO_API: {api_info['name']} | Arquivo: {caminho_origem} | Erro: {e}")
                    categoria = None # Garante que não continue se der erro

                if categoria: 
                    print(f"    - API {api_info['name']} classificou como: {categoria}")
                    break # Sai do loop das APIs pois encontrou uma categoria
                else:
                    print(f"    - API {api_info['name']} não conseguiu classificar.")

            if categoria is None:
                if tentativa < MAX_TENTATIVAS:
                    print(f"  - Falha na tentativa {tentativa}. Aguardando 10s...")
                    time.sleep(10)
                tentativa += 1
            else:
                break # Sai do loop de tentativas pois já tem categoria

        # Se mesmo após as tentativas a categoria for None, define como Nao_Classificado
        if not categoria:
            print(f"  - FALHA: Não foi possível classificar o arquivo '{nome_arquivo}' após {MAX_TENTATIVAS} tentativas.")
            categoria = "Nao_Classificado" # Define a categoria padrão de falha
            registrar_log(f"FALHA: '{caminho_origem}' -> Movido para Nao_Classificado após {MAX_TENTATIVAS} tentativas.")
            arquivos_falhados.append(caminho_origem)
        
        # Move o arquivo para a pasta da categoria (incluindo Nao_Classificado)
        pasta_final = os.path.join(pasta_destino_final, sanitizar_nome(categoria))
        os.makedirs(pasta_final, exist_ok=True)
        caminho_destino = os.path.join(pasta_final, nome_arquivo)
        try:
            shutil.copy2(caminho_origem, caminho_destino)
            print(f"  - SUCESSO: Arquivo COPIADO para '{caminho_destino}'")
            if categoria != "Nao_Classificado":
                registrar_log(f"SUCESSO: '{caminho_origem}' -> COPIADO para '{caminho_destino}'")
        except Exception as e:
            registrar_log(f"ERRO_COPIA: '{caminho_origem}' -> Erro: {e}")
            print(f"  - ERRO AO COPIAR: {e}")
            
        # Gira o índice da API para a próxima iteração
        start_api_index = (start_api_index + 1) % len(api_clients)

    if arquivos_falhados:
        print("\n--- Relatório de Falhas na Classificação (Movidos para Nao_Classificado) ---")
        print("Os seguintes arquivos não puderam ser classificados automaticamente:")
        for arquivo_path in arquivos_falhados:
            print(f"- {arquivo_path}")
    
    registrar_log("--- FIM DA EXECUÇÃO DO SCRIPT DE CLASSIFICAÇÃO ---")
    print("\n--- Classificação concluída! ---")

if __name__ == "__main__":
    main()
