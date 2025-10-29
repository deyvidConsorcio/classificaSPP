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

# <<< PARCEIRO DE PROGRAMAÇÃO: INÍCIO DA OBSERVAÇÃO >>>
# A dependência de 'categoria_utils.py' foi removida.
# As funções necessárias foram adicionadas diretamente a este arquivo.
# <<< PARCEIRO DE PROGRAMAÇÃO: FIM DA OBSERVAÇÃO >>>
# from categoria_utils import (
#     carregar_categorias,
#     classificar_por_palavras_chave,
#     criar_mapa_alias,
#     interpretar_resposta_ia,
#     montar_prompt_classificacao,
# )

# --- CONFIGURAÇÃO ---
PASTA_ORIGEM = r"C:\Users\Deyvid\Documents\OneDrive - DNIT\1-CDs\BR-116 PE"
PASTA_DESTINO = r"C:\Users\Deyvid\Documents\OneDrive - DNIT\1-CDs\BR-116 PE\documentos_classificados"
PASTA_NAO_CLASSIFICADOS = os.path.join(PASTA_DESTINO, "documentos_nao_classificados") # Nova pasta para falhas
LOG_FILE_ORIGINAL = "classificacao.log"
LOG_FILE_REPROCESSO = "reprocessamento.log"
MAX_TENTATIVAS = 3
# --- Adicione as chaves no seu arquivo .env ---
# GEMINI_API_KEY_2="sua_segunda_chave_aqui"
# OPENROUTER_API_KEY="sua_chave_openrouter_aqui"

EXTENSOES_VALIDAS = ('.pdf', '.docx', '.xls', '.xlsx')

# --- Funções Substitutas do categoria_utils ---

def carregar_categorias():
    """Define as categorias e retorna a lista de dicionários."""
    # Retorna uma LISTA de dicionários, como o script de reprocessamento espera
    return [
        {
            "id": "Construção_Rodoviária",
            "descricao": "Documentos relacionados a projetos, construção e manutenção de estradas e rodovias.",
            "alias": ["Construção Rodoviária", "Estradas", "Rodovia"],
            "palavras_chave": ["terraplenagem", "pavimentação", "asfalto", "drenagem", "km ", "estaca ", "projeto executivo", "medição"],
            "destino": "1_Construcao_Rodoviaria" # Destino personalizado
        },
        {
            "id": "OAE",
            "descricao": "Documentos sobre Obras de Arte Especiais, como pontes, viadutos e túneis.",
            "alias": ["OAE", "Pontes", "Viadutos", "Tuneis", "Obra de Arte Especial"],
            "palavras_chave": ["ponte", "viaduto", "túnel", "viga", "pilar", "fundação", "estaiada", "passarela"],
            "destino": "2_OAE" # Destino personalizado
        },
        {
            "id": "Rodovia_Normal",
            "descricao": "Documentos gerais sobre a operação normal da rodovia, sinalização, tráfego, etc., que não sejam grandes construções ou OAEs.",
            "alias": ["Rodovia Normal", "Sinalização", "Tráfego", "Operação"],
            "palavras_chave": ["sinalização", "placa", "defensa", "acostamento", "tráfego", "conserva", "multa", "fiscalização"],
            "destino": "3_Operacao_Rodoviaria" # Destino personalizado
        }
    ]

def criar_mapa_alias(categorias_lista):
    """Cria um mapa reverso de alias para a categoria canônica (id)."""
    alias_map = {}
    for config in categorias_lista:
        nome_canonic = config["id"]
        # Adiciona o ID canônico
        alias_map[nome_canonic.lower()] = nome_canonic
        # Adiciona os alias
        for alias in config.get("alias", []):
            alias_map[alias.lower().replace(" ", "_")] = nome_canonic # Ex: "construção_rodoviária"
            alias_map[alias.lower()] = nome_canonic # Ex: "construção rodoviária"
    
    # Adiciona os alias de falha
    alias_map["nao_classificado"] = "Nao_Classificado"
    alias_map["não_classificado"] = "Nao_Classificado"
    return alias_map

def classificar_por_palavras_chave(conteudo, categorias_lista):
    """Faz um fallback de classificação baseado em contagem de palavras-chave."""
    conteudo_lower = conteudo.lower()
    scores = {cat["id"]: 0 for cat in categorias_lista}
    palavras_encontradas = {cat["id"]: [] for cat in categorias_lista}

    for cat in categorias_lista:
        for palavra in cat.get("palavras_chave", []):
            if palavra.lower() in conteudo_lower:
                scores[cat["id"]] += 1
                palavras_encontradas[cat["id"]].append(palavra)
    
    # Encontra a categoria com maior pontuação
    categoria_vencedora = None
    max_score = 0
    for cat_id, score in scores.items():
        if score > max_score:
            max_score = score
            categoria_vencedora = cat_id
    
    # Só retorna se tiver um mínimo de score (ex: 2 palavras)
    # Ajuste esse limite se necessário
    if max_score > 1 and categoria_vencedora:
        return {
            "categoria": categoria_vencedora,
            "palavras": list(set(palavras_encontradas[categoria_vencedora])) # Lista de palavras únicas
        }
    return None

def montar_prompt_classificacao(conteudo, categorias_lista, limite_conteudo=10000):
    """Cria o prompt para a IA classificar o documento."""
    
    # Trunca o conteúdo para evitar exceder limites da API
    if len(conteudo) > limite_conteudo:
        conteudo = conteudo[:limite_conteudo] + "\n... (conteúdo truncado)"
        
    # Lista as categorias para a IA
    lista_categorias_prompt = []
    for cat in categorias_lista:
        lista_categorias_prompt.append(f"- {cat['id']}: {cat['descricao']}")
    
    categorias_str = "\n".join(lista_categorias_prompt)
    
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
    # Isso é útil se a IA responder "A categoria é OAE." -> "a_categoria_é_oae"
    for alias, categoria_canonica in alias_map.items():
        # Verifica se o alias (com espaços ou _) está na resposta limpa
        alias_limpo = alias.replace(" ", "_")
        if alias_limpo in resposta_limpa:
            print(f"  - AVISO: Resposta da IA ('{resposta}') continha alias '{alias_limpo}'. Mapeando para '{categoria_canonica}'.")
            return categoria_canonica

    print(f"  - ERRO: Resposta da IA não reconhecida: '{resposta}' (Limpa: '{resposta_limpa}')")
    # Se não entender a resposta, retorna None para que o fallback de palavras-chave possa tentar
    return None 

# --- Funções do Script Principal ---

def registrar_log(mensagem, log_file):
    """Registra uma mensagem no arquivo de log especificado com data e hora."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(log_file, 'a', encoding='utf-8') as f:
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
    openrouter_key = os.getenv("OPENROUTER_API_KEY") # Nova chave
    return gemini_key_1, gemini_key_2, groq_key, openrouter_key

def sanitizar_nome(nome):
    """Limpa um nome para ser um nome de pasta válido."""
    return re.sub(r'[\\/*?:"<>|]', "", nome.replace(" ", "_"))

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
            if len(conteudo.strip()) < 200:
                print("  - Tentando OCR...")
                paginas_imagem = convert_from_path(caminho_arquivo)
                conteudo_ocr = "".join(pytesseract.image_to_string(p, lang='por') + "\n" for p in paginas_imagem)
                if len(conteudo_ocr.strip()) > len(conteudo.strip()):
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
        registrar_log(f"ERRO_LEITURA_REPROCESSO: {caminho_arquivo} | Erro: {e}", LOG_FILE_REPROCESSO)
        return None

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
            model="llama3-8b-8192",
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
            extra_headers={ # Headers necessários para a identificação no OpenRouter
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

def ler_arquivos_falhados_do_log():
    """Lê o log original e extrai caminhos de arquivos que falharam."""
    if not os.path.exists(LOG_FILE_ORIGINAL):
        print(f"Arquivo de log '{LOG_FILE_ORIGINAL}' não encontrado.")
        return []
    print(f"--- Lendo o arquivo de log '{LOG_FILE_ORIGINAL}' para encontrar falhas ---")
    arquivos_falhados = set()
    with open(LOG_FILE_ORIGINAL, 'r', encoding='utf-8') as f:
        for linha in f:
            # Captura falhas de classificação
            if "FALHA:" in linha:
                match = re.search(r"FALHA: '(.*?)'", linha)
                if match: arquivos_falhados.add(match.group(1).strip())
            # Captura falhas de leitura
            elif "ERRO_LEITURA:" in linha:
                match = re.search(r"ERRO_LEITURA:\s*(.*?)\s*\|", linha)
                if match: arquivos_falhados.add(match.group(1).strip())
            # Captura arquivos movidos para Nao_Classificado no script anterior
            elif "Movido para Nao_Classificado" in linha:
                 match = re.search(r"FALHA: '(.*?)' -> Movido para Nao_Classificado", linha)
                 if match: arquivos_falhados.add(match.group(1).strip())
                 
    print(f"--- {len(arquivos_falhados)} arquivos únicos encontrados para reprocessar ---")
    return list(arquivos_falhados)

def main():
    """Função principal que orquestra o reprocessamento."""
    load_dotenv()
    registrar_log("--- INÍCIO DA EXECUÇÃO DO REPROCESSADOR ---", LOG_FILE_REPROCESSO)
    print("--- Sistema de Reprocessamento de Falhas ---")

    pasta_destino_final = converter_caminho_wsl(PASTA_DESTINO)
    pasta_nao_classificados_final = converter_caminho_wsl(PASTA_NAO_CLASSIFICADOS)
    
    gemini_key_1, gemini_key_2, groq_key, openrouter_key = get_api_keys()
    
    api_clients = []
    if gemini_key_1:
        try:
            # genai.configure(api_key=gemini_key_1) # Configuração é feita por chamada
            api_clients.append({'name': 'Gemini_1', 'type': 'gemini', 'client': genai.GenerativeModel('gemini-1.5-flash'), 'key': gemini_key_1})
            print("API do Gemini 1 (gemini-1.5-flash) configurada.")
        except Exception as e: print(f"ERRO ao configurar Gemini 1: {e}")
    if gemini_key_2:
        try:
            # genai.configure(api_key=gemini_key_2) # Configuração é feita por chamada
            api_clients.append({'name': 'Gemini_2', 'type': 'gemini', 'client': genai.GenerativeModel('gemini-1.5-flash'), 'key': gemini_key_2})
            print("API do Gemini 2 (gemini-1.5-flash) configurada.")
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

    # <<< PARCEIRO DE PROGRAMAÇÃO: INÍCIO DA OBSERVAÇÃO >>>
    # As funções de categoria agora estão autônomas neste arquivo.
    # <<< PARCEIRO DE PROGRAMAÇÃO: FIM DA OBSERVAÇÃO >>>
    print("Carregando configuração de categorias...")
    categorias = carregar_categorias()
    alias_map = criar_mapa_alias(categorias)
    categorias_validas = [cat["id"] for cat in categorias]
    categorias_por_id = {cat["id"]: cat for cat in categorias}
    
    # Mapeia os destinos das categorias
    destinos_categorias = {
        cat_id: os.path.join(
            pasta_destino_final,
            # Usa o campo "destino" personalizado, ou sanitiza o "id" se não houver
            categorias_por_id.get(cat_id, {}).get("destino") or sanitizar_nome(cat_id),
        )
        for cat_id in categorias_validas
    }
    print("Destinos das categorias:")
    for cat, dest in destinos_categorias.items():
        print(f"- {cat} -> {dest}")
    # ---

    arquivos_a_reprocessar = ler_arquivos_falhados_do_log()
    if not arquivos_a_reprocessar:
        registrar_log("REPROCESSO: Nenhum arquivo com falha encontrado no log.", LOG_FILE_REPROCESSO)
        print("\n--- Reprocessamento concluído! ---")
        return
        
    start_api_index = 0
    arquivos_ainda_falhados = []

    for i, caminho_origem in enumerate(arquivos_a_reprocessar):
        nome_arquivo = os.path.basename(caminho_origem)
        print(f"\n[{i+1}/{len(arquivos_a_reprocessar)}] Reprocessando: '{caminho_origem}'")

        if not os.path.exists(caminho_origem):
            print("  - AVISO: Arquivo não encontrado (pode ter sido movido ou excluído).")
            registrar_log(f"AVISO_REPROCESSO: Arquivo não encontrado em '{caminho_origem}'", LOG_FILE_REPROCESSO)
            continue
        
        # Verifica se o arquivo já foi classificado (está em uma pasta de destino)
        if any(os.path.exists(os.path.join(destino, nome_arquivo)) for destino in destinos_categorias.values()):
            print("  - AVISO: Arquivo já classificado em uma pasta de destino.")
            registrar_log(f"AVISO_REPROCESSO: Já classificado '{caminho_origem}'", LOG_FILE_REPROCESSO)
            continue

        conteudo = ler_conteudo_arquivo(caminho_origem)
        if not conteudo:
            arquivos_ainda_falhados.append(caminho_origem)
            continue
            
        categoria = None
        detalhes_fallback = None
        tentativa = 1
        while categoria is None and tentativa <= MAX_TENTATIVAS:
            print(f"  - Tentativa #{tentativa}/{MAX_TENTATIVAS}.")
            for j in range(len(api_clients)):
                api_info = api_clients[(start_api_index + j) % len(api_clients)]
                print(f"    - Usando API: {api_info['name']}")
                try:
                    if api_info['type'] == 'gemini':
                        genai.configure(api_key=api_info['key'])
                        categoria = classificar_com_gemini(conteudo, api_info['client'], categorias, alias_map)
                    elif api_info['type'] == 'groq':
                        categoria = classificar_com_groq(conteudo, api_info['client'], categorias, alias_map)
                    elif api_info['type'] == 'openrouter': # Nova lógica para OpenRouter
                        categoria = classificar_com_openrouter(conteudo, api_info['client'], categorias, alias_map)
                except Exception as e:
                    print(f"  - ERRO inesperado durante a classificação com {api_info['name']}: {e}")
                    registrar_log(f"ERRO_API_REPROCESSO: {api_info['name']} | Arquivo: {caminho_origem} | Erro: {e}", LOG_FILE_REPROCESSO)
                    categoria = None # Garante que não continue se der erro

                if categoria: 
                    print(f"    - API {api_info['name']} classificou como: {categoria}")
                    break # Sai do loop das APIs
                else:
                    print(f"    - API {api_info['name']} não conseguiu classificar.")
                    
            if categoria is None and tentativa < MAX_TENTATIVAS: 
                print(f"  - Falha na tentativa {tentativa}. Aguardando 10s...")
                time.sleep(10)
            
            tentativa += 1

        # Fallback para palavras-chave se a IA falhar
        if categoria is None:
            print("  - IA falhou. Tentando fallback por palavras-chave...")
            detalhes_fallback = classificar_por_palavras_chave(conteudo, categorias)
            if detalhes_fallback:
                categoria = detalhes_fallback["categoria"]
                print(f"  - Fallback por palavras-chave -> {categoria} (encontrado: {', '.join(detalhes_fallback['palavras'])})")
                registrar_log(
                    f"FALLBACK_PALAVRAS_REPROCESSO: '{caminho_origem}' -> {categoria} | palavras: {', '.join(detalhes_fallback['palavras'])}",
                    LOG_FILE_REPROCESSO,
                )

        if categoria:
            # Usa o dicionário para encontrar o caminho de destino correto
            pasta_final = destinos_categorias.get(categoria)
            
            if not pasta_final:
                # Se a categoria (talvez "Nao_Classificado") não estiver no mapa, usa sanitizar_nome
                print(f"  - AVISO: Categoria '{categoria}' não tem destino mapeado. Usando nome sanitizado.")
                pasta_final = os.path.join(pasta_destino_final, sanitizar_nome(categoria))

            os.makedirs(pasta_final, exist_ok=True)
            caminho_destino = os.path.join(pasta_final, nome_arquivo)
            try:
                shutil.copy2(caminho_origem, caminho_destino)
                print(f"  - SUCESSO: Arquivo COPIADO para '{caminho_destino}'")
                registrar_log(f"SUCESSO_REPROCESSO: '{caminho_origem}' -> COPIADO para '{caminho_destino}'", LOG_FILE_REPROCESSO)
            except Exception as e:
                registrar_log(f"ERRO_COPIA_REPROCESSO: '{caminho_origem}' -> Erro: {e}", LOG_FILE_REPROCESSO)
        else:
            print(f"  - FALHA FINAL: Não foi possível classificar o arquivo '{nome_arquivo}'.")
            arquivos_ainda_falhados.append(caminho_origem)
            registrar_log(f"FALHA_REPROCESSO: '{caminho_origem}'", LOG_FILE_REPROCESSO)
            
        start_api_index = (start_api_index + 1) % len(api_clients)

    if arquivos_ainda_falhados:
        print("\n--- Relatório Final e Ação para Falhas Persistentes ---")
        os.makedirs(pasta_nao_classificados_final, exist_ok=True)
        for arquivo_path in arquivos_ainda_falhados:
            try:
                nome_do_arquivo = os.path.basename(arquivo_path)
                destino_falha = os.path.join(pasta_nao_classificados_final, nome_do_arquivo)
                
                if os.path.exists(destino_falha):
                    print(f"- JÁ EXISTE: '{nome_do_arquivo}' na pasta de não classificados.")
                else:
                    shutil.copy2(arquivo_path, destino_falha)
                    print(f"- COPIADO: '{nome_do_arquivo}' para a pasta de não classificados.")
                    registrar_log(f"COPIADO_PARA_NAO_CLASSIFICADOS: '{arquivo_path}'", LOG_FILE_REPROCESSO)
            except Exception as e:
                print(f"- ERRO ao copiar '{arquivo_path}': {e}")
                registrar_log(f"ERRO_COPIA_FALHA: '{arquivo_path}' | Erro: {e}", LOG_FILE_REPROCESSO)
    
    registrar_log("--- FIM DA EXECUÇÃO DO REPROCESSADOR ---", LOG_FILE_REPROCESSO)
    print("\n--- Reprocessamento concluído! ---")

if __name__ == "__main__":
    main()

