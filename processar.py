import os
import re
import docx
import spacy
import pandas as pd
from tqdm import tqdm # Barra de progresso

# 1. CONFIGURAÇÃO
# ==============================================================================

# --- AJUSTE OS CAMINHOS AQUI ---
# Use 'r' antes das strings para que o Windows interprete as barras invertidas corretamente
PASTA_ORIGEM = r"D:\ProjetoNERS\DocsOriginais"
ARQUIVO_SAIDA_CSV = r"D:\ProjetoNERS\DadosProcessados\dados_anonimizados.csv"

# Carrega o modelo de IA 'large' do spaCy
try:
    nlp = spacy.load("pt_core_news_lg")
except OSError:
    print("Erro: Modelo 'pt_core_news_lg' não encontrado.")
    print("Execute 'python -m spacy download pt_core_news_lg' no seu Anaconda Prompt.")
    exit()

# Padrões de RegEx baseados nos seus arquivos de exemplo (TRN)
# Ajuste-os conforme necessário para capturar TODOS os formatos
# Chave (o que é) : Padrão (como encontrar e substituir)
padroes_regex_substituicao = {
    # Substitui nomes após "Nome:", mas mantém o resto da linha
    "[NOME_REMOVIDO_RGX]": re.compile(r"(Nome:\s*)(.*?)\s*\t"),
    # Substitui RGs
    "[RG_REMOVIDO_RGX]": re.compile(r"(RG:\s*)([\d.\-A-Za-z]+)"),
    # Substitui Datas de Nascimento
    # "[DN_REMOVIDA_RGX]": re.compile(r"(DN:\s*)(\d{2}/\d{2}/\d{4})"),
    # Substitui IDs de paciente (ex: 21101_24)
    # "[ID_PACIENTE_REMOVIDO_RGX]": re.compile(r"(Nº:\s*)(\d{5}_\d{2})"),
    # Substitui nomes de médicos no final
    # "[MEDICO_REMOVIDO_RGX]": re.compile(r"(No cateter:\s*)(Dr\..*|Dra\..*)"),
}

# 2. FUNÇÕES DO PIPELINE
# ==============================================================================

def extrair_texto_docx(caminho_arquivo):
    """Lê um arquivo .docx e retorna todo o texto (parágrafos e tabelas)."""
    try:
        doc = docx.Document(caminho_arquivo)
        texto_completo = []
        for p in doc.paragraphs:
            texto_completo.append(p.text)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    texto_completo.append(cell.text)
        return "\n".join(texto_completo)
    except Exception as e:
        print(f"Erro ao ler arquivo {caminho_arquivo}: {e}")
        return None

def anonimizar_texto(texto):
    """Aplica o pipeline de anonimização (RegEx primeiro, depois NLP)."""
    texto_anonimizado = texto

    # --- ETAPA 1: Substituição por RegEx (Rápido e Preciso para Padrões) ---
    for placeholder, padrao in padroes_regex_substituicao.items():
        # A função .sub() substitui o padrão
        # r"\1" preserva o que estava no primeiro grupo (ex: "Nome: ")
        # e substitui o segundo grupo (o dado) pelo placeholder
        texto_anonimizado = padrao.sub(r"\1" + placeholder, texto_anonimizado)

    # --- ETAPA 2: Substituição por NLP (Contextual - Nomes soltos) ---
    doc_nlp = nlp(texto_anonimizado)
    
    partes_texto = []
    last_index = 0
    for ent in doc_nlp.ents:
        # Adiciona o texto ANTES da entidade
        partes_texto.append(texto_anonimizado[last_index:ent.start_char])
        
        # Se for uma Pessoa (PER) E NÃO foi pego pelo RegEx
        if ent.label_ == "PER" and "[NOME_REMOVIDO" not in ent.text:
            partes_texto.append("[NOME_REMOVIDO_NLP]")
        else:
            # Mantém a entidade (ex: "TRN", "Isoproterenol", ou algo já anonimizado)
            partes_texto.append(ent.text)
        
        last_index = ent.end_char
    
    # Adiciona o restante do texto após a última entidade
    partes_texto.append(texto_anonimizado[last_index:])
    
    return "".join(partes_texto)

# 3. ORQUESTRADOR (SCRIPT PRINCIPAL)
# ==============================================================================

def main():
    print(f"Iniciando processo na pasta: {PASTA_ORIGEM}")
    
    # Lista para guardar os dicionários de resultados
    resultados = [] 

    if not os.path.exists(PASTA_ORIGEM):
        print(f"Erro Crítico: Pasta de origem não encontrada: {PASTA_ORIGEM}")
        return

    arquivos_docx = [f for f in os.listdir(PASTA_ORIGEM) if f.endswith(".docx")]
    
    if not arquivos_docx:
        print("Nenhum arquivo .docx encontrado na pasta de origem.")
        return

    print(f"Encontrados {len(arquivos_docx)} arquivos para processar.")

    # Loop principal com a barra de progresso (tqdm)
    for filename in tqdm(arquivos_docx, desc="Processando Documentos"):
        caminho_completo = os.path.join(PASTA_ORIGEM, filename)
        
        texto_original = extrair_texto_docx(caminho_completo)
        
        if texto_original:
            texto_limpo = anonimizar_texto(texto_original)
            
            # Adiciona os dados à lista de resultados
            resultados.append({
                "arquivo_origem": filename,
                "texto_anonimizado": texto_limpo
            })

    # --- ETAPA FINAL: Salvar no CSV ---
    if resultados:
        print("\nProcessamento concluído. Salvando resultados em CSV...")
        df_final = pd.DataFrame(resultados)
        
        # Garante que a pasta de destino exista
        os.makedirs(os.path.dirname(ARQUIVO_SAIDA_CSV), exist_ok=True)
        
        # Salva em CSV (utf-8-sig é importante para Excel ler acentos corretamente)
        df_final.to_csv(ARQUIVO_SAIDA_CSV, index=False, encoding='utf-8-sig')
        print(f"Sucesso! Dados salvos em: {ARQUIVO_SAIDA_CSV}")
    else:
        print("Nenhum dado foi processado.")

# Ponto de entrada do script
if __name__ == "__main__":
    main()