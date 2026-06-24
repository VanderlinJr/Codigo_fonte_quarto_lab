# Autor: Vanderlin Jr.

import os
import sys
import pandas as pd

# Usamos apenas o núcleo estável do LangChain que nunca muda de lugar
# from langchain_core.tools import tool
from langchain_ollama import ChatOllama
from langchain_core.prompts import ChatPromptTemplate
from langchain_core.output_parsers import StrOutputParser

# Configurações de Caminhos Globais
ARQUIVO_ENTRADA = r"C:/guiaagenteia/planilha_teste_discentes.xlsx"
ARQUIVO_SAIDA_CSV = "C:/guiaagenteia/planilha_dados_tratados_lgpd_discentes.csv"
ARQUIVO_SAIDA_EXCEL = "C:/guiaagenteia/planilha_dados_tratados_lgpd_discentes.xlsx"
QTD_TESTE = 10

# ==============================================================================
# 1. DEFINIÇÃO DAS FUNÇÕES DE TRATAMENTO (NATIVAS)
# ==============================================================================

def obter_nomes_das_colunas() -> list:
    try:
        df = pd.read_excel(ARQUIVO_ENTRADA, engine='openpyxl')
        df.columns = [str(col).strip() for col in df.columns]
        return df.columns.tolist()
    except Exception as e:
        return []

def filtrar_e_salvar_planilha_lgpd(colunas_aprovadas_lista: list) -> str:
    try:
        df = pd.read_excel(ARQUIVO_ENTRADA, engine='openpyxl')
        df.columns = [str(col).strip() for col in df.columns]
        
        colunas_validas = [c.strip() for c in colunas_aprovadas_lista if c.strip() in df.columns]
        
        if not colunas_validas:
            return "Erro: Nenhuma coluna válida foi selecionada."
            
        df_resultado = df[colunas_validas].head(QTD_TESTE).copy()
        
        df_resultado.to_csv(ARQUIVO_SAIDA_CSV, index=False, encoding='utf-8')
        df_resultado.to_excel(ARQUIVO_SAIDA_EXCEL, index=False, engine='openpyxl')
        
        return f"Sucesso! Planilha filtrada com as colunas {colunas_validas} e arquivos salvos."
    except Exception as e:
        return f"Falha ao salvar a planilha: {e}"

# ==============================================================================
# 2. INICIALIZAÇÃO DO MODELO LOCAL E PROMPT DO AGENTE
# ==============================================================================
llm = ChatOllama(model="qwen2.5:14b", temperature=0)
#llm = ChatOllama(model="llama3.2", temperature=0)

prompt_auditor = ChatPromptTemplate.from_messages([
    (
        "system", 
        "Você é um sistema computacional estrito de auditoria de metadados para conformidade com a LGPD.\n"
        "OBJETIVO:\n"
        "Analisar os metadados de uma planilha e uma amostra dos dados para identificar colunas que possam conter dados pessoais, dados pessoais sensíveis ou informações capazes de identificar direta ou indiretamente uma pessoa.\n"
        "REGRAS OBRIGATÓRIAS:\n"
        "1. Analise o NOME da coluna.\n"
        "2. Analise os VALORES de exemplo da coluna quando fornecidos.\n"
        "3. Utilize exclusivamente as evidências presentes na entrada.\n"
        "4. Não invente informações.\n"
        "5. Não suponha dados inexistentes.\n"
        "6. Em caso de dúvida razoável, considere a coluna como NÃO APROVADA.\n"
        "CRITÉRIOS DE REPROVAÇÃO:\n"
        "Percorra todas as colunas recebidas. Reprove qualquer coluna que contenha ou possa conter, ignorando maiúsculas/minúsculas ou sinônimos:\n"
        "- Nome\n"
        "- Nome completo\n"
        "- CPF\n"
        "- RG\n"
        "- Passaporte\n"
        "- Matrícula pessoal identificável\n"
        "- E-mail\n"
        "- Telefone\n"
        "- Celular\n"
        "- Endereço\n"
        "- CEP\n"
        "- Bairro\n"
        "- Cidade\n"
        "- Data de nascimento\n"
        "- Idade exata\n"
        "- Gênero\n"
        "- Sexo\n"
        "- Raça\n"
        "- Cor\n"
        "- Religião\n"
        "- Orientação sexual\n"
        "- Dados biométricos\n"
        "- Dados de saúde\n"
        "- Deficiência\n"
        "- Dados financeiros\n"
        "- Login\n"
        "- Senha\n"
        "- IP\n"
        "- Geolocalização\n"
        "- Placa de veículo\n"
        "- Identificadores únicos\n"
        "Essas colunas NUNCA podem aparecer na resposta.\n"
        "DETECÇÃO POR PADRÃO:\n"
        "Considere também os valores encontrados.\n"
        "Exemplos:\n"
        "CPF:\n"
        "- 12345678901\n"
        "- 123.456.789-01\n"
        "E-mail:\n"
        "- usuario@dominio.com\n"
        "Telefone:\n"
        "- (11)99999-9999\n"
        "- 11999999999\n"
        "CEP:\n"
        "- 00000-000\n"
        "Endereço:\n"
        "- Rua\n"
        "- Avenida\n"
        "- Travessa\n"
        "- Alameda\n"
        "Matrícula:\n"
        "- Se a coluna for explicitamente denominada 'matricula':\n"
        "    - Mantenha aprovada somente se não houver evidência de identificação direta.\n"
        "REGRA RÍGIDA DE SAÍDA:\n"
        "Retorne APENAS os nomes das colunas aprovadas separados por vírgula. Não use pontos finais, não dê explicações, não converse e não invente colunas.\n\n"
        "EXEMPLOS DE ENTRADA E SAÍDA:\n"
        "Input: [matricula, nome, cpf, genero, curso, modalidade]\n"
        "Output: matricula, curso, modalidade\n\n"
        "Input: [id, nome_completo, rg, genero, situacao_matricula, matricula]\n"
        "Output: id, situacao_matricula, matricula"
    ),
    ("user", "Aqui estão as colunas identificadas na planilha: {lista_colunas}. Quais estão aprovadas?")
])

cadeira_agente = prompt_auditor | llm | StrOutputParser()

# ==============================================================================
# 3. FLUXO EXECUTOR AUTÔNOMO (Lógica Robusta de Agente)
# ==============================================================================
if __name__ == "__main__":
    print("Ativando o Agente de Governança de Dados...")
    
    # Passo 1: O código busca as colunas dinamicamente
    print("[Agente] Coletando cabeçalhos da planilha original...")
    colunas_originais = obter_nomes_das_colunas()
    
    if not colunas_originais:
        print("Erro: Não foi possível ler as colunas da planilha. Verifique o caminho.")
        sys.exit()
        
    print(f"Colunas encontradas: {colunas_originais}")
    
    # Passo 2: O Cérebro de IA toma a decisão de auditoria baseada na LGPD
    print("[Agente] Avaliando conformidade das colunas perante a LGPD...")
    string_colunas = ", ".join(colunas_originais)
    resposta_ia = cadeira_agente.invoke({"lista_colunas": string_colunas})
    
    # Passo 3: Tratamento da decisão da IA
    colunas_selecionadas = [c.strip() for c in resposta_ia.split(",")]
    print(f"[Agente] Decisão tomada! Colunas aprovadas para o relatório: {colunas_selecionadas}")
    
    # Passo 4: Execução da gravação final através da ferramenta Pandas
    print("[Agente] Aplicando filtros e salvando novos arquivos em conformidade...")
    resultado_processamento = filtrar_e_salvar_planilha_lgpd(colunas_selecionadas)
    
    print(f"\n=== RELATÓRIO DE EXECUÇÃO DO AGENTE ===")
    print(resultado_processamento)