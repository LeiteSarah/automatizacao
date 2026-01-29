import os
import time
import pandas as pd
from pathlib import Path
from datetime import datetime
import logging
import sys
import warnings
from tqdm import tqdm
import colorama
from colorama import Fore, Style, Back
import shutil
from dotenv import load_dotenv

load_dotenv()

warnings.filterwarnings("ignore", category=FutureWarning, message="The behavior of DataFrame concatenation with empty or all-NA entries is deprecated.*")
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=FutureWarning, module="openpyxl")
colorama.init(autoreset=True)

# Configuração do logging com cores
class ColoredFormatter(logging.Formatter):
    """Formatter personalizado com cores para diferentes níveis de log"""
    
    COLORS = {
        'DEBUG': Fore.CYAN,
        'INFO': Fore.GREEN,
        'WARNING': Fore.YELLOW,
        'ERROR': Fore.RED,
        'CRITICAL': Fore.RED + Style.BRIGHT + Back.WHITE
    }
    
    def format(self, record):
        log_color = self.COLORS.get(record.levelname, '')
        record.levelname = f"{log_color}{record.levelname}{Style.RESET_ALL}"
        return super().format(record)

logger = logging.getLogger(__name__)
logger.setLevel(logging.INFO)

# Handler para console com cores
console_handler = logging.StreamHandler(sys.stdout)
console_handler.setFormatter(ColoredFormatter(
    fmt="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
))

# Handler para arquivo sem cores
file_handler = logging.FileHandler(r"logs\precificacao.log", encoding="utf-8")
file_handler.setFormatter(logging.Formatter(
    fmt="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
))

logger.addHandler(console_handler)
logger.addHandler(file_handler)

PREFIX = "RelPrecificacaoDeContratos"

# Configuração de constantes
PASTA_BASE_PRECI = Path(os.getenv("PASTA_BASE_PRECI"))
NOME_ARQUIVO_SAIDA = "RelPrecificacao22.xlsx"
ARQUIVO_CONFERENCIA = Path(os.getenv("ARQUIVO_CONFERENCIA_PRECI"))
PASTA_ENTRADA_PRECI = Path(os.getenv("PASTA_ENTRADA_PRECI"))

def renomear_e_mover_arquivos():
    count = 1
    for file in PASTA_ENTRADA_PRECI.glob(f"{PREFIX}*.xlsx"):
        novo_nome = f'Precificacao{count}.xlsx'
        novo_caminho = PASTA_BASE_PRECI / novo_nome
        try:
            shutil.move(file, novo_caminho)
            logger.info(f"Arquivo {file.name} movido para {novo_caminho.name}")
            count += 1
        except Exception as e:
            logger.error(f"Erro ao mover arquivo {file.name}: {e}")

def compilar_relatorios(pasta_entrada, arquivo_saida):
    pd.set_option('future.no_silent_downcasting', True)
    
    arquivos_xlsx = [
        f for f in os.listdir(pasta_entrada) if f.lower().endswith(".xlsx")
    ]

    if not arquivos_xlsx:
        raise ValueError("Nenhum arquivo .xlsx encontrado na pasta.")

    dfs = []
    for idx, file in enumerate(arquivos_xlsx):
        caminho = os.path.join(pasta_entrada, file)
        print(f"[{idx+1}/{len(arquivos_xlsx)}] Lendo: {file}")
        try:
            df = pd.read_excel(caminho)
            if idx > 0:
                df = df.iloc[1:]  # Remove cabeçalho duplicado se necessário
            dfs.append(df)
        except Exception as e:
            logging.warning(f"Erro ao ler {file}: {e}")

    if not dfs:
        raise ValueError("Nenhum DataFrame válido foi lido.")

    df_final = pd.concat([df.fillna('') for df in dfs], ignore_index=True)
    df_final = df_final.drop_duplicates(subset=["Id. Fixação"], keep="first")
    
    print("\n✅ Compilação finalizada com sucesso.")
    print(f"Linhas totais: {len(df_final)}")
    
    if len(df_final) < contagem_linhas_ontem:
        print("⚠️ Contagem de linhas incoerente, extraia outro relatório!")
    
    elif len(df_final) == contagem_linhas_ontem:
        print("⚠️ Atenção! A contagem de linhas para o relatório atual é a mesma do relatório anterior!")
        
        print("Atualizando...")
        df_final.to_excel(arquivo_saida, index=False)
        print(f"Arquivo salvo como: {arquivo_saida}")

        if df_final.equals(df_conferencia):
            print("⚠️ Atenção! O relatório atual é o mesmo de ontem!")
            

    else:        
        print("\n🔄 Salvando Relatório!")
        df_final.to_excel(arquivo_saida, index=False)

        print(f"\nNovos casos: {len(df_final) - len(df_conferencia)}!\n")
        print(f"Arquivo salvo como: {arquivo_saida}")

def compilar_relatorio_precificacao():
    """Compila todos os arquivos Excel da pasta de entrada em um único DataFrame."""
    
    # Banner inicial
    print(f"\n{Fore.BLUE}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.BLUE}{Style.BRIGHT}💰 COMPILADOR DE PRECIFICAÇÃO - VERSÃO 2.0{Style.RESET_ALL}")
    print(f"{Fore.BLUE}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"⏰ Iniciado em: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
    
    # Validação de diretórios
    logger.info(f"📂 Pasta de entrada: {PASTA_ENTRADA_PRECI}")
    logger.info(f"📁 Pasta de saída: {PASTA_BASE_PRECI}")
    
    if not PASTA_ENTRADA_PRECI.exists():
        logger.error(f"❌ Pasta de entrada não encontrada: {PASTA_ENTRADA_PRECI}")
        input("\nPressione Enter para sair...")
        return
    
    if not PASTA_BASE_PRECI.exists():
        logger.warning(f"⚠️ Pasta de saída não existe. Criando: {PASTA_BASE_PRECI}")
        try:
            PASTA_BASE_PRECI.mkdir(parents=True, exist_ok=True)
            logger.info("✅ Pasta de saída criada com sucesso")
        except Exception as e:
            logger.error(f"❌ Erro ao criar pasta de saída: {e}")
            input("\nPressione Enter para sair...")
            return
    
    # Renomear e mover arquivos
    renomear_e_mover_arquivos()

    # Conferência de coerência do relatório atual
    try:
        df_conferencia = pd.read_excel(ARQUIVO_CONFERENCIA, engine="openpyxl")
        contagem_linhas_ontem = len(df_conferencia)
    except Exception as e:
        logger.error(f"❌ Erro ao ler arquivo de conferência: {e}")
        input("\nPressione Enter para sair...")
        return

    # Lista todos os arquivos Excel na pasta de entrada
    arquivos_excel = [
       arquivo for arquivo in PASTA_BASE_PRECI.glob("*.xlsx") if arquivo != ARQUIVO_CONFERENCIA
    ]
    
    if not arquivos_excel:
        logger.warning("⚠️ Nenhum arquivo Excel encontrado na pasta de entrada.")
        input("\nPressione Enter para sair...")
        return
    
    logger.info(f"📋 Encontrados {len(arquivos_excel)} arquivo(s) Excel para processar")
    
    dataframes = []
    arquivos_processados = 0
    arquivos_com_erro = 0
    total_linhas_originais = 0
    
    # Processa arquivos com barra de progresso
    with tqdm(
        arquivos_excel, 
        desc="📊 Processando arquivos", 
        unit="arquivo",
        ncols=100,
        bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}]"
    ) as pbar:
        for arquivo in pbar:
            try:
                pbar.set_postfix_str(f"📄 {arquivo.name[:30]}...")
                logger.debug(f"Processando arquivo: {arquivo.name}")
                
                # Verifica tamanho do arquivo
                if arquivo.stat().st_size == 0:
                    logger.warning(f"⚠️ Arquivo vazio ignorado: {arquivo.name}")
                    continue
                
                df = pd.read_excel(arquivo, engine="openpyxl")
                
                if df.empty:
                    logger.warning(f"⚠️ Arquivo sem dados ignorado: {arquivo.name}")
                    continue
                
                dataframes.append(df)
                arquivos_processados += 1
                total_linhas_originais += len(df)
                
                logger.debug(f"✅ {arquivo.name}: {len(df)} linhas carregadas")
                
            except pd.errors.EmptyDataError:
                logger.warning(f"⚠️ Arquivo Excel vazio: {arquivo.name}")
                arquivos_com_erro += 1
            except pd.errors.ParserError as e:
                logger.error(f"❌ Erro de parsing em {arquivo.name}: {str(e)[:50]}...")
                arquivos_com_erro += 1
            except PermissionError:
                logger.error(f"❌ Arquivo em uso: {arquivo.name}")
                arquivos_com_erro += 1
            except Exception as e:
                logger.error(f"❌ Erro ao processar {arquivo.name}: {type(e).__name__}: {str(e)[:50]}...")
                arquivos_com_erro += 1
    
    # Relatório de processamento
    logger.info("📊 Resumo do processamento:")
    logger.info(f"   ✅ Arquivos processados: {arquivos_processados}")
    logger.info(f"   ❌ Arquivos com erro: {arquivos_com_erro}")
    logger.info(f"   📈 Total de linhas originais: {total_linhas_originais:,}")
    
    if not dataframes:
        logger.error("❌ Nenhum DataFrame válido foi carregado.")
        input("\nPressione Enter para sair...")
        return
    
    # Concatena todos os DataFrames
    logger.info("🔄 Compilando todos os DataFrames...")
    df_compilado = pd.concat(dataframes, ignore_index=True)
    
    # Remove duplicatas baseado na coluna "Id. Fixação"
    if "Id. Fixação" in df_compilado.columns:
        logger.info("🔍 Removendo duplicatas baseado em 'Id. Fixação'...")
        linhas_antes = len(df_compilado)
        
        with tqdm(
            desc="🧹 Removendo duplicatas", 
            total=1, 
            bar_format="{desc}: {bar} {percentage:3.0f}%"
        ) as pbar:
            df_compilado = df_compilado.drop_duplicates(subset=["Id. Fixação"], keep="first")
            pbar.update(1)
        
        linhas_depois = len(df_compilado)
        duplicatas_removidas = linhas_antes - linhas_depois
        
        if duplicatas_removidas > 0:
            logger.info(f"🧹 Removidas {duplicatas_removidas:,} linha(s) duplicada(s)")
        else:
            logger.info("✅ Nenhuma duplicata encontrada")
    else:
        logger.warning("⚠️ Coluna 'Id. Fixação' não encontrada. Duplicatas não foram removidas.")
    
    # Salva o resultado
    arquivo_saida = PASTA_BASE_PRECI / NOME_ARQUIVO_SAIDA
    logger.info("💾 Salvando relatório compilado...")
    
    with tqdm(
        desc="💾 Salvando arquivo", 
        total=1, 
        bar_format="{desc}: {bar} {percentage:3.0f}%"
    ) as pbar:
        df_compilado.to_excel(arquivo_saida, index=False, engine="openpyxl")
        pbar.update(1)
    
    logger.info(f"✅ Relatório salvo: {arquivo_saida.name} ({len(df_compilado):,} linhas)")
    
    # Verifica se existe um relatório anterior para comparação
    arquivo_anterior = PASTA_BASE_PRECI / "RelPrecificacao22.xlsx"
    if arquivo_anterior.exists():
        try:
            logger.info("🔍 Comparando com relatório anterior...")
            df_anterior = df_conferencia
            linhas_anterior = contagem_linhas_ontem
            linhas_atual = len(df_compilado)
            
            print(f"\n{Fore.CYAN}📊 COMPARAÇÃO COM RELATÓRIO ANTERIOR:{Style.RESET_ALL}")
            print("-" * 50)
            print(f"📄 Relatório anterior: {linhas_anterior:,} linhas")
            print(f"📄 Relatório atual: {linhas_atual:,} linhas")
            print(f"📈 Diferença: {linhas_atual - linhas_anterior:+,} linhas")
            
            if linhas_atual < linhas_anterior:
                logger.warning(f"⚠️ ATENÇÃO: O novo relatório tem MENOS linhas ({linhas_atual:,}) que o anterior ({linhas_anterior:,})")
            elif linhas_atual == linhas_anterior:
                # Verifica se os dados são idênticos
                if df_compilado.equals(df_anterior):
                    logger.warning("⚠️ ATENÇÃO: O novo relatório é IDÊNTICO ao anterior")
                else:
                    logger.info(f"✅ Mesmo número de linhas ({linhas_atual:,})")
            else:
                logger.info(f"✅ Novo relatório tem MAIS linhas ({linhas_atual:,}) que o anterior ({linhas_anterior:,})")
                
        except Exception as e:
            logger.error(f"❌ Erro ao comparar com relatório anterior: {e}")
    
    # Resumo final
    print(f"\n{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}🎉 PROCESSAMENTO CONCLUÍDO COM SUCESSO!{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"📁 Arquivo salvo em: {Fore.YELLOW}{arquivo_saida}{Style.RESET_ALL}")
    print(f"📊 Total de linhas finais: {Fore.CYAN}{len(df_compilado):,}{Style.RESET_ALL}")
    print(f"⏰ Concluído em: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")

    for item in PASTA_BASE_PRECI.glob(f"Precificacao*.xlsx"):
        print(f"Excluindo arquivo da base: {Fore.CYAN}{item}{Style.RESET_ALL}")
        item.unlink()

    input("\nPressione Enter para finalizar...")
    os.system('cls' if os.name == 'nt' else 'clear')

if __name__ == "__main__":
    try:
        compilar_relatorio_precificacao()
    except KeyboardInterrupt:
        print(f"\n{Fore.YELLOW}⚠️ Operação cancelada pelo usuário{Style.RESET_ALL}")
    except Exception as e:
        logger.error(f"❌ Erro inesperado: {e}")
        input("\nPressione Enter para sair...")