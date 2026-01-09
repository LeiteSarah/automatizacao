import os
import pandas as pd
from openpyxl import load_workbook
from pathlib import Path
import logging
import sys
from typing import List, Optional
from datetime import datetime
from tqdm import tqdm
import colorama
from colorama import Fore, Style, Back
import time
import warnings

# Suprimir warnings desnecessários
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
colorama.init(autoreset=True)


# ========== CONFIGURAÇÃO ==========
PASTA_ORIGEM = Path(r"C:\Users\IAlves\Downloads\Relatorios")
PASTA_DESTINO = Path(r"C:\Users\IAlves\CHS Inc\Relatórios para Atualização - Documentos\General\Relatórios Wsys 2.0")
MAPEAMENTO_NOMES = {
    "rel_compl_devolucao": "Complemento_Devolucao - 2.xlsx"
}


# ========== LOGGING AVANÇADO ==========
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

# Configuração do logging
logger = logging.getLogger(__name__)
logger.setLevel(logging.INFO)

# Handler para console com cores
console_handler = logging.StreamHandler(sys.stdout)
console_handler.setFormatter(ColoredFormatter(
    fmt="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
))

# Handler para arquivo sem cores
file_handler = logging.FileHandler("compilador.log", encoding="utf-8")
file_handler.setFormatter(logging.Formatter(
    fmt="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
))

logger.addHandler(console_handler)
logger.addHandler(file_handler)


# ========== FUNÇÕES UTILITÁRIAS ==========

def carregar_planilhas(filepath: Path) -> List[pd.DataFrame]:
    """Carrega todas as planilhas do Excel mantendo integridade total das colunas."""
    start_time = time.time()
    
    try:
        logger.info(f"📖 Carregando: {Fore.CYAN}{filepath.name}{Style.RESET_ALL}")
        wb = load_workbook(filename=filepath, data_only=True)
    except Exception as e:
        logger.error(f"❌ Falha ao carregar workbook '{filepath.name}': {e}")
        return []

    planilhas = []
    total_linhas = 0

    for nome in tqdm(wb.sheetnames, desc="📊 Processando abas", leave=False):
        ws = wb[nome]
        linhas = list(ws.values)

        if not linhas or len(linhas) < 2:
            logger.warning(f"⚠️ '{filepath.name}' -> Planilha '{nome}' ignorada (vazia ou sem dados)")
            continue

        header, *rows = linhas
        df = pd.DataFrame(rows, columns=header)
        
        # Remove linhas completamente vazias
        df = df.dropna(how='all')
        
        if len(df) > 0:
            planilhas.append(df)
            total_linhas += len(df)
            logger.debug(f"✅ Aba '{nome}': {len(df)} linhas")

    elapsed = time.time() - start_time
    logger.info(f"✅ Carregamento concluído: {total_linhas} linhas em {elapsed:.2f}s")
    return planilhas


def buscar_arquivos_por_prefixo(pasta: Path, prefixo: str) -> List[Path]:
    """Busca arquivos por prefixo com informações detalhadas"""
    logger.info(f"🔍 Buscando arquivos com prefixo: {Fore.YELLOW}{prefixo}{Style.RESET_ALL}")
    
    arquivos = sorted(
        pasta.glob(f"{prefixo}*.xlsx"),
        key=lambda f: f.stat().st_mtime
    )
    
    if not arquivos:
        logger.warning(f"⚠️ Nenhum arquivo encontrado com prefixo '{prefixo}'")
        return []
    
    logger.info(f"📁 Encontrados {len(arquivos)} arquivo(s):")
    for i, arquivo in enumerate(arquivos, 1):
        tamanho = arquivo.stat().st_size / 1024 / 1024  # MB
        modificado = datetime.fromtimestamp(arquivo.stat().st_mtime)
        logger.info(f"   {i}. {arquivo.name} ({tamanho:.1f}MB, {modificado.strftime('%d/%m/%Y %H:%M')})")
    
    return arquivos


def compilar_e_salvar(prefixo: str, nome_arquivo_saida: str) -> Optional[int]:
    """Compila e salva arquivos, retorna número de linhas processadas ou None se falhou"""
    start_time = time.time()
    
    print(f"\nfrom app.utils_comuns import PerformanceUtils\n{Fore.CYAN}{'='*60}{Style.RESET_ALL}")
    print(f"{Fore.CYAN}📥 PROCESSANDO: {prefixo}{Style.RESET_ALL}")
    print(f"{Fore.CYAN}{'='*60}{Style.RESET_ALL}")
    
    arquivos = buscar_arquivos_por_prefixo(PASTA_ORIGEM, prefixo)
    if not arquivos:
        logger.warning(f"❌ Prefixo '{prefixo}': Nenhum arquivo encontrado")
        return None

    todas_planilhas = []
    total_linhas_processadas = 0

    # Barra de progresso para arquivos
    with tqdm(arquivos, desc="📂 Processando arquivos", unit="arquivo") as pbar:
        for arquivo in pbar:
            pbar.set_postfix_str(f"Atual: {arquivo.name[:30]}...")
            
            planilhas = carregar_planilhas(arquivo)
            if planilhas:
                linhas_arquivo = sum(len(p) for p in planilhas)
                todas_planilhas.extend(planilhas)
                total_linhas_processadas += linhas_arquivo
                logger.info(f"📊 {arquivo.name}: {Fore.GREEN}{linhas_arquivo:,}{Style.RESET_ALL} linhas")
            else:
                logger.warning(f"⚠️ {arquivo.name}: Nenhuma planilha válida")

    if not todas_planilhas:
        logger.error(f"❌ Prefixo '{prefixo}': Nenhuma planilha válida encontrada")
        return None

    logger.info(f"🔄 Consolidando {len(todas_planilhas)} planilhas...")
    
    try:
        # Consolidação com barra de progresso
        with tqdm(desc="🔗 Consolidando dados", total=1) as pbar:
            df_final = pd.concat(todas_planilhas, ignore_index=True)
            pbar.update(1)
        
        # Remove duplicatas se existirem
        linhas_antes = len(df_final)
        df_final = df_final.drop_duplicates()
        linhas_depois = len(df_final)
        
        if linhas_antes != linhas_depois:
            logger.info(f"🧹 Removidas {linhas_antes - linhas_depois:,} linhas duplicadas")

        caminho_saida = PASTA_DESTINO / nome_arquivo_saida
        
        # Salvamento com feedback
        logger.info(f"💾 Salvando arquivo: {nome_arquivo_saida}")
        with tqdm(desc="💾 Salvando", total=1) as pbar:
            df_final.to_excel(caminho_saida, index=False, engine="openpyxl")
            pbar.update(1)
        
        elapsed = time.time() - start_time
        elapsed = elapsed / 60

        tamanho_arquivo = caminho_saida.stat().st_size / 1024 / 1024  # MB
        
        print(f"\n{Fore.GREEN}✅ SUCESSO!{Style.RESET_ALL}")
        print(f"📁 Arquivo: {Fore.CYAN}{nome_arquivo_saida}{Style.RESET_ALL}")
        print(f"📊 Linhas: {Fore.GREEN}{len(df_final):,}{Style.RESET_ALL}")
        print(f"💾 Tamanho: {Fore.YELLOW}{tamanho_arquivo:.1f}MB{Style.RESET_ALL}")
        print(f"⏱️ Tempo: {Fore.MAGENTA}{elapsed:.2f}min{Style.RESET_ALL}")
        
        return len(df_final)
        
    except Exception as e:
        logger.error(f"❌ Erro ao salvar '{nome_arquivo_saida}': {e}")
        return None


# ========== PONTO DE ENTRADA ==========

def main():
    """Função principal com interface melhorada e estatísticas"""
    start_time = time.time()
    
    # Banner inicial
    print(f"\n{Fore.CYAN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.CYAN}{Style.BRIGHT}🚀 COMPILADOR DE RELATÓRIOS - VERSÃO 2.0{Style.RESET_ALL}")
    print(f"{Fore.CYAN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"⏰ Iniciado em: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
    
    # Validação de diretórios
    if not PASTA_ORIGEM.exists():
        logger.critical(f"❌ Pasta de origem não encontrada: {PASTA_ORIGEM}")
        input("\nPressione Enter para sair...")
        return
    
    if not PASTA_DESTINO.exists():
        logger.warning(f"⚠️ Pasta de destino não existe. Criando: {PASTA_DESTINO}")
        PASTA_DESTINO.mkdir(parents=True, exist_ok=True)
        logger.info("✅ Pasta criada com sucesso")
    
    logger.info(f"📂 Origem: {PASTA_ORIGEM}")
    logger.info(f"📁 Destino: {PASTA_DESTINO}")
    logger.info(f"📋 Processando {len(MAPEAMENTO_NOMES)} tipo(s) de relatório")
    
    # Estatísticas
    sucessos = 0
    falhas = 0
    total_linhas = 0
    
    # Processamento com barra de progresso geral
    with tqdm(MAPEAMENTO_NOMES.items(), desc="🎯 Progresso Geral", unit="relatório") as pbar:
        for prefixo, nome_saida in pbar:
            pbar.set_postfix_str(f"Atual: {prefixo[:20]}...")
            
            resultado = compilar_e_salvar(prefixo, nome_saida)
            
            if resultado is not None:
                sucessos += 1
                total_linhas += resultado
            else:
                falhas += 1
    
    # Relatório final
    elapsed = time.time() - start_time
    elapsed = elapsed / 60

    
    print(f"\n{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}📊 RELATÓRIO FINAL{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"✅ Sucessos: {Fore.GREEN}{sucessos}{Style.RESET_ALL}")
    print(f"❌ Falhas: {Fore.RED}{falhas}{Style.RESET_ALL}")
    print(f"📊 Total de linhas processadas: {Fore.CYAN}{total_linhas:,}{Style.RESET_ALL}")
    print(f"⏱️ Tempo total: {Fore.MAGENTA}{elapsed:.2f}min{Style.RESET_ALL}")
    print(f"📁 Arquivos disponíveis em: {Fore.YELLOW}{PASTA_DESTINO}{Style.RESET_ALL}")
    
    if falhas == 0:
        print(f"\n{Fore.GREEN}{Style.BRIGHT}🎉 TODOS OS RELATÓRIOS FORAM PROCESSADOS COM SUCESSO!{Style.RESET_ALL}")
    else:
        print(f"\n{Fore.YELLOW}⚠️ Alguns relatórios falharam. Verifique os logs acima.{Style.RESET_ALL}")
    
    input("\nPressione Enter para finalizar...")
    time.sleep(1)
    os.system('cls' if os.name == 'nt' else 'clear')

if __name__ == "__main__":
    main()
