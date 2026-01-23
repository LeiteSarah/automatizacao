import pandas as pd
from pathlib import Path
import shutil
import warnings
from tqdm import tqdm
import sys
import time
import os
import json
import logging
from typing import List, Optional
from queue import Queue
from threading import Thread
from concurrent.futures import ProcessPoolExecutor
from functools import wraps
from datetime import datetime
import colorama
from colorama import Fore, Style, Back
from dotenv import load_dotenv
import polars as pl

load_dotenv()

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
warnings.filterwarnings("ignore", category=pl.exceptions.PolarsWarning)

colorama.init(autoreset=True)

PASTA_ORIGEM = Path(os.getenv("PASTA_DESTINO_DOWNLOAD"))
PASTA_RELAT_WSYS = Path(os.getenv("PASTA_RELATORIOS_GERAL"))
PASTA_DESTINO = Path(PASTA_RELAT_WSYS / "Base Analitico")
PASTA_DESTINO_CSV = Path(os.getenv("PASTA_RELATORIOS_GERAL_CSV"))

PREFIXO = "RelatorioPainelAnaliticoEstoqueFisicoFiscal"
EXTENSAO = ".xlsx"
N_LINHAS_VALIDADAS = 3
MAX_THREADS = 4
MAX_RETRIES = 3
BACKOFF_SECONDS = 2

STATUS_OK = "OK"
STATUS_INVALIDO = "INVÁLIDO"
STATUS_ERRO = "ERRO"

# Configuração do logging com cores
class ColoredFormatter(logging.Formatter):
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

console_handler = logging.StreamHandler(sys.stdout)
console_handler.setFormatter(ColoredFormatter(
    fmt="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S"
))

logger.addHandler(console_handler)

def log_event(event_type: str, message: str, extra = None):
    log = {
        "event": event_type,
        "message": message,
        "timestamp": time.strftime("%Y-%m-%dT%H:%M:%S"),
        **(extra or {})
    }
    logger.debug(json.dumps(log, ensure_ascii=False))

def retry(max_attempts=3, backoff=1.0):
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            for attempt in range(1, max_attempts + 1):
                try:
                    return func(*args, **kwargs)
                except Exception as e:
                    log_event("retry", f"Erro na tentativa {attempt}: {e}", {"function": func.__name__})
                    if attempt == max_attempts:
                        raise
                    time.sleep(backoff * (2 ** (attempt - 1)))
        return wrapper
    return decorator

def listar_arquivos_validos(pasta: Path, prefixo: str, extensao: str) -> List[Path]:
    return sorted(pasta.glob(f"{prefixo}*{extensao}"), key=lambda f: f.stat().st_mtime)

def extrair_safra(df: pd.DataFrame) -> str:
    """
    Extrai o valor da coluna 'Safra' na PRIMEIRA LINHA DE DADOS (índice 0)
    Valores esperados: '2424', '2425', '2525' (4 dígitos)
    """
    # Verifica se a coluna 'Safra' existe (case-insensitive)
    safra_col = None
    for col in df.columns:
        if col.lower() == 'safra':
            safra_col = col
            break
    
    if not safra_col:
        raise ValueError("Coluna 'Safra' não encontrada nos cabeçalhos")
    
    # Pega o valor da primeira linha da coluna Safra
    safra_value = df.iloc[0][safra_col]
    
    # Converte para string e limpa
    safra_str = str(safra_value).strip()
    
    # Validação do formato (4 dígitos)
    if not safra_str.isdigit() or len(safra_str) != 4:
        raise ValueError(f"Safra inválida: '{safra_str}' - deve ser 4 dígitos (ex: 2424)")
    
    return safra_str

def validar_dataframe(df: pd.DataFrame) -> bool:
    return len(df) >= N_LINHAS_VALIDADAS

def gerar_novo_nome(df: pd.DataFrame) -> str:
    """Gera nome usando apenas a safra extraída"""
    safra = extrair_safra(df)
    return f"Painel {safra}.xlsx"

def processar_leitura(arquivo: Path) -> tuple[Path, str, str]:
    try:
        if not arquivo.exists():
            return (arquivo, STATUS_ERRO, "❌ Arquivo não encontrado")
        
        if arquivo.stat().st_size == 0:
            return (arquivo, STATUS_INVALIDO, "⚠️ Arquivo vazio")
        
        # Lê apenas as 3 primeiras linhas, com a primeira linha como cabeçalho
        df = pd.read_excel(
            arquivo, 
            nrows=N_LINHAS_VALIDADAS, 
            header=0,  # Primeira linha como cabeçalho
            engine="openpyxl"
        )
        
        if not validar_dataframe(df):
            return (arquivo, STATUS_INVALIDO, f"⚠️ Estrutura incompleta: menos de {N_LINHAS_VALIDADAS} linhas")
        
        novo_nome = gerar_novo_nome(df)
        
        if not novo_nome or novo_nome.isspace():
            return (arquivo, STATUS_ERRO, "❌ Falha ao gerar nome do arquivo")
        
        return (arquivo, STATUS_OK, novo_nome)
        
    except pd.errors.EmptyDataError:
        return (arquivo, STATUS_INVALIDO, "⚠️ Arquivo Excel vazio ou sem dados")
    except pd.errors.ParserError as e:
        return (arquivo, STATUS_ERRO, f"❌ Erro de parsing: {str(e)[:50]}...")
    except PermissionError:
        return (arquivo, STATUS_ERRO, "❌ Arquivo em uso ou sem permissão")
    except Exception as e:
        return (arquivo, STATUS_ERRO, f"❌ {type(e).__name__}: {str(e)[:50]}...")

# Restante do código mantido igual
@retry(max_attempts=MAX_RETRIES, backoff=BACKOFF_SECONDS)
def renomear_e_copiar(origem: Path, novo_nome: str, destino: Path):
    destino_final = destino / novo_nome
    novo_caminho = origem.with_name(novo_nome)
    origem.rename(novo_caminho)
    shutil.copy2(novo_caminho, destino_final)

def worker_renomeador(queue: Queue, logs: List[dict]):
    while True:
        item = queue.get()
        if item is None:
            break
        arquivo, status, payload = item

        if status == STATUS_OK:
            try:
                renomear_e_copiar(arquivo, payload, PASTA_DESTINO)
                logs.append({"status": STATUS_OK, "mensagem": f"✔️ {arquivo.name} ➜ {payload}"})
            except Exception as e:
                logs.append({"status": STATUS_ERRO, "mensagem": f"❌ {arquivo.name} — {e}"})
        else:
            logs.append({"status": status, "mensagem": f"{arquivo.name}: {payload}"})
        queue.task_done()

def exibir_resumo(logs: List[dict], tempo_total: float):
    total = len(logs)
    ok = sum(1 for log in logs if log["status"] == STATUS_OK)
    invalido = sum(1 for log in logs if log["status"] == STATUS_INVALIDO)
    erro = sum(1 for log in logs if log["status"] == STATUS_ERRO)
    
    print(f"\n{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}📊 RESUMO FINAL - PROCESSAMENTO ANALÍTICO{Style.RESET_ALL}")
    print(f"{Fore.GREEN}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    
    print(f"📦 Total de arquivos: {Fore.CYAN}{total}{Style.RESET_ALL}")
    print(f"✔️  Sucessos: {Fore.GREEN}{ok}{Style.RESET_ALL} ({ok/total*100:.1f}%)" if total > 0 else "✔️  Sucessos: 0")
    print(f"⚠️  Inválidos: {Fore.YELLOW}{invalido}{Style.RESET_ALL} ({invalido/total*100:.1f}%)" if total > 0 else "⚠️  Inválidos: 0")
    print(f"❌ Erros: {Fore.RED}{erro}{Style.RESET_ALL} ({erro/total*100:.1f}%)" if total > 0 else "❌ Erros: 0")
    print(f"⏱️  Tempo total: {Fore.MAGENTA}{tempo_total:.2f}s{Style.RESET_ALL}")
    
    if total > 0:
        print(f"🚀 Velocidade: {Fore.CYAN}{total/tempo_total:.1f} arquivos/s{Style.RESET_ALL}")
    
    print(f"\n{Fore.CYAN}📋 DETALHES POR ARQUIVO:{Style.RESET_ALL}")
    print("-" * 80)
    
    logs_por_status = {
        STATUS_OK: [log for log in logs if log["status"] == STATUS_OK],
        STATUS_INVALIDO: [log for log in logs if log["status"] == STATUS_INVALIDO],
        STATUS_ERRO: [log for log in logs if log["status"] == STATUS_ERRO]
    }
    
    if logs_por_status[STATUS_OK]:
        print(f"\n{Fore.GREEN}✅ SUCESSOS ({len(logs_por_status[STATUS_OK])}){Style.RESET_ALL}")
        for log in logs_por_status[STATUS_OK]:
            print(f"   {Fore.GREEN}✔️{Style.RESET_ALL} {log['mensagem']}")
    
    if logs_por_status[STATUS_INVALIDO]:
        print(f"\n{Fore.YELLOW}⚠️ INVÁLIDOS ({len(logs_por_status[STATUS_INVALIDO])}){Style.RESET_ALL}")
        for log in logs_por_status[STATUS_INVALIDO]:
            print(f"   {Fore.YELLOW}⚠️{Style.RESET_ALL} {log['mensagem']}")
    
    if logs_por_status[STATUS_ERRO]:
        print(f"\n{Fore.RED}❌ ERROS ({len(logs_por_status[STATUS_ERRO])}){Style.RESET_ALL}")
        for log in logs_por_status[STATUS_ERRO]:
            print(f"   {Fore.RED}❌{Style.RESET_ALL} {log['mensagem']}")
    
    if erro == 0 and ok > 0:
        print(f"\n{Fore.GREEN}{Style.BRIGHT}🎉 TODOS OS ARQUIVOS FORAM PROCESSADOS COM SUCESSO!{Style.RESET_ALL}")
    elif ok == 0:
        print(f"\n{Fore.RED}❌ Nenhum arquivo foi processado com sucesso.{Style.RESET_ALL}")
    else:
        print(f"\n{Fore.YELLOW}⚠️ Processamento concluído com algumas falhas.{Style.RESET_ALL}")

def excluir_arquivos():
    for file in PASTA_ORIGEM.glob('*.xlsx'):
        print(f"{Style.RESET_ALL} Deletando arquivo {file}")
        file.unlink()

def xlsx_to_csv():
    for file in PASTA_ORIGEM.glob("Painel*.xlsx"):
        logger.info(f"Transformando arquivo {file.name} em csv...")
        df = pl.read_excel(file.absolute())
        csv_path = PASTA_DESTINO_CSV / f"{file.stem}.csv"

        try:
            df.write_csv(csv_path, separator=";", include_bom=True)
            logger.info(f"Arquivo {csv_path} gerado com sucesso!")
        except Exception as e:
            logger.error(f"Não foi possível realizar a conversão. Erro: {e}")

def main(max_workers: Optional[int] = None):
    start_time = time.time()
    
    print(f"\n{Fore.MAGENTA}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"{Fore.MAGENTA}{Style.BRIGHT}📊 PROCESSADOR ANALÍTICO - VERSÃO 2.0{Style.RESET_ALL}")
    print(f"{Fore.MAGENTA}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
    print(f"⏰ Iniciado em: {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
    
    logger.info(f"📂 Origem: {PASTA_ORIGEM}")
    logger.info(f"📁 Destino: {PASTA_DESTINO}")
    
    if not PASTA_ORIGEM.exists():
        logger.error(f"❌ Pasta de origem não encontrada: {PASTA_ORIGEM}")
        input("\nPressione Enter para sair...")
        return
    
    if not PASTA_DESTINO.exists():
        logger.warning(f"⚠️ Pasta de destino não existe. Criando: {PASTA_DESTINO}")
        try:
            PASTA_DESTINO.mkdir(parents=True, exist_ok=True)
            logger.info("✅ Pasta criada com sucesso")
        except Exception as e:
            logger.error(f"❌ Erro ao criar pasta de destino: {e}")
            input("\nPressione Enter para sair...")
            return
    
    arquivos = listar_arquivos_validos(PASTA_ORIGEM, PREFIXO, EXTENSAO)
    if not arquivos:
        logger.warning("⚠️ Nenhum arquivo encontrado.")
        input("\nPressione Enter para sair...")
        return
    
    max_workers = max_workers or min(os.cpu_count(), len(arquivos)) # type: ignore
    logger.info(f"🚀 Iniciando processamento com {max_workers} workers")
    logger.info(f"📋 Processando {len(arquivos)} arquivo(s) com prefixo '{PREFIXO}'")
    logger.info(f"🔧 Configurações: {N_LINHAS_VALIDADAS} linhas validadas, {MAX_RETRIES} tentativas")
    
    logs = []
    queue = Queue()
    threads = [Thread(target=worker_renomeador, args=(queue, logs), daemon=True) for _ in range(MAX_THREADS)]
    
    for t in threads:
        t.start()
    
    with tqdm(
        total=len(arquivos), 
        desc="📊 Processando arquivos", 
        unit="arquivo", 
        ncols=100,
        bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}, {rate_fmt}]"
    ) as pbar:
        with ProcessPoolExecutor(max_workers=max_workers) as executor:
            for resultado in executor.map(processar_leitura, arquivos):
                queue.put(resultado)
                arquivo, status, _ = resultado
                if status == STATUS_OK:
                    pbar.set_postfix_str(f"✅ {arquivo.name[:20]}...")
                elif status == STATUS_ERRO:
                    pbar.set_postfix_str(f"❌ {arquivo.name[:20]}...")
                else:
                    pbar.set_postfix_str(f"⚠️ {arquivo.name[:20]}...")
                pbar.update(1)
    
    queue.join()
    for _ in threads:
        queue.put(None)
    for t in threads:
        t.join()
    
    tempo_total = time.time() - start_time
    exibir_resumo(logs, tempo_total)
    
    print(f"\n📁 Arquivos disponíveis em: {Fore.YELLOW}{PASTA_DESTINO}{Style.RESET_ALL}")

    logger.info(f"\nIniciando transformação dos relatórios para CSV")
    xlsx_to_csv()
    print(f"\n📁 Arquivos disponíveis em: {Fore.YELLOW}{PASTA_DESTINO_CSV}{Style.RESET_ALL}")
    input("\nPressione Enter para finalizar...")

def menu_principal():
    while True:
        os.system('cls' if os.name == 'nt' else 'clear')
        
        print(f"\n{Fore.MAGENTA}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
        print(f"{Fore.MAGENTA}{Style.BRIGHT}🔧 GERENCIADOR DE RENOMEAÇÃO DE ARQUIVOS - VERSÃO 2.0{Style.RESET_ALL}")
        print(f"{Fore.MAGENTA}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
        print(f"⏰ {datetime.now().strftime('%d/%m/%Y às %H:%M:%S')}")
        
        print(f"\n{Fore.WHITE}{Style.BRIGHT}DESEJA EXCLUIR OS RELATÓRIOS?{Style.RESET_ALL}")
        print(f"{Fore.CYAN}1.{Style.RESET_ALL} ✅ Sim")
        print(f"{Fore.CYAN}2.{Style.RESET_ALL} ❌ Não")
        print(f"{Fore.MAGENTA}{Style.BRIGHT}{'='*80}{Style.RESET_ALL}")
        
        try:
            opcao = input(f"\n{Fore.WHITE}Escolha uma opção (1-2): {Style.RESET_ALL}").strip()
            
            if opcao == "1":
                excluir_arquivos()
                break
            elif opcao == "2":
                print(f"\n{Fore.GREEN}👋 Saindo do programa...{Style.RESET_ALL}")
                break
            else:
                logger.error("❌ Opção inválida! Escolha entre 1-2.")
                input("\nPressione Enter para continuar...")
                
        except KeyboardInterrupt:
            print(f"\n\n{Fore.YELLOW}👋 Programa interrompido pelo usuário.{Style.RESET_ALL}")
            break
        except Exception as e:
            logger.error(f"❌ Erro inesperado: {e}")
            input("\nPressione Enter para continuar...")

if __name__ == "__main__":
    main(max_workers=6)
    menu_principal()
    os.system('cls' if os.name == 'nt' else 'clear')