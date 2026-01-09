from __future__ import annotations
import json
import shutil
import sys
import os
from pathlib import Path
from datetime import datetime
from typing import Dict, Optional, Tuple, List
import logging
from logging.handlers import RotatingFileHandler
import polars as pl
from compilar import main as comp_main

# -------------------------
# Configurações padrão
# -------------------------
ROOT = Path.cwd()
CONFIG_FILE = Path(r"jsons\Cadastro de Prefixos.json")
LOG_DIR = ROOT / "logs"
LOG_DIR.mkdir(parents=True, exist_ok=True)
LOG_FILE = LOG_DIR / "processamento.log"
# USER_DIR = Path(os.getenv("PASTA_ROOT"))


# Ajuste os caminhos abaixo conforme seu ambiente
PASTA_ORIGEM = Path(r"C:\Users\IAlves\Downloads\Relatorios")
PASTA_DESTINO = Path(r"C:\Users\IAlves\CHS Inc\Relatórios para Atualização - Documentos\General\Relatórios Wsys 2.0")
BASE_CIF = Path(r"C:\Users\IAlves\CHS Inc\Relatórios para Atualização - Documentos\General\Relatórios Wsys 2.0\Base CIF - Troca Antecipada")
BASE_DESEMBARQUE = Path(r"C:\Users\IAlves\CHS Inc\Relatórios para Atualização - Documentos\General\Relatórios Wsys 2.0\Base Desembarque & Conferencia\Desembarque em trânsito")
# PASTA_ONELAKE = Path(USER_DIR / "OneLake - Microsoft\Back Office - Brazil\LH_REPORT_SYSTEM.Lakehouse\Files")

EXTENSAO = ".xlsx"
DEFAULT_MIN_ROWS = 10

# -------------------------
# Logging corporativo
# -------------------------
LOG_FORMAT = "%(asctime)s [%(levelname)s] %(name)s: %(message)s"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"

logger = logging.getLogger("Processor")
logger.setLevel(logging.INFO)

formatter = logging.Formatter(fmt=LOG_FORMAT, datefmt=DATE_FORMAT)

console_handler = logging.StreamHandler(sys.stdout)
console_handler.setFormatter(formatter)
console_handler.setLevel(logging.INFO)

file_handler = RotatingFileHandler(str(LOG_FILE), maxBytes=5_000_000, backupCount=5, encoding="utf-8")
file_handler.setFormatter(formatter)
file_handler.setLevel(logging.DEBUG)

# Evita duplicação de handlers caso o módulo seja importado
if not logger.handlers:
    logger.addHandler(console_handler)
    logger.addHandler(file_handler)
else:
    # garante handlers mínimos
    found_console = any(isinstance(h, logging.StreamHandler) for h in logger.handlers)
    found_file = any(isinstance(h, RotatingFileHandler) for h in logger.handlers)
    if not found_console:
        logger.addHandler(console_handler)
    if not found_file:
        logger.addHandler(file_handler)


# -------------------------
# Funções de configuração (JSON)
# -------------------------
def carregar_config(caminho: Path = CONFIG_FILE) -> Dict[str, str]:
    """
    Carrega o arquivo JSON de prefixos.
    Retorna dicionário prefixo -> nome_final.
    """
    if not caminho.exists():
        logger.debug("Arquivo de configuração não encontrado: %s", caminho)
        return {}
    try:
        with caminho.open("r", encoding="utf-8") as f:
            data = json.load(f)
            if not isinstance(data, dict):
                logger.warning("Formato inválido no arquivo de configuração. Esperado dict.")
                return {}
            logger.debug("Configuração carregada: %d prefixos", len(data))
            return data
    except json.JSONDecodeError as e:
        logger.error("Erro ao decodificar JSON (%s): %s", caminho, e)
        return {}
    except Exception as e:
        logger.error("Erro ao carregar configuração %s: %s", caminho, e)
        return {}


def salvar_config(config: Dict[str, str], caminho: Path = CONFIG_FILE) -> bool:
    """
    Persiste o dicionário de prefixos em JSON.
    """
    try:
        caminho.parent.mkdir(parents=True, exist_ok=True)
        with caminho.open("w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=4)
        logger.debug("Configuração salva (%d prefixos).", len(config))
        return True
    except Exception as e:
        logger.error("Erro ao salvar configuração: %s", e)
        return False


# -------------------------
# Utilitários Excel com Polars
# -------------------------
def validar_excel(caminho: Path, linhas_min: int = DEFAULT_MIN_ROWS) -> bool:
    """
    Valida se um arquivo Excel possui no mínimo 'linhas_min' linhas na primeira planilha.
    Usa polars.read_excel, converte para LazyFrame e faz head(linhas_min).
    """
    try:
        # polars.read_excel retorna DataFrame padrão (não-lazy)
        df = pl.read_excel(caminho)
        if df is None:
            logger.warning("polars.read_excel retornou None para %s", caminho)
            return False
        lf = df.lazy()
        # coletar apenas as primeiras linhas para validar estrutura/contagem
        coletado = lf.head(linhas_min).collect()
        count = coletado.height
        logger.debug("Validação %s: %d linhas (min=%d)", caminho.name, count, linhas_min)
        return count >= linhas_min
    except FileNotFoundError:
        logger.warning("Arquivo não encontrado: %s", caminho)
        return False
    except Exception as e:
        logger.error("Erro ao validar Excel '%s': %s", caminho.name, e)
        return False


# -------------------------
# Processamento de arquivos
# -------------------------
def listar_arquivos_origem(pasta_origem: Path, extensao: str = EXTENSAO) -> List[Path]:
    """
    Lista arquivos na pasta de origem com extensão especificada.
    """
    if not pasta_origem.exists():
        logger.error("Pasta de origem não encontrada: %s", pasta_origem)
        return []
    arquivos = [p for p in pasta_origem.iterdir() if p.is_file() and p.suffix.lower() == extensao.lower()]
    logger.info("Localizados %d arquivo(s) em %s", len(arquivos), pasta_origem)
    return arquivos


def processar_arquivos(pasta_origem: Path = PASTA_ORIGEM,
                       pasta_destino: Path = PASTA_DESTINO,
                       base_cif: Path = BASE_CIF,
                    #    pasta_onelake: Path = PASTA_ONELAKE,
                       linhas_min: int = DEFAULT_MIN_ROWS) -> Tuple[int, int, int]:
    """
    Processa arquivos baseando-se nos prefixos carregados do CONFIG_FILE.
    Retorna (processados, ignorados, erros).
    """
    config = carregar_config()
    if not config:
        logger.error("Nenhum prefixo registrado. Abortando processamento.")
        return 0, 0, 0

    logger.info("Iniciando processamento (origem=%s dest=%s) - %s", pasta_origem, pasta_destino, datetime.now().isoformat())

    arquivos = listar_arquivos_origem(pasta_origem)
    if not arquivos:
        logger.warning("Nenhum arquivo para processar.")
        return 0, 0, 0

    try:
        pasta_destino.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        logger.error("Erro ao assegurar pasta destino: %s", e)
        return 0, 0, 0

    processados = 0
    ignorados = 0
    erros = 0

    for arquivo in arquivos:
        nome = arquivo.name
        prefixo_encontrado: Optional[str] = next((p for p in config.keys() if nome.startswith(p)), None)

        if not prefixo_encontrado:
            logger.debug("Prefixo não encontrado para arquivo: %s", nome)
            ignorados += 1
            continue

        # decide destino especial
        if prefixo_encontrado == "rel_cif_transbordo":
            nome_final = config[prefixo_encontrado]
            destino = base_cif / nome_final
        else:
            nome_final = config[prefixo_encontrado]
            destino = pasta_destino / nome_final

        try:
            # valida arquivo
            valido = validar_excel(arquivo, linhas_min)
            if not valido:
                logger.warning("Arquivo inválido ou insuficiente: %s", nome)
                ignorados += 1
                continue

            # cópia para destino
            try:
                shutil.copy2(arquivo, destino)
                logger.info("Cópia realizada: %s -> %s", nome, destino)
            except Exception as e:
                logger.error("Erro ao copiar %s para %s: %s", nome, destino, e)
                erros += 1
                continue

            # # cópia para OneLake (não crítico)
            # try:
            #     pasta_onelake.mkdir(parents=True, exist_ok=True)
            #     shutil.copy2(arquivo, pasta_onelake / nome)
            #     logger.debug("Cópia para OneLake: %s", nome)
            # except Exception as e:
            #     logger.warning("Falha ao copiar para OneLake (não crítico): %s", e)

            processados += 1

        except PermissionError:
            logger.error("PermissionError ao processar arquivo: %s", nome)
            erros += 1
        except Exception as e:
            logger.error("Erro ao processar %s: %s", nome, e)
            erros += 1

    logger.info("Processamento encerrado. Processados=%d Ignorados=%d Erros=%d", processados, ignorados, erros)
    return processados, ignorados, erros


# -------------------------
# Processamento específico: desembarque
# -------------------------
def validar_diretorios_desembarque(pasta_origem: Path, pasta_destino: Path) -> bool:
    if not pasta_origem.exists():
        logger.error("Pasta de origem não encontrada: %s", pasta_origem)
        return False
    try:
        pasta_destino.mkdir(parents=True, exist_ok=True)
    except Exception as e:
        logger.error("Erro ao criar pasta destino de desembarque: %s", e)
        return False
    return True


def processar_arquivo_desembarque(arquivo: Path, pasta_origem: Path, pasta_destino: Path) -> bool:
    """
    Lê a primeira linha do Excel, extrai 'Safra' e renomeia/copia arquivo.
    """
    try:
        df_head = pl.read_excel(arquivo)
        if df_head is None or df_head.is_empty():
            logger.warning("Arquivo vazio ou sem dados: %s", arquivo.name)
            return False

        # Colunas em minúsculo para busca case-insensitive
        cols_lower = [c.lower() for c in df_head.columns]
        if "safra" not in cols_lower:
            logger.error("Coluna 'Safra' não encontrada em %s", arquivo.name)
            return False

        safra_idx = cols_lower.index("safra")
        col_name = df_head.columns[safra_idx]
        # extrai valor da primeira linha da coluna safra
        try:
            valor = df_head.select(pl.col(col_name)).to_series()[0]
            safra_val = str(valor).strip()
        except Exception:
            logger.warning("Não foi possível extrair valor de 'Safra' em %s", arquivo.name)
            return False

        if not safra_val or safra_val.lower() == "nan":
            logger.warning("Valor de safra inválido para %s", arquivo.name)
            return False

        novo_nome = f"PlanilhaExportNotasDesembarque_Em Transito_{safra_val}.xlsx"
        caminho_temp = pasta_origem / novo_nome
        caminho_final = pasta_destino / novo_nome

        # renomeia dentro da pasta origem e copia para destino
        arquivo.rename(caminho_temp)
        shutil.copy2(caminho_temp, caminho_final)

        tamanho_mb = caminho_final.stat().st_size / 1024 / 1024
        logger.info("Arquivo desembarque processado: %s -> %s (Safra=%s, %.1fMB)",
                    arquivo.name, novo_nome, safra_val, tamanho_mb)
        return True

    except Exception as e:
        logger.error("Erro ao processar desembarque %s: %s", arquivo.name if arquivo else "??", e)
        return False


def executar_desembarque(prefixo: str = "rel_desembarque_conf",
                         pasta_origem: Path = PASTA_ORIGEM,
                         pasta_destino: Path = PASTA_DESTINO) -> Tuple[int, int]:
    """
    Encontra arquivos por prefixo e processa via processar_arquivo_desembarque.
    Retorna (sucessos, falhas).
    """
    if not validar_diretorios_desembarque(pasta_origem, pasta_destino):
        return 0, 0

    arquivos = list(pasta_origem.glob(f"{prefixo}*{EXTENSAO}"))
    if not arquivos:
        logger.info("Nenhum arquivo de desembarque encontrado com prefixo: %s", prefixo)
        return 0, 0

    sucessos = 0
    falhas = 0
    for arquivo in arquivos:
        ok = processar_arquivo_desembarque(arquivo, pasta_origem, pasta_destino)
        if ok:
            sucessos += 1
        else:
            falhas += 1

    logger.info("Desembarque finalizado. Sucessos=%d Falhas=%d", sucessos, falhas)
    return sucessos, falhas


# -------------------------
# Funções auxiliares mantidas (registro/listagem) - não executadas automaticamente
# -------------------------
def registrar_prefixo_interativo():
    """
    Mantém a função original para registrar prefixos (interativa).
    Não é chamada automaticamente; disponível para uso manual.
    """
    config = carregar_config()
    try:
        prefixo = input("Digite o prefixo do arquivo: ").strip()
        if not prefixo:
            logger.error("Prefixo não pode estar vazio")
            return
        if prefixo in config:
            logger.warning("Prefixo já existe: %s -> %s", prefixo, config[prefixo])
            resp = input("Deseja sobrescrever? (s/N): ").strip().lower()
            if resp != "s":
                logger.info("Operação cancelada")
                return
        nome_final = input("Digite o nome final desejado: ").strip()
        if not nome_final:
            logger.error("Nome final não pode estar vazio")
            return
        if not nome_final.lower().endswith(".xlsx"):
            nome_final += ".xlsx"
        config[prefixo] = nome_final
        if salvar_config(config):
            logger.info("Prefixo registrado: %s -> %s", prefixo, nome_final)
        else:
            logger.error("Falha ao salvar configuração")
    except KeyboardInterrupt:
        logger.warning("Operação cancelada pelo usuário")
    except Exception as e:
        logger.error("Erro inesperado no registro: %s", e)


def listar_prefixos():
    cfg = carregar_config()
    if not cfg:
        logger.info("Nenhum prefixo registrado")
        return
    for i, (p, n) in enumerate(cfg.items(), 1):
        logger.info("%02d. %s -> %s", i, p, n)


# -------------------------
# Workflow principal (executado automaticamente)
# -------------------------
def main():
    """
    Executa o processamento padrão:
    1) Processamento de arquivos baseados em prefixos (cópia para destinos)
    2) Processamento de desembarque (renomear/copiar)
    Relatório final via logs.
    """
    logger.info("========== INICIANDO WORKFLOW ==========")
    logger.info("Início: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    # Carrega configuração e mostra status resumido
    config = carregar_config()
    logger.info("Prefixos registrados: %d", len(config))

    # Valida pastas origem/destino
    if not PASTA_ORIGEM.exists():
        logger.error("Pasta de origem não encontrada: %s", PASTA_ORIGEM)
        logger.info("Encerrando execução.")
        return

    if not PASTA_DESTINO.exists():
        try:
            PASTA_DESTINO.mkdir(parents=True, exist_ok=True)
            logger.info("Pasta destino criada: %s", PASTA_DESTINO)
        except Exception as e:
            logger.error("Erro ao criar pasta destino: %s", e)
            logger.info("Encerrando execução.")
            return

    # Processamento principal
    proc, ign, err = processar_arquivos(PASTA_ORIGEM, PASTA_DESTINO, BASE_CIF, DEFAULT_MIN_ROWS)

    # Processamento de desembarque
    desp_sucessos, desp_falhas = executar_desembarque(prefixo="rel_desembarque_conf",
                                                     pasta_origem=PASTA_ORIGEM,
                                                     pasta_destino=BASE_DESEMBARQUE)

    # Resumo final
    logger.info("========== RESUMO FINAL ==========")
    logger.info("Arquivos processados: %d", proc)
    logger.info("Arquivos ignorados: %d", ign)
    logger.info("Erros no processamento: %d", err)
    logger.info("Desembarque - sucessos: %d falhas: %d", desp_sucessos, desp_falhas)
    logger.info("Fim: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    logger.info("========== WORKFLOW CONCLUIDO ==========")
    # os.system('cls' if os.name == 'nt' else 'clear')

# -------------------------
# Entrypoint
# -------------------------
if __name__ == "__main__":
    try:
        main()
        logger.info("========== COMPILADOR ==========")
        logger.info("Deseja realizar a compilação de arquivos? 1 (sim) 2 (não)")
        comp_input = int(input())
        if comp_input == 1:
            comp_main()
        elif comp_input == 2:
            os.system('cls' if os.name == 'nt' else 'clear')

            
    except KeyboardInterrupt:
        logger.warning("Execução interrompida pelo usuário")
        raise
    except Exception as e:
        logger.exception("Erro crítico na execução: %s", e)
        raise
