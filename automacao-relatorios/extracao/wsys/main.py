import os
import datetime
from dateutil.relativedelta import relativedelta
import logging
from pathlib import Path
import warnings

import httpx
import polars as pl
from dotenv import load_dotenv
from cryptography.hazmat.primitives import padding
from cryptography.hazmat.primitives.ciphers import Cipher, algorithms, modes

import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
warnings.filterwarnings("ignore", category=pl.exceptions.PolarsWarning)


# -----------------------------------------------------------------------------
# Configurações
# -----------------------------------------------------------------------------

load_dotenv()

DATA_ATUAL_FORMAT = datetime.date.today() 
DATA_INICIAL_FORMAT = DATA_ATUAL_FORMAT - relativedelta(months=3) 

DATA_ATUAL = DATA_ATUAL_FORMAT.isoformat() 
DATA_INICIAL = DATA_INICIAL_FORMAT.isoformat()

PASTA_DESTINO_EXTRACAO = Path(os.getenv("PASTA_DESTINO_DOWNLOAD"))
PASTA_DESTINO_CSV = Path(os.getenv("PASTA_RELATORIOS_GERAL_CSV"))

PASTA_DESTINO_EXTRACAO.mkdir(parents=True, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
logger = logging.getLogger(__name__)

# -----------------------------------------------------------------------------
# Segurança
# -----------------------------------------------------------------------------

def encrypt_password(password: str) -> str:
    key_hex = "e0ea5c368691eccca2e8c1bd2b76caf93ebb6167ff4f9354bb613ffe62733e42"
    key = bytes.fromhex(key_hex)

    iv = os.urandom(16)

    padder = padding.PKCS7(128).padder()
    padded = padder.update(password.encode()) + padder.finalize()

    cipher = Cipher(algorithms.AES(key), modes.CBC(iv))
    encryptor = cipher.encryptor()

    encrypted = encryptor.update(padded) + encryptor.finalize()
    return iv.hex() + encrypted.hex()

# -----------------------------------------------------------------------------
# Autenticação
# -----------------------------------------------------------------------------

def obter_token() -> str:
    url = "https://wsys.chsinc.com/api/login"

    payload = {
        "Login": os.getenv("LOGIN_WSYS"),
        "Senha": encrypt_password(os.getenv("SENHA_WSYS")),
        "CD_Empresa": "",
        "Token": ""
    }

    headers = {
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0"
    }

    logger.info("Realizando login no WSYS...")

    with httpx.Client(verify=False, timeout=30) as client:
        response = client.post(url, json=payload, headers=headers)

    response.raise_for_status()

    token = response.json().get("Token")
    if not token:
        raise RuntimeError("Token não retornado pela API")

    logger.info("Login realizado com sucesso")
    return token

TOKEN = obter_token()

# -----------------------------------------------------------------------------
# Transformação (Polars)
# -----------------------------------------------------------------------------

def transformar_csv(file_path: Path) -> None:
    logger.info(f"Convertendo {file_path.name} para CSV")

    df = pl.read_excel(file_path)

    csv_path = PASTA_DESTINO_CSV / f"{file_path.stem}.csv"
    df.write_csv(csv_path, separator=";", include_bom=True)

    logger.info(f"CSV gerado: {csv_path.name}")

# -----------------------------------------------------------------------------
# Consumo da API
# -----------------------------------------------------------------------------

def usar_api(
    file_name: str,
    url_api: str,
    payload_api: dict,
) -> None:

    headers = {
        "Authorization": f"Bearer {TOKEN}",
        "Content-Type": "application/json",
        "Connection": "keep-alive",
    }

    logger.info(f"Solicitando relatório: {file_name}")

    with httpx.Client(verify=False, timeout=900) as client:
        response = client.post(
            url=url_api,
            headers=headers,
            json=payload_api
        )

    response.raise_for_status()

    file_path = PASTA_DESTINO_EXTRACAO / file_name

    with open(file_path, "wb") as f:
        f.write(response.content)

    logger.info(f"Arquivo salvo: {file_path}")

    transformar_csv(file_path)


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------

def main():
    # Adiantamento
    logger.info("Processando Relatório Adiantamento")

    usar_api(
            file_name="rel_adiantanto.xlsx",
            url_api="https://wsys.chsinc.com/api/financeiro/LancamentoAdiantamento/report",
            payload_api={
                "NM_Report": "Adiantamento Movimentos",
                "ColumnsReport": [
                    {
                        "column": "Id_Adto",
                        "description": "Código"
                    },
                    {
                        "column": "CD_Externo",
                        "description": "Código Externo"
                    },
                    {
                        "column": "Nr_Contrato",
                        "description": "Número Contrato"
                    },
                    {
                        "column": "ST_Adto",
                        "description": "Status"
                    },
                    {
                        "column": "Tp_Movimento",
                        "description": "Tipo Movimento"
                    },
                    {
                        "column": "DT_Lancto",
                        "description": "Data de Lançamento"
                    },
                    {
                        "column": "Empresa",
                        "description": "Nome da Empresa"
                    },
                    {
                        "column": "Clifor",
                        "description": "Nome do Cliente/Fornecedor"
                    },
                    {
                        "column": "CPF_CNPJ",
                        "description": "CPF/CNPJ",
                        "format": {
                            "type": "Text"
                        }
                    },
                    {
                        "column": "NegociadorCompradorContrato",
                        "description": "Comprador Contrato"
                    },
                    {
                        "column": "CD_Moeda",
                        "description": "Moeda"
                    },
                    {
                        "column": "DS_Adto",
                        "description": "Descrição"
                    },
                    {
                        "column": "DS_TPLimite",
                        "description": "Tipo Adiantamento"
                    },
                    {
                        "column": "Nr_Pedido",
                        "description": "Número do Pedido"
                    },
                    {
                        "column": "Banco",
                        "description": "Banco"
                    },
                    {
                        "column": "Nr_Conta",
                        "description": "Nr Conta",
                        "format": {
                            "type": "Text"
                        }
                    },
                    {
                        "column": "Nr_Agencia",
                        "description": "Nr Agencia"
                    },
                    {
                        "column": "Vl_Adto",
                        "description": "Vl. Adto"
                    },
                    {
                        "column": "Vl_Pago",
                        "description": "Vl. Pago"
                    },
                    {
                        "column": "Vl_Recebido",
                        "description": "Vl. Recebido"
                    },
                    {
                        "column": "Vl_Juro_pago",
                        "description": "Vl. Juros Pago"
                    },
                    {
                        "column": "Vl_Juro_Recebido",
                        "description": "Vl. Juros Recebido"
                    },
                    {
                        "column": "PC_TaxaJuro",
                        "description": "% Juros"
                    },
                    {
                        "column": "Vl_Desconto_Concedido",
                        "description": "Vl. Desc. Concedido"
                    },
                    {
                        "column": "Vl_Desconto_Recebido",
                        "description": "Vl. Desc. Recebido"
                    },
                    {
                        "column": "VL_TaxaCotacao",
                        "description": "Vl. Taxa Cotação"
                    },
                    {
                        "column": "Vl_AtualAdto",
                        "description": "Vl. Atual"
                    },
                    {
                        "column": "DT_Alt",
                        "description": "Dt. Alt"
                    },
                    {
                        "column": "CliforCompradorContrato",
                        "description": "Clifor Contrato"
                    },
                    {
                        "column": "Nr_LoteIntegrado",
                        "description": "Lote Integrado"
                    }
                ],
                "Id_Adto": 0,
                "Translate": [
                    {
                        "Field": "Tp_Movimento",
                        "TranslatedCondition": [
                            {
                                "condition": "C",
                                "Translated": "Concedido"
                            },
                            {
                                "condition": "R",
                                "Translated": "Recebido"
                            }
                        ]
                    }
                ]
            }
    )

    # Aprovação
    logger.info("Processando Relatório Aprovação")
    usar_api(
        file_name="rel_aprovacao.xlsx",
        url_api="https://wsys.chsinc.com/api/financeiro/aprovacaoprocessafinanccontrato/getReport",
        payload_api={
    "NM_Report": "Aprovação e Processamento Financeiro de Contratos",
    "ColumnsReport": [
        {
            "column": "Nr_Contrato",
            "description": "Contrato"
        },
        {
            "column": "Id_Fixacao",
            "description": "Fixação"
        },
        {
            "column": "ID_ProgFinanc",
            "description": "Lote"
        },
        {
            "column": "ID_Travamento",
            "description": "Trav. Cambial"
        },
        {
            "column": "VL_TaxaCotacaoProgram",
            "description": "Taxa de Câmbio"
        },
        {
            "column": "CD_Empresa",
            "description": "Empresa"
        },
        {
            "column": "CD_Clifor",
            "description": "Cliente/Fornecedor"
        },
        {
            "column": "NM_Clifor",
            "description": "Nome do Cliente/Fornecedor"
        },
        {
            "column": "CD_Produto",
            "description": "Produto"
        },
        {
            "column": "DS_Moeda_Singular",
            "description": "Moeda"
        },
        {
            "column": "Login_Criacao",
            "description": "Criação"
        },
        {
            "column": "Login_Aprovacao",
            "description": "Aprovação"
        },
        {
            "column": "Login_Liquidacao",
            "description": "Liquidação"
        },
        {
            "column": "Login_Processamento",
            "description": "Processamento"
        },
        {
            "column": "DT_Programacao",
            "description": "Data",
            "format": {
                "type": "DateTimeHour"
            }
        },
        {
            "column": "DT_Pgto",
            "description": "Pagamento",
            "format": {
                "type": "DateTime"
            }
        },
        {
            "column": "DT_Aprovacao",
            "description": "Aprovação",
            "format": {
                "type": "DateTimeHour"
            }
        },
        {
            "column": "DT_Processamento",
            "description": "Processamento",
            "format": {
                "type": "DateTimeHour"
            }
        },
        {
            "column": "DT_Liquidacao",
            "description": "Liquidação",
            "format": {
                "type": "DateTimeHour"
            }
        },
        {
            "column": "QTD_Programado",
            "description": "Quantidade Programada"
        },
        {
            "column": "QTD_CreditoGMO",
            "description": "Quantidade Crédito GMO"
        },
        {
            "column": "VL_Royalties",
            "description": "Valor Royalties"
        },
        {
            "column": "VL_RetencoesMoedaProgramacao",
            "description": "Valor Retenções"
        },
        {
            "column": "VL_TravAmortiz_USD",
            "description": "Valor Travamento USD"
        },
        {
            "column": "VL_AdtoAmortizar",
            "description": "Valor Adiantamento"
        },
        {
            "column": "VL_CessaoCredito",
            "description": "Valor Cessão de Crédito"
        },
        {
            "column": "VL_FinanceiroAvulso",
            "description": "Valor Financeiro Avulso"
        },
        {
            "column": "VL_TotalProgramado",
            "description": "Valor Total Programado"
        },
        {
            "column": "VL_LiquidoFinal",
            "description": "Valor Líquido Final"
        },
        {
            "column": "VL_AComplementar",
            "description": "Valor a complementar"
        },
        {
            "column": "VL_Saldo",
            "description": "Saldo"
        },
        {
            "column": "ST_AutorizReport",
            "description": "Situação"
        },
        {
            "column": "ST_Aprovacao",
            "description": "Aprovação"
        },
        {
            "column": "NR_ContaCorr",
            "description": "Dados Bancários"
        },
        {
            "column": "DS_Observacao",
            "description": "Observações"
        }
    ],
    "CD_Produto": "",
    "CD_Empresa": "",
    "Translate": [
        {
            "Field": "ST_Aprovacao",
            "TranslatedCondition": [
                {
                    "Condition": "S",
                    "Translated": "Aprovado"
                },
                {
                    "Condition": "R",
                    "Translated": "Reprovado"
                },
                {
                    "Condition": "A",
                    "Translated": "Aguardando Aprovação"
                },
                {
                    "Condition": "N",
                    "Translated": "Aguardando Aprovação"
                }
            ]
        },
        {
            "Field": "ST_AutorizReport",
            "TranslatedCondition": [
                {
                    "Condition": "S",
                    "Translated": "Aprovado"
                },
                {
                    "Condition": "A",
                    "Translated": "Aguardando Processamento"
                },
                {
                    "Condition": "N",
                    "Translated": "Aguardando Aprovação"
                },
                {
                    "Condition": "R",
                    "Translated": "Reprovado"
                },
                {
                    "Condition": "P",
                    "Translated": "Processado"
                },
                {
                    "Condition": "X",
                    "Translated": "Aguardando Complemento"
                },
                {
                    "Condition": "L",
                    "Translated": "Liquidado"
                }
            ]
        }
    ]
}
    )

    # Listagem de Contratos
    logger.info("Processando Relatório Listagem de Contratos")
    usar_api(
            file_name="rel_listagem_contratos.xlsx",
            url_api="https://wsys.chsinc.com/api/graos/relatoriolistagemdecontratos/export",
            payload_api={
    "ColumnsReport": [
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.TITLE",
            "description": "Listagem de Contratos"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NR_CONTRATO",
            "description": "Contrato"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT._NR_CONTRATO_ORIGEM",
            "description": "Contrato de Origem"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.CD_EMPRESA",
            "description": "Código da Empresa"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_EMPRESA",
            "description": "Nome da Empresa"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.CD_CLIFOR",
            "description": "Código do Cliente/Fornecedor"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_CLIFOR",
            "description": "Nome do Cliente/Fornecedor"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.TP_FRETE",
            "description": "Tipo de Frete"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DS_PRODUTO",
            "description": "Produto"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ESTADO_ORIGEM",
            "description": "Estado Origem"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_ARMAZEM",
            "description": "Armazém"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.TP_MOVIMENTO",
            "description": "Tipo de Movimento"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.TP_CONTRATO",
            "description": "Tipo de Contrato"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_RE",
            "description": "RE"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_DIFERIDO",
            "description": "Diferido"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DT_ABERTURA",
            "description": "Data de Abertura"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DT_INIENTR",
            "description": "Data Início Entrega"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DT_FINENTR",
            "description": "Data Final Entrega"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.SAFRA",
            "description": "Safra"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_REGISTRO",
            "description": "Status"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_GMO",
            "description": "GMO"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DS_UNIDADE",
            "description": "Unidade"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_CONTRATO",
            "description": "Quantidade do Contrato"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_TOTALFIXO",
            "description": "Quantidade Total Fixo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_ENTREGA_FISICO",
            "description": "Quantidade Entrega Físico"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_A_ENTREGAR",
            "description": "Quantidade a Entregar"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_PROGRAMADA_PGTO",
            "description": "Quantidade Programada de Pagamento"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_PROCESSADA",
            "description": "Quantidade Processada"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_A_PAGAR",
            "description": "Quantidade a Pagar"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_ORIGINAL",
            "description": "Quantidade Original"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_ENTREGUE_FISCAL",
            "description": "Quantidade Entregue Fiscal"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_COMPLEMENTO",
            "description": "Quantidade Complemento"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.QTD_DEVOLUCAO",
            "description": "Quantidade de Devolução"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.MOEDA",
            "description": "Moeda"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.VL_FIXO",
            "description": "Valor Fixo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DT_PGTO",
            "description": "Data de Pagamento"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DS_LOCALRETIRADA",
            "description": "Local de Retirada"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.PS_CADENCIADIARIA_TN",
            "description": "Quantidade Cadência Diária (TN)"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.LOGIN",
            "description": "Login"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_NEGOCIADOR",
            "description": "Negociador"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_CORRETORA",
            "description": "Corretora"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ID_LOCAL_ED_TRANSBORDO",
            "description": "Local E/D Transbordo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_LOCAL_ED_TRANSBORDO",
            "description": "Nome Local E/D Transbordo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT._CD_CLIFOR_TRANSBORDO",
            "description": "Código do Cliente/Fornecedor de Transbordo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT._NM_CLIFOR_TRANSBORDO",
            "description": "Nome do Cliente/Fornecedor de Transbordo"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.VL_PEDIDOBARTER",
            "description": "Valor do Pedido Barter"
        },
        {
            "column": "GLOBAL.LABEL.SAIDA",
            "description": "Saída"
        },
        {
            "column": "GLOBAL.LABEL.ENTRADA",
            "description": "Entrada"
        },
        {
            "column": "GLOBAL.LABEL.ATIVO",
            "description": "Ativo"
        },
        {
            "column": "GLOBAL.LABEL.CANCELADO",
            "description": "Cancelado"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.CIF",
            "description": "CIF"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.FOB",
            "description": "FOB"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.PORTO",
            "description": "CIF Porto"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.CARS",
            "description": "CARs Relacionados"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_NEGOCIACAODIRETA",
            "description": "Negociação Direta"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.LABEL.ST_NEGOCIACAODIRETA_N",
            "description": "Não"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.LABEL.ST_NEGOCIACAODIRETA_S",
            "description": "Sim"
        },
        {
            "column": "GLOBAL.LABEL.SIM",
            "description": "Sim"
        },
        {
            "column": "GLOBAL.LABEL.NAO",
            "description": "Não"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.FixoSojaVerde",
            "description": "Fixo Verde"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.FixoDisponivel",
            "description": "Fixo DisponÍvel"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.FixoFuturo",
            "description": "Fixo Futuro"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.AFixarCAD",
            "description": "A Fixar C/ AD"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.FixarSAD",
            "description": "A Fixar S/ AD"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.Balcao",
            "description": "Balcão"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.OFFSHORE_PHISICAL",
            "description": "OFFSHORE PHYSICAL"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.OFFSHORE_PAPER",
            "description": "OFFSHORE PAPER"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.SobraAZProprio",
            "description": "Sobra em AZ Próprio"
        },
        {
            "column": "GRAOS.CONTRATOS.LABEL.COM_RE",
            "description": "c/ RE"
        },
        {
            "column": "GRAOS.CONTRATOS.LABEL.SEM_RE",
            "description": "s/ RE"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.TABELADESCONTO",
            "description": "Tabela Desconto"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_CADENCIA",
            "description": "Cadência"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_LOCALCOLETA",
            "description": "Local de Coleta"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.NM_LOCALDESTINO",
            "description": "Local de Destino"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.PAYER",
            "description": "Payer"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_LANCTOAVULSO",
            "description": "Avulso?"
        },
        {
            "column": "GRAOS.CONTRATOS.BOLETAFIXAR.NRCONTRATOOLDBIZ",
            "description": "Contrato Original Old Biz"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.ST_NEGOCIACAOCONFIRMADA",
            "description": "Negociação Confirmada?"
        },
        {
            "column": "COMPONENTS.INCOTERM.FOB",
            "description": "FOB"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIFARM",
            "description": "CIF Armazém"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIFTRANSB",
            "description": "CIF Transbordo"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIFTRANSF",
            "description": "CIF Transferido"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIFPORTO",
            "description": "CIF Porto"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIF_VENDA",
            "description": "CIF Venda"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIF_VENDATRANSFERIDO",
            "description": "CIF Venda Transferido"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIF_PORTOTRANSFERIDO",
            "description": "CIF Porto Transferido"
        },
        {
            "column": "COMPONENTS.INCOTERM.FOB_VENDA",
            "description": "Fob Venda"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIP",
            "description": "CIP - Santos"
        },
        {
            "column": "COMPONENTS.INCOTERM.FCA",
            "description": "FCA"
        },
        {
            "column": "COMPONENTS.INCOTERM.CIF",
            "description": "CIF"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.DT_CAD",
            "description": "Data Confirmação"
        },
        {
            "column": "GRAOS.RELATORIOLISTAGEMDECONTRATOS.REPORT.USUARIO",
            "description": "Usuário"
        }
    ],
    "Lang": "br",
    "output": "xlsx",
    "CD_Produto": None,
    "CD_Clifor": None,
    "TP_Contrato": None,
    "AnoSafra": None,
    "TP_Movimento": None,
    "DT_Inicio": "2010-01-01",
    "DT_Final": DATA_ATUAL,
    "CD_Empresa": None,
    "ST_Registro": "",
    "Nr_Contrato": None
    }
    )

    # Listagem de Recebimentos
    logger.info("Processando Relatório Listagem de Recebimentos")
    usar_api(
            file_name="rel_listagem_recebimentos.xlsx",
            url_api="https://wsys.chsinc.com/api/graos/rellistagemrecebimento/report",
            payload_api=
            {
                "DT_Inicio": "2025-12-01",
                "DT_Final": DATA_ATUAL,
                "ST_Registro": "",
                "CD_Produto": "",
                "CD_Contratante": "",
                "CD_Local": "",
                "Tp_Pesagem": "",
                "Login_PsBruto": "",
                "browserLanguage": "pt-BR",
                "Output": "xlsx",
                "ColumnsReport": [
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.TP_MOVIMENTO",
                        "description": "Movimento"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NM_EMPRESA",
                        "description": "Empresa"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.DS_PRODUTO",
                        "description": "Produto"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PLACACARRETA",
                        "description": "Placa Carreta"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.DS_LOCAL",
                        "description": "Local"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.DT_BRUTO",
                        "description": "Data Bruto"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NR_LANCTOFISCAL",
                        "description": "Nr. Lancto. Fiscal"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NR_NOTAFISCAL",
                        "description": "Nota Fiscal"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NR_SERIE",
                        "description": "Série"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NR_NOTAPRODUTOR",
                        "description": "NF Produtor"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_BRUTO",
                        "description": "Peso Bruto"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_TARA",
                        "description": "Peso Tara"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_BALANCA",
                        "description": "Peso Balança"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_DIFERENCA",
                        "description": "Peso Diferença"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.QTD_RATEIOLIQ",
                        "description": "Qtd. Rateio"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NR_CONTRATO",
                        "description": "Contrato"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NM_CONTRATANTE",
                        "description": "Contratante"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.INSC_ESTADUAL",
                        "description": "IE"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.LOGIN_PSBRUTO",
                        "description": "Usuário"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.ID_TICKET",
                        "description": "Ticket"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.GMO",
                        "description": "GMO"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.MESSAGES.DADOS_INEXISTENTES",
                        "description": "Não foram encontrados dados para os filtros informados."
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.TITLE.CARD",
                        "description": "Listagem de Recebimentos"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.DADOS_GERAIS",
                        "description": "Dados Gerais"
                    },
                    {
                        "column": "GLOBAL.LABEL.SAIDA",
                        "description": "Saída"
                    },
                    {
                        "column": "GLOBAL.LABEL.ENTRADA",
                        "description": "Entrada"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.DECLARADO",
                        "description": "Declarado"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.CONVENCIONAL",
                        "description": "Convencional"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PARTICIPANTE",
                        "description": "Participante"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.TESTADO",
                        "description": "Testado"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NEGATIVO",
                        "description": "Negativo"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NF_APLICACAO_CHAVEACESSO",
                        "description": "Chave Acesso NF Aplicação"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABELDT_EMISSAO",
                        "description": "Data Emissão"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.CD_PRODUTO",
                        "description": "Produto"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.CD_EMPRESA",
                        "description": "Empresa"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.TRANSPORTADOR",
                        "description": "Transportador"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.LOCAL_DESCARGA",
                        "description": "Local Descarga"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.CNPJ_CPF",
                        "description": "CNPJ/CPF"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.TP_FRETE",
                        "description": "Tipo Frete"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_DESCONTO_PAG",
                        "description": "Peso Desconto Pag."
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NF_APLICACAO_VL_SUBTOTAL",
                        "description": "Vl. Subtotal NF Aplicação"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NF_APLICACAO_VL_UNIT",
                        "description": "Vl. Unit. NF Aplicação"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NF_APLICACAO_CFOP",
                        "description": "CFOP NF Aplicação"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.NM_DEPOSITANTE",
                        "description": "Depositante"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.IE_DEPOSITANTE",
                        "description": "IE Depositante"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.CD_DEPOSITANTE",
                        "description": "Código Depositante"
                    },
                    {
                        "column": "GRAOS.RELLISTAGEMRECEBIMENTOS.LABEL.PS_NOTAFISCAL",
                        "description": "Peso Nota Fiscal"
                    }
                ]
            }
    )

    # Notas Fiscais
    logger.info("Processando Relatório Notas Fiscais")
    usar_api(
            file_name="rel_notas_fiscais.xlsx",
            url_api="https://wsys.chsinc.com/api/faturamento/notafiscal/getReport",
            payload_api={
        "NM_Report": "Notas Fiscais - Entrada/Saída",
        "ColumnsReport": [
            {
                "column": "Nr_LanctoFiscal",
                "description": "Lancto Fiscal"
            },
            {
                "column": "Nr_NotaFiscal",
                "description": "Número Nota Fiscal"
            },
            {
                "column": "DS_Modelo",
                "description": "Modelo"
            },
            {
                "column": "Tp_Movimento",
                "description": "Tipo Movimento"
            },
            {
                "column": "NM_Empresa",
                "description": "Empresa"
            },
            {
                "column": "DT_Emissao",
                "description": "Data de Emissão",
                "format": {
                    "type": "DateTime"
                }
            },
            {
                "column": "DT_SaiEnt",
                "description": "Data de Movimentação",
                "format": {
                    "type": "DateTime"
                }
            },
            {
                "column": "DT_Estorno",
                "description": "Data de Estorno",
                "format": {
                    "type": "DateTime"
                }
            },
            {
                "column": "DT_Cad",
                "description": "Data de Cadastro",
                "format": {
                    "type": "DateTime"
                }
            },
            {
                "column": "NM_Clifor",
                "description": "Cliente / Fornecedor"
            },
            {
                "column": "CD_Sit",
                "description": "Situação"
            },
            {
                "column": "Tp_Nota",
                "description": "Tipo Nota"
            },
            {
                "column": "Nr_Serie",
                "description": "Série"
            },
            {
                "column": "NM_Transportadora",
                "description": "Trasportadora"
            },
            {
                "column": "Chave_Acesso_NFE",
                "description": "Chave de Acesso"
            },
            {
                "column": "VL_Total_Nota",
                "description": "Valor Total da Nota Fiscal",
                "format": {
                    "type": "Number"
                }
            },
            {
                "column": "Nr_LanctoFiscal_Reversao",
                "description": "Lancto Fiscal Reversão"
            },
            {
                "column": "Nr_LanctoFiscal_Revertida",
                "description": "Lancto Fiscal Revertida"
            },
            {
                "column": "ST_DoctoReversivel",
                "description": "Documento Reversível?"
            },
            {
                "column": "QTD_Total_Nota",
                "description": "Quantidade"
            }
        ],
        "Nr_LanctoFiscal": None,
        "CD_Empresa": "",
        "Tp_Movimento": "",
        "DT_EmissaoDe": "2024-01-01",
        "DT_EmissaoAte": DATA_ATUAL,
        "DT_SaiEntDe": "",
        "DT_SaiEntAte": "",
        "Chave_Acesso_NFE": "",
        "Nr_Contrato": None,
        "Nr_Pedido": None,
        "CD_Clifor": "",
        "CD_Transportadora": "",
        "Tp_Nota": "",
        "CD_Sit": "",
        "ST_Registro": "",
        "CD_CondPGTO": "",
        "CD_Modelo": "",
        "sortOrder": "asc",
        "sortField": "CD_Empresa",
        "pageNumber": 1,
        "pageSize": 20,
        "Translate": [
            {
                "Field": "Tp_Nota",
                "TranslatedCondition": [
                    {
                        "Condition": "P",
                        "Translated": "Própria"
                    },
                    {
                        "Condition": "T",
                        "Translated": "Terceiro"
                    }
                ]
            },
            {
                "Field": "ST_DoctoReversivel",
                "TranslatedCondition": [
                    {
                        "Condition": "S",
                        "Translated": "Sim"
                    },
                    {
                        "Condition": "N",
                        "Translated": "Não"
                    }
                ]
            },
            {
                "Field": "CD_Sit",
                "TranslatedCondition": [
                    {
                        "Condition": "100",
                        "Translated": "Autorizada"
                    },
                    {
                        "Condition": "103",
                        "Translated": "Transmitida"
                    },
                    {
                        "Condition": "102",
                        "Translated": "Inutilizada"
                    },
                    {
                        "Condition": "C",
                        "Translated": "Cancelada"
                    }
                ]
            },
            {
                "Field": "Tp_Movimento",
                "TranslatedCondition": [
                    {
                        "Condition": "E",
                        "Translated": "Entrada"
                    },
                    {
                        "Condition": "S",
                        "Translated": "Saída"
                    }
                ]
            }
        ]
    }
    )   

    # Penhor e Cessão
    logger.info("Processando Relatório Penhor e Cessão")
    usar_api(
            file_name="rel_penhor_cessao.xlsx",
            url_api="https://wsys.chsinc.com/api/graos/penhorcontrato/getReport",
            payload_api={
        "NM_Report": "Validação de Pagamento Contrato e Penhor",
        "ColumnsReport": [
            {
                "column": "ID_Penhor",
                "description": "Código"
            },
            {
                "column": "Nr_Contrato",
                "description": "Contrato"
            },
            {
                "column": "TP_Penhor",
                "description": "Tipo Penhor"
            },
            {
                "column": "CD_CliforCredor",
                "description": "Código Cliente/Fornecedor"
            },
            {
                "column": "NM_CliforCredor",
                "description": "Cliente/Fornecedor"
            },
            {
                "column": "CD_Banco",
                "description": "Banco"
            },
            {
                "column": "DS_Banco",
                "description": "Descrição Banco"
            },
            {
                "column": "Nr_Agencia",
                "description": "Agência",
                "format": {
                    "type": "Text"
                }
            },
            {
                "column": "Nr_Conta",
                "description": "Conta",
                "format": {
                    "type": "Text"
                }
            },
            {
                "column": "TP_Amortiz",
                "description": "Tipo de Amortização"
            },
            {
                "column": "DT_Pagto",
                "description": "Data de Pagamento"
            },
            {
                "column": "CD_Moeda",
                "description": "Moeda"
            },
            {
                "column": "VL_Referencia",
                "description": "Valor Referência"
            },
            {
                "column": "LoginUsr",
                "description": "Login Edição"
            },
            {
                "column": "DS_Observacao",
                "description": "Observação"
            }
        ],
        "ID_Penhor": "",
        "Nr_Contrato": "",
        "CD_CliforCredor": "",
        "TP_Penhor": "",
        "Translate": [
            {
                "Field": "TP_Penhor",
                "TranslatedCondition": [
                    {
                        "Condition": "P",
                        "Translated": "Penhor Bancário"
                    },
                    {
                        "Condition": "S",
                        "Translated": "Cessão Crédito"
                    }
                ]
            },
            {
                "Field": "TP_Amortiz",
                "TranslatedCondition": [
                    {
                        "Condition": "P",
                        "Translated": "Programação"
                    },
                    {
                        "Condition": "A",
                        "Translated": "Adiantamento"
                    }
                ]
            }
        ]
    }
    )

    # Travamento de Câmbio
    logger.info("Processando Relatório Travamento de Câmbio")
    usar_api(
            file_name="rel_travamento_cambio.xlsx",
            url_api="https://wsys.chsinc.com/api/financeiro/reltravamentocambio/report",
            payload_api={
        "CD_Produto": "",
        "AnoSafra": "",
        "sortOrder": "asc",
        "sortField": "CD_Produto",
        "pageNumber": 1,
        "pageSize": 20,
        "Output": "xlsx",
        "ColumnsReport": [
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.TITLE.CARD",
                "description": "Relatório Travamento de Câmbio"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.ID_TRAVAMENTO",
                "description": "Travamento"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.ID_FIXACAO",
                "description": "Fixação"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.CD_EMPRESA",
                "description": "Código Empresa"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.CD_CLIFOR",
                "description": "Código Clifor"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.QTD_CONTRATO",
                "description": "Quantidade Contrato"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.ANOSAFRA",
                "description": "Safra"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.CD_PRODUTO",
                "description": "Produto"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DS_PRODUTO",
                "description": "Descrição Produto"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.CD_UNIDQTD",
                "description": "Código Unidade"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.NR_CONTRATO",
                "description": "Contrato"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.NRCONTRATOORIGEM",
                "description": "Contrato Origem"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.QTD_AFIXAR",
                "description": "Quantidade Fixar"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.QTD_FIXADA",
                "description": "Quantidade Fixada"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.QTD_TRAVADA",
                "description": "Quantidade Travada"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.CD_MOEDACAMBIO",
                "description": "Moeda Câmbio"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.VL_TAXACAMBIO",
                "description": "Valor Taxa Câmbio"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.TP_TRAVAMENTO",
                "description": "Tipo de Travamento"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.VL_SALDO_AMORTIZAR",
                "description": "Saldo Amortizar"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.VL_CAMBIO_A_TRAVAR",
                "description": "Câmbio a Travar"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.VL_CAMBIOTRAVADO",
                "description": "Valor Câmbio Travado"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.VL_FIXADO",
                "description": "Valor Fixado"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DT_TRAVAMENTO",
                "description": "Data Travamento"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DT_CAD",
                "description": "Data Cadastro"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DT_ABERTURA",
                "description": "Data Abertura"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DT_TERMINOCONTRATO",
                "description": "Data Término Contrato"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.ST_REGISTRO",
                "description": "Registro"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.ST_NEGOCIACAOCONFIRMADA",
                "description": "Negociação Confirmada?"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.DT_CONFIRMACAO",
                "description": "Data Confirmação"
            },
            {
                "column": "FINANCEIRO.RELTRAVAMENTOCAMBIO.REPORT.LOGINENVIO",
                "description": "Usuário"
            },
            {
                "column": "GLOBAL.LABEL.ATIVO",
                "description": "Ativo"
            },
            {
                "column": "GLOBAL.LABEL.CANCELADO",
                "description": "Cancelado"
            },
            {
                "column": "GLOBAL.LABEL.SIM",
                "description": "Sim"
            },
            {
                "column": "GLOBAL.LABEL.NAO",
                "description": "Não"
            }
        ]
    }
    )

    dict_safras = {
            "compl_dev": ["2223", "2323", "2324", "2424", "2425", "2525", "2526"],
            "desembarque": ["2223", "2324", "2425", "2526"]
        }

    for rel in dict_safras.keys():
        for safra in dict_safras[rel]:
            if rel == "compl_dev":

            # Complemento e Devolução
                logger.info(f"Processando relatório de Complemento e devolução Safra: {safra}")
                usar_api(
                    file_name=f"rel_compl_devolucao{safra}.xlsx",
                    url_api="https://wsys.chsinc.com/api/faturamento/complementodevolucao/getReport",
                    payload_api={
                "NM_Report": "Complemento e Devolução NF",
                "ColumnsReport": [
                    {
                        "column": "Nr_Contrato",
                        "description": "Contrato"
                    },
                    {
                        "column": "Nr_Pedido",
                        "description": "Pedido"
                    },
                    {
                        "column": "ID_PedidoItem",
                        "description": "Item"
                    },
                    {
                        "column": "NR_ContratoOrigem",
                        "description": "Contrato Origem"
                    },
                    {
                        "column": "NM_TpPesagem",
                        "description": "Tipo de Pesagem"
                    },
                    {
                        "column": "DS_Safra",
                        "description": "Safra"
                    },
                    {
                        "column": "NM_Empresa",
                        "description": "Empresa"
                    },
                    {
                        "column": "NM_Clifor",
                        "description": "Cliente/Fornecedor"
                    },
                    {
                        "column": "DS_Endereco",
                        "description": "Endereço"
                    },
                    {
                        "column": "InscricaoEstadual",
                        "description": "IE"
                    },
                    {
                        "column": "DS_Produto",
                        "description": "Produto"
                    },
                    {
                        "column": "NM_Local_ED",
                        "description": "Local E/D"
                    },
                    {
                        "column": "FatorS60",
                        "description": "Fator SC60"
                    },
                    {
                        "column": "TIPO",
                        "description": "Divergência"
                    },
                    {
                        "column": "QTD_Fiscal",
                        "description": "Fiscal",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Aplicado",
                        "description": "Aplicado",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Ctr",
                        "description": "Contrato",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Fixada",
                        "description": "Fixo",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Entregue",
                        "description": "Entregue",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Liquidada",
                        "description": "Liquidada",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Open",
                        "description": "Open",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "Vl_Total_ProdutosNota",
                        "description": "Valor Total Nota",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "Vl_Total_Financeiro",
                        "description": "Valor Total Financeiro",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "Vl_Total_Imposto_Retido",
                        "description": "Valor Total Imposto Retido",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "Vl_UnitFixMedio",
                        "description": "Valor Unitário Fixo Médio",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "QTD_Complemento",
                        "description": "Complemento",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "QTD_Devolucao",
                        "description": "Devolução",
                        "format": {
                            "type": "Number",
                            "precision": 0
                        }
                    },
                    {
                        "column": "VL_ComplementoQTD",
                        "description": "Valor Complemento",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "VL_DevolucaoQTD",
                        "description": "Valor Devolução",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "VL_Complemento",
                        "description": "Complemento",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    },
                    {
                        "column": "VL_Devolucao",
                        "description": "Devolução",
                        "format": {
                            "type": "Number",
                            "precision": 2
                        }
                    }
                ],
                "Nr_Contrato": "",
                "Nr_ContratoOrigem": "",
                "CD_Empresa": "",
                "AnoSafra": safra,
                "CD_Produto": "",
                "ID_Local_ED": 0,
                "Nr_LanctoFiscal": 0,
                "ID_Ticket": 0,
                "ID_Aplicacao": 0,
                "CD_Clifor": "",
                "CD_Endereco": "",
                "TIPO": "SEM DIVERGENCIA,COMPLEMENTO QTD,COMPLEMENTO VALOR,DEVOLUCAO QTD,DEVOLUÇÃO VALOR",
                "sortOrder": "desc",
                "sortField": "Nr_Contrato"
            }
                )

            elif rel == "desembarque":
                # Desembarque e conferência
                logger.info(f"Processando relatório de Desembarque e Conferência: {safra}")
                usar_api(
                    file_name=f"rel_desembarque_conf_{safra}.xlsx",
                    url_api="https://wsys.chsinc.com/api/logistica/estoquetransito/gerarPlanilhaExportNotasDesembarque",
                    payload_api={
        "CD_Empresa": "",
        "AnoSafra": str(safra),
        "CD_Produto": "",
        "CD_Cidade": "",
        "PlacaRef": "",
        "Nr_Serie": "",
        "DT_IniTransito": None,
        "DT_FinTransito": None,
        "TP_Modal": "",
        "sortOrder": "desc",
        "sortField": "ID_Local_ED",
        "pageNumber": 1,
        "pageSize": 20,
        "ST_DisponivelProcessamento": "",
        "ColumnsReport": [
            {
                "column": "ID_LanET",
                "description": "Lancto Trânsito"
            },
            {
                "column": "CD_Empresa",
                "description": "Empresa"
            },
            {
                "column": "CD_Produto",
                "description": "Produto"
            },
            {
                "column": "DS_Produto",
                "description": "Descrição"
            },
            {
                "column": "AnoSafra",
                "description": "Safra"
            },
            {
                "column": "PlacaRef",
                "description": "Placa"
            },
            {
                "column": "ID_Local_ED",
                "description": "Local E/D"
            },
            {
                "column": "NM_Local_ED",
                "description": "Nome Local E/D"
            },
            {
                "column": "TipoLocal",
                "description": "Tipo Local"
            },
            {
                "column": "Nr_LanctoFiscal",
                "description": "Lancto Fiscal"
            },
            {
                "column": "Nr_NotaFiscal",
                "description": "Nota Fiscal"
            },
            {
                "column": "Nr_Serie",
                "description": "Série"
            },
            {
                "column": "DT_Emissao",
                "description": "Data Emissão"
            },
            {
                "column": "DT_SaiEnt",
                "description": "Data Saída/Entrada"
            },
            {
                "column": "TP_Modal",
                "description": "Tipo Modal"
            },
            {
                "column": "QTD_Transito",
                "description": "Quantidade Transito"
            },
            {
                "column": "QT_DiasTransito",
                "description": "Dias Trânsito"
            },
            {
                "column": "ID_Local_ED_Descarregado",
                "description": "Local E/D Descarga"
            },
            {
                "column": "NM_Local_ED_Descarregado",
                "description": "Local Descarga"
            },
            {
                "column": "DT_Desembarque",
                "description": "Data Desembarque"
            },
            {
                "column": "QTD_Chegada",
                "description": "Quantidade Chegada"
            },
            {
                "column": "QTD_DescontoClassif",
                "description": "Desconto de Classificação"
            }
        ]
    }
    )
                
        # Cif Transbordo
    logger.info("Processando Relatório Cif Transbordo")
    usar_api(
            file_name="rel_cif_transbordo.xlsx",
            url_api="https://wsys.chsinc.com/api/graos/relciftransbordotrocaantecipada/report",
            payload_api={
    "CD_Empresa": "",
    "PlacaCarreta": "",
    "CD_Produto": "",
    "CD_Contratante": "",
    "CD_Fornecedor": "",
    "DT_Ini_Mov": "2025-01-01",
    "DT_Fin_Mov": DATA_ATUAL,
    "Output": "xlsx",
    "ColumnsReport": [
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.TITLE.CARD",
            "description": "CIF - Troca Antecipada"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.LABEL.DADOS_GERAIS",
            "description": "Dados Gerais"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.LABEL.NR_CONTRATO",
            "description": "Contrato"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.PEDIDO",
            "description": "Pedido"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.PLACA",
            "description": "Placa"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.EMPRESA",
            "description": "Empresa"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.CONTRATANTE",
            "description": "Contratante"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.FORNECEDOR",
            "description": "Fornecedor"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.END_FORNECEDOR",
            "description": "End. Fornecedor"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.TICKET",
            "description": "Ticket"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.PRODUTO",
            "description": "Produto"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.LANCTO_FISCAL",
            "description": "Nr. Lancto Fiscal"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.NOTA_FISCAL",
            "description": "Nr. Nota Fiscal"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.NR_ITEM",
            "description": "Nr. Item"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.SERIE",
            "description": "Série"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.DT_EMISSAO",
            "description": "Data Emissão"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.DT_SAI_ENT",
            "description": "Data Sai/Ent"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.VL_UNIT",
            "description": "Vl. Unit"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.VL_SUBTOTAL",
            "description": "Vl. Sub Total"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QTD_FISICO",
            "description": "Qtd. Físico"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QTD_FISCAL",
            "description": "Qtd. Fiscal"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QTD_DIF",
            "description": "Qtd. Dif."
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QTD_DESC_TRANSBORDO",
            "description": "Qtd. Descarga Transbordo"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QTD_AJUSTE",
            "description": "Qtd. Ajuste"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.LOCAL_ED",
            "description": "Local E/D"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.DT_DESCARGA",
            "description": "Dt. Descarga"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.TITLE.NOTA_FISCAL",
            "description": "Nota Fiscal"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.DIASTRANSITO",
            "description": "Dias Transito"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.PS_DESCONTOCLASSIF",
            "description": "Desconto Classificação"
        },
        {
            "column": "GRAOS.RELCIFTRANSBORDOTROCAANTECIPADA.REPORT.QUANTIDADELIQUIDA",
            "description": "Quantidade Líquida"
        }
    ]
    }
    )

if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        logger.error(f"Não foi possível realizar o download. Erro: {e}")
    except KeyboardInterrupt:
        logger.error("Processamento interrompido pelo usuário")