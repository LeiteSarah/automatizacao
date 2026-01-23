# Automação de Relatórios

> **Propósito:** Esse repositório tem por objeitivo versionar e tornar a usuabilidade dos códigos aqui postados independentes e compartilhados com o time.

---

## 📌 Visão Geral

Este repositório contém o projeto **Automação de Relatórios**, desenvolvido com foco em **escala, segurança, manutenibilidade e observabilidade**, seguindo padrões corporativos e boas práticas.

O sistema resolve o problema de **extração e autialização de relatórios**, com integração a **API's externas (Wsys)**.

---

## 🎯 Objetivos do Projeto

- Automatizar: **A atualização dos dados**
- Reduzir: **Custos/tempo/erros operacionais**
- Garantir: **Confiabilidade, auditabilidade e rastreabilidade**
- Suportar crescimento de carga e usuários e inovação

---

## 🧩 Escopo Funcional

### Funcionalidades Principais

- ✅ Processamento de **Dados operacionais**
- ✅ Integração com **APIs do Wsys**
- ✅ Logs e auditoria

---

## ⚙️ Configuração do Ambiente

### Pré-requisitos

- **Python >=3.13**
- Git
- Dependências do projeto instaladas

### Variáveis de Ambiente

```env
# Extração
LOGIN_WSYS="seu_usuario"
SENHA_WSYS="sua_senha"
PASTA_DESTINO_DOWNLOAD=caminho_pasta_downloads
PASTA_ROOT=caminho_seu_usuario

# Precificação
PASTA_ENTRADA_PRECI=sua_pasta_preci_base
PASTA_SAIDA_PRECI=caminho_base_precificacao\Base Precificacao
ARQUIVO_CONFERENCIA_PRECI=arquivo_precificacao_conferencia\RelPrecificacao22.xlsx

# Relatórios Gerais
PASTA_RELATORIOS_GERAL=pasta_relatorios_wsys

# Relatórios CSV
PASTA_RELATORIOS_GERAL_CSV=pasta_geral_csv
```

> ⚠️ **Nunca versionar arquivos `.env` com dados sensíveis. Utilize o .env.example para criar o seu .env local e rodar o projeto**

> **Para configuração das suas variáveis de ambiente corretamente não insira áspas `" "` para referenciar os Paths, caso contrário o programa não funcionará!**

---

## ▶️ Como Executar

### Configuração do ambiente

```bash
# Instalação das dependências

pip install -r requirements.txt

```

---

### Ambiente Local

```bash
# Executar
python .\automacao-relatorios\extracao\wsys\main.py

# Compila os arquivos (presentes na regra de negócio) e move aos diretórios finais
python .\automacao-relatorios\atualizacao\renomear.py

# Processa o relatório de precificação
python .\automacao-relatorios\atualizacao\precificacao.py

```
> **⚠️ Para o processamento correto do Rel Precificação é necessário o arquivo "automacao-relatorios\atualizacao\precificacao_base\RelPrecificacaoBase.xlsx" para seguir com o processamento. Solicite um dos colaboradores resposáveis para prosseguir com o processamento corretamente**

---

## 👥 Governança e Papéis

- **Product Owner:** Igor Alves, Durval Alves
- **Desenvolvedores:** Igor Alves, Durval Alves

---

## 📄 Licença

Este projeto é de uso **corporativo interno**. Todos os direitos reservados.

---

> _Documento vivo. Atualize este README sempre que houver mudanças relevantes no projeto._

## 🤝 Colaboradores

<table>
  <tr>
    <td align="center">
      <a href="https://linkedin.com/in/igorryan" title="link do linkedin de Igor Alves">
        <img src="https://media.licdn.com/dms/image/v2/D4D03AQGopZX3ceB7cg/profile-displayphoto-scale_200_200/B4DZkU851wHYAY-/0/1756993135190?e=1768435200&v=beta&t=twvn58Ye5ksQ7e7VPO6Aa7gQm4aSN_lCYkI0ZsLmCd0" width="100px;" alt="Foto do Igor Alves"/><br>
        <sub>
          <b>Igor Alves</b>
        </sub>
      </a>
    </td>
    <td align="center">
      <a href="https://linkedin.com/in/durvalalves/" title="link do linkedin de Durval Alves">
        <img src="https://media.licdn.com/dms/image/v2/D4D03AQG3JXrOqRWu0A/profile-displayphoto-shrink_400_400/B4DZVnbGk8GkAg-/0/1741196914482?e=1769644800&v=beta&t=aqWvF8-M7WBmDpFhLXE0OcvDfOHqeiFf6ygoADBExF8" width="100px;" alt="Foto do Durval Alves"/><br>
        <sub>
          <b>Durval Alves</b>
        </sub>
      </a>
    </td>
  </tr>
</table>  