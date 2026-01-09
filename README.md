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
.env
```

> ⚠️ **Nunca versionar arquivos `.env` com dados sensíveis. Utilize o .env.example para criar o seu .env local**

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


python main.py

# Compila os arquivos (presentes na regra de negócio) e move aos diretórios finais
python .\automacao-relatorios\renomear.py

# Processa o relatório de precificação
python .\automacao-relatorios\precificacao.py

```
> **⚠️ Para o processamento correto do Rel Precificação é necessário o arquivo "automacao-relatorios\precificacao_base\RelPrecificacaoBase.xlsx" para seguir com o processamento. Solicite um dos colaboradores resposáveis para prosseguir com o processamento corretamente**

---

## 👥 Governança e Papéis

- **Product Owner:** Igor Alves, Durval Alves
- **Desenvolvedores:** Igor Alves, Durval Alves

---

## 📄 Licença

Este projeto é de uso **corporativo interno**. Todos os direitos reservados.

---

> _Documento vivo. Atualize este README sempre que houver mudanças relevantes no projeto._

