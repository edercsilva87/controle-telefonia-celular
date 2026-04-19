# 📱 Controle de Telefonia Celular

Aplicação web local desenvolvida em Python para gerenciar a base de telefonia corporativa — importação, edição, histórico e exportação de planilhas Excel, tudo pelo navegador, sem instalar nada além do Python.

---

## ✨ Funcionalidades

- **Importar planilha Excel** com detecção automática de duplicatas por número de telefone
- **Editor online** com busca em tempo real por telefone, nome, e-mail, centro de custo ou gerente
- **Filtros rápidos** — Ativos, Disponíveis, Duplicados e Histórico
- **Alteração em massa** de Centro de Custo e Gerente Responsável
- **Desligar colaborador** — marca o número como Disponível e registra a data de saída
- **Reativar número** — reaproveita um número disponível preservando o histórico anterior
- **Desfazer** a última alteração ou exclusão
- **Resumo por DDD** com gráfico de barras
- **Download da planilha atualizada** em `.xlsx`
- Persistência automática na base local a cada edição

---

## 🛠 Tecnologias usadas

- **Python 3.12** — servidor HTTP local (`http.server`)
- **pandas** — leitura, manipulação e exportação de planilhas Excel
- **HTML + CSS + JavaScript** — interface web embutida no servidor, sem frameworks externos
- **openpyxl** — geração de arquivos `.xlsx`

---

## ▶️ Como usar

### Pré-requisitos

- Python 3.12 instalado
- Dependências:

```bash
pip install pandas openpyxl
```

### Executar

**Windows** — clique duas vezes em:
```
abrir_atualizador.bat
```

**Ou pelo terminal:**
```bash
py -3.12 app_atualizacao_excel.py
```

A aplicação abre automaticamente no navegador em `http://127.0.0.1:8765`.

---

## 📂 Estrutura esperada da planilha

A planilha Excel de importação deve conter as colunas abaixo (os nomes são reconhecidos automaticamente, mesmo com pequenas variações):

| Coluna | Obrigatória |
|---|---|
| Numero Telefone | ✅ |
| Colaboradores SM | ✅ |
| Centro de Custo | ✅ |
| EMAIL | ✅ |
| GERENTE RESPONSAVEL | ✅ |
| DOCUMENTO | — |
| CONTA | — |
| Status | — |
| Data Inicio | — |
| Data Fim | — |

> ⚠️ **Nunca suba arquivos `.xlsx` com dados reais para o repositório.** O `.gitignore` já está configurado para bloqueá-los.

---

## 📁 Arquivos do projeto

| Arquivo | Descrição |
|---|---|
| `app_atualizacao_excel.py` | Servidor local + interface web completa |
| `abrir_atualizador.bat` | Atalho para abrir no Windows |
| `.gitignore` | Bloqueia planilhas e dados sensíveis |

---

## 👤 Autor

**Eder Cordeiro da Silva**  
Analista de Infraestrutura de TI — SP, Brasil  
[github.com/edercsilva87](https://github.com/edercsilva87)
