# 📊 Analisador Geral de Dados com Gemini

![Python](https://img.shields.io/badge/python-3.9%2B-blue?logo=python&logoColor=white)
![Gemini API](https://img.shields.io/badge/Google-Gemini%20API-4285F4?logo=google&logoColor=white)
![Licença](https://img.shields.io/badge/licen%C3%A7a-MIT-green)

Aponte para **um arquivo** ou **uma pasta inteira** e receba um **relatório em PDF** com a análise completa dos dados: qualidade, estatísticas, outliers, padrões, insights e recomendações. Funciona com planilhas, JSON, XML, HTML, PDF, Word, texto, logs e até imagens.

> As estatísticas são calculadas **localmente sobre 100% das linhas** (pandas). O Gemini recebe esse perfil completo mais amostras dos dados e interpreta o resultado. Assim, arquivos grandes não estouram o limite de contexto da API.

---

## ✨ Funcionalidades

- 📁 **Arquivo individual, vários arquivos ou pastas** (busca recursiva em subpastas)
- 🔄 **Conversão automática para planilha**: formatos que não são planilha viram `.xlsx`. Quem já é planilha **não é convertido**, só analisado
- 🧮 **Perfil estatístico de cada coluna**: nulos, únicos, mín/máx/média/mediana, quartis, outliers (IQR), correlações fortes, datas e números guardados como texto, espaços extras, variações de maiúsculas
- 🤖 **Análise do Gemini** em português: visão geral, qualidade dos dados, análise por coluna, anomalias, correlações, insights, recomendações e próximas análises
- 🧭 **Análise consolidada** quando há vários arquivos: chaves em comum, duplicidades, contradições e plano de ação
- 🖼️ **Multimodal**: imagens e PDFs escaneados são enviados direto ao Gemini
- 📄 **Relatório em PDF** que abre sozinho ao terminar
- 🔁 **Resiliência**: tenta de novo em caso de erro/limite da API e troca de modelo automaticamente se o escolhido não existir

## 📂 Formatos suportados

| Formato | Extensões | O que acontece |
|---|---|---|
| Planilhas | `.xlsx` `.xlsm` `.xls` `.ods` `.csv` `.tsv` | Lidas direto, **sem conversão** (todas as abas) |
| Dados estruturados | `.json` `.jsonl` `.ndjson` `.xml` `.parquet` | Convertidos para `.xlsx` |
| Web | `.html` `.htm` | Tabelas extraídas e convertidas para `.xlsx` |
| Documentos | `.pdf` `.docx` | Texto e tabelas extraídos; convertidos para `.xlsx` |
| Texto | `.txt` `.log` `.md` `.yaml` `.sql` … | Delimitado (`;` `\|` tab `,`) vira tabela; texto livre é analisado como texto |
| Imagens | `.png` `.jpg` `.jpeg` `.webp` | Enviadas direto ao Gemini |
| PDF escaneado | `.pdf` sem texto | Enviado direto ao Gemini |

## 🚀 Instalação

Requer **Python 3.9+**.

```bash
git clone https://github.com/SEU_USUARIO/analisador-gemini.git
cd analisador-gemini

# (opcional, recomendado) ambiente virtual
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate

pip install -r requirements.txt
```

> **Linux:** para as janelas de seleção de arquivos, instale o Tkinter: `sudo apt install python3-tk`

## 🔑 Configurando a chave da API

1. Gere uma chave gratuita em [Google AI Studio](https://aistudio.google.com/apikey).
2. Escolha **uma** das opções:

**Opção A: arquivo `.env`** (recomendada)

```bash
cp .env.example .env
# edite o .env e coloque: GEMINI_API_KEY=sua_chave
```

**Opção B: variável de ambiente**

```bash
export GEMINI_API_KEY="sua_chave"      # Linux/Mac
set GEMINI_API_KEY=sua_chave           # Windows (cmd)
$env:GEMINI_API_KEY="sua_chave"        # Windows (PowerShell)
```

**Opção C: direto no comando**

```bash
python analisador_gemini.py dados.xlsx --api-key sua_chave
```

> ⚠️ **Nunca coloque a chave dentro do código nem suba o `.env` para o Git.** O `.gitignore` do projeto já bloqueia o `.env`.

## 🧑‍💻 Uso

```bash
# Modo interativo: abre janelas para escolher o que analisar e onde salvar
python analisador_gemini.py

# Um arquivo
python analisador_gemini.py vendas.xlsx

# Uma pasta inteira (inclui subpastas), salvando em "relatorios"
python analisador_gemini.py ./meus_dados -o relatorios

# Mistura de arquivos e pastas, com outro modelo
python analisador_gemini.py a.csv b.pdf ./pasta --modelo gemini-3.8-flash
```

### Opções

| Opção | Descrição |
|---|---|
| `caminhos` | Arquivo(s) e/ou pasta(s) a analisar. Sem isso, abre uma janela de seleção |
| `-o`, `--saida` | Pasta onde salvar os resultados. Sem isso, abre uma janela para escolher (se cancelar, usa a pasta `relatorios/` ao lado do script) |
| `--modelo` | Modelo do Gemini (padrão: `gemini-3.8-flash`, ou a variável `GEMINI_MODEL`) |
| `--api-key` | Chave da API (padrão: variável `GEMINI_API_KEY` ou `GOOGLE_API_KEY`) |

## 📦 O que é gerado

Tudo vai para a pasta de saída escolhida:

```
relatorios/
├── relatorio_2026-12-13_1756.pdf      # relatório completo (abre automaticamente)
├── perfil_dados_2026-12-13_1756.xlsx  # estatísticas de cada coluna de cada tabela
└── convertidos/                       # arquivos que foram convertidos para .xlsx
    ├── pedidos.xlsx
    └── ...
```

O nome inclui data e hora, então um relatório novo nunca apaga o anterior. Se a geração do PDF falhar, o relatório é mantido em `.md`.

## 🧪 Testando com dados fictícios

Há um gerador de dados de exemplo (com problemas plantados de propósito: nulos, duplicatas, outliers, datas como texto, categorias inconsistentes):

```bash
python exemplos/gerar_dados_teste.py

# um arquivo
python analisador_gemini.py exemplos/dados_teste/arquivo_unico/vendas_2025.xlsx -o relatorios

# uma pasta com 9 arquivos em formatos diferentes (csv, xlsx, json, xml, html, docx, txt, log)
python analisador_gemini.py exemplos/dados_teste/pasta_varios_arquivos -o relatorios
```

## ⚙️ Como funciona

```
arquivo(s)/pasta
      │
      ▼
 leitura e normalização  ──►  converte para .xlsx (só se não for planilha)
      │
      ▼
 perfil estatístico local (100% das linhas, via pandas)
      │
      ▼
 Gemini: perfil + amostra (início, fim, aleatória)  ──►  análise por tabela/texto
      │
      ▼
 análise consolidada entre arquivos  ──►  relatório em PDF
```

Textos muito longos são divididos em partes, analisados separadamente e unificados no final.

## ⚠️ Limitações e boas práticas

- **Privacidade:** o conteúdo (perfil e amostras) é enviado à API do Google. Não use com dados sensíveis sem verificar os termos da sua conta e as regras da sua organização (LGPD, por exemplo).
- **Amostragem:** o Gemini vê o perfil completo, mas apenas uma amostra das linhas. Para investigar linhas específicas, faça análises direcionadas.
- **Outliers por IQR:** o cálculo trata a coluna inteira. Em colunas com grupos muito diferentes (por exemplo, preços de produtos distintos), muitos valores normais aparecem como outliers.
- **Custo e cotas:** cada tabela ou texto gera pelo menos uma chamada. Muitos arquivos podem atingir o limite do plano gratuito, e o script espera e tenta de novo sozinho.
- **PDF:** o relatório não exibe emojis, apenas texto, tabelas e listas.
- **Modelos:** os nomes mudam com o tempo. Se der erro 404, use `--modelo` com um nome da [lista oficial](https://ai.google.dev/gemini-api/docs/models).

## 🛠️ Solução de problemas

| Erro | Solução |
|---|---|
| `Chave da API não encontrada` | Configure o `.env`, a variável de ambiente ou use `--api-key` |
| `404 NOT_FOUND` no modelo | Use `--modelo` com um modelo disponível na sua conta |
| `429` / limite de cota | Aguarde (o script tenta de novo) ou use um plano com mais cota |
| `ModuleNotFoundError` | Rode `pip install -r requirements.txt` |
| Janela de seleção não abre | Instale o Tkinter (`python3-tk`) ou passe os caminhos pelo terminal |

## 🗺️ Ideias futuras

- [ ] Gráficos automáticos no PDF
- [ ] Interface web (Streamlit)
- [ ] Modo de perguntas interativas sobre os dados analisados
- [ ] Exportar o relatório também em Word e HTML
- [ ] Cache de análises para não repetir chamadas

## 🤝 Contribuindo

Contribuições são bem-vindas! Abra uma *issue* para discutir mudanças maiores ou envie um *pull request* diretamente.

1. Faça um *fork* do projeto
2. Crie uma branch: `git checkout -b minha-melhoria`
3. Faça o commit: `git commit -m "Adiciona minha melhoria"`
4. Envie: `git push origin minha-melhoria`
5. Abra um *pull request*

## 📄 Licença

Distribuído sob a licença MIT. Veja o arquivo [`LICENSE`](LICENSE).
