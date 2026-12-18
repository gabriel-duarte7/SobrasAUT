# Monitor Visual de Sobras — Sobras & Faltas (Padrão 1707)

Aplicação desktop e web local em Python para consultar, controlar e dar baixa em planilhas de **sobras de estoque** (Excel Online / SharePoint ou `.xlsx` local) divididas por região, com conversão automática de unidades (**Catálogo 1707**), guia de edição com verificação em segundo plano, fila de impressão e histórico universal.

![Windows](https://img.shields.io/badge/Plataforma-Windows-0078D6?logo=windows&logoColor=white)
![Python](https://img.shields.io/badge/Python-3.x-3776AB?logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/Planilhas-openpyxl-217346?logo=microsoftexcel&logoColor=white)
![WebView2](https://img.shields.io/badge/UI-pywebview%20%2F%20HTML%2BCSS-14B8A6)

---

## Principais Recursos

- **Conexão com SharePoint / Excel Online (e `.xlsx` local):** baixa a planilha automaticamente usando variações de link de download (`download=1` / `action=download`), valida a assinatura `.xlsx` e mantém cache local em `cache_planilha.xlsx`.
- **Alternância rápida entre regiões (abas):** `REGIONAL`, `LONDRINA`, `MARINGÁ`, `CASCAVEL` e `PATO BRANCO`, com detecção automática de cabeçalho (primeiras 10 linhas), colunas e células mescladas.
- **Consulta Rápida e Baixa Individual:** ordena lotes por FIFO (data de entrada → validade → linha), sinaliza sobras expiradas (`> 30 dias`), itens vencidos e avarias, e calcula a baixa com a unidade escolhida ou automática.
- **Baixa em Lote (simulação virtual FIFO):** cole colunas de **Códigos** e **Quantidades** (1 por linha), escolha a unidade padrão (`AUTO` ou fixa) e gere a coluna de retorno pronta para copiar (`validade`, `AVARIA`, `OK`, `CONFERIR` ou em branco para `IMPRIMIR`).
- **Catálogo 1707 com conversão em grafo (BFS):** converte unidades encadeadas (ex.: `CX ↔ UN ↔ KG ↔ G`, `LT ↔ ML` e equivalências personalizadas como `1 FD = 12 UN`). Se faltar fator durante uma baixa, exibe um card inline com botão **Inverter**, salva e reprocessa automaticamente.
- **Atualizar no Excel Online (visão global):** registra cada edição (`EDITAR`) ou exclusão (`EXCLUIR`) com célula exata (ex.: `E14`), valores antes/depois e botão **Copiar**. Uma thread em segundo plano rebaixa a planilha a cada **6 segundos** enquanto houver pendências abertas e marca como concluído automaticamente ao detectar a mudança no Excel.
- **Lista de Códigos para Imprimir (visão global):** acumula códigos sem saldo válido, vencidos ou expirados (sem duplicar por código + região) em ordem cronológica para cópia rápida ou limpeza individual.
- **Histórico Universal persistente:** painel lateral com as últimas 250 ocorrências de todas as regiões (`EDITAR`, `EXCLUIR`, `EXCLUIR_E_EDITAR`, `IMPRIMIR`, `CONFERIR`, `CATALOGO`), com cópia da coluna de resultados.
- **Interface responsiva com Temas Claro e Escuro:** barra lateral retrátil, alerta expansível de linhas com erro de leitura dentro de 1 mês, atualização de estado a cada 5 segundos e log de erros JS no terminal.
- **Auto-atualização via GitHub (modo `.exe`):** verifica `version.json` no repositório remoto e suporta download, substituição e reinício automático do executável.

---

## Regras de Leitura e Parser de Quantidades

- **Normalização de unidades:** reconhece aliases e plurais para `UN`, `CX`, `KG`, `G`, `PT`, `PC`, `FD`, `BD`, `GF`, `GL`, `LT`, `ML`, `SC`, `FR`, `TB`, `RL`, `DP`, `CT`, `LA`, `DZ`, `BL`, `CJ`, `KIT` e `PAR`.
- **Unidades compostas e anotações:** lê entradas como `2 CX + 5 UN`, ignora textos entre parênteses e identifica automaticamente marcações de `AVARIA` e `VENCIDO` / `VENC.`.
- **Números sem unidade explícita:** valores com vírgula decimal (ex.: `1,5`) são assumidos como `KG`; inteiros herdam a unidade cadastrada da linha ou a unidade padrão selecionada no lote.
- **Equivalência unitária:** trata `UN`, `PC`, `PT`, `FR`, `TB`, `GF`, `LA`, `RL`, `DP`, `CT`, `BL`, `PAR`, `GL` e `PO` como equivalentes (`1:1`).
- **Formatação inteligente de sobra:** quando sobra fração de `CX`, converte automaticamente para `UN` (se resultar em número inteiro) ou para `KG` quando houver fator no catálogo.
- **Validade e expiração:** registros com mais de 30 dias da data de entrada ou com validade anterior à data atual são ignorados para baixa e tratados como `IMPRIMIR` (sem exigir conferência manual de texto).

---

## Telas e Fluxo de Trabalho

| Aba / Área | Escopo | Função |
| :--- | :--- | :--- |
| **Consulta Rápida** | Região ativa | Pesquisa código individual, exibe saldo válido em FIFO e permite abater quantidade direto |
| **Baixa em Lote** | Região ativa | Processa listas coladas de códigos e quantidades em lote e copia a coluna de valores retornados |
| **Atualizar no Excel** | Global | Guia de células a editar ou linhas a excluir, com detecção automática de baixa no Excel Online |
| **Lista de Códigos** | Global | Fila de códigos marcados como `IMPRIMIR` (mais antigo → mais novo) |
| **Catálogo 1707** | Global | Cadastro, filtro, exclusão e edição inline (`Enter` salva / `Esc` cancela) de fatores de conversão |
| **Histórico Universal** | Global | Registro lateral contínuo de todas as operações e resultados (até 250 entradas) |

---

## Estrutura do Projeto

```text
MonitorSobras/
├── app_desktop.py             # Launcher desktop (pywebview) + verificação de atualização via GitHub
├── servidor_sobras.py         # Backend HTTP, parser openpyxl, grafo de conversão e regras de negócio
├── index.html                 # Interface web completa (abas, tabelas, edição inline e histórico)
├── styles.css                 # Estilos e temas Claro / Escuro
├── version.json               # Versão atual, notas e URL de download para auto-update
├── instalar_dependencias.bat  # Instalador automático (Python 3, openpyxl, pywebview e WebView2)
├── Launcher.cs                # Launcher nativo em C# (opcional, abre sem console)
├── compilar_launcher.bat      # Script para compilar o launcher via csc.exe (opcional)
├── config_sobras.json         # Criado automaticamente (URL do SharePoint e última região)
├── catalogo_1707.json         # Criado automaticamente (fatores de conversão por código)
├── pendencias_sobras.json     # Criado automaticamente (fila de alterações pendentes por aba)
├── codigos_acumulados.json    # Criado automaticamente (lista de códigos para imprimir)
├── historico_universal.json   # Criado automaticamente (histórico das últimas 250 ações)
├── cache_planilha.xlsx        # Criado automaticamente (cópia local da planilha baixada)
└── meta_cache.json            # Criado automaticamente (data/hora do último download do cache)
```

---

## Pré-requisitos

- **Windows 10 ou 11** (recomendado para o modo desktop com WebView2, launcher nativo e instalador `.bat`).
- **Python 3.8+** (caso não esteja instalado, o `instalar_dependencias.bat` tenta instalar o Python 3.12 automaticamente via `winget`).
- **Microsoft Edge WebView2 Runtime** (necessário para abrir a janela desktop via `pywebview`; também verificado e instalado pelo `instalar_dependencias.bat`).
- **Pacotes Python:**
  - `openpyxl` (obrigatório)
  - `pywebview` (obrigatório apenas para abrir no modo janela desktop via `app_desktop.py`; no Windows já traz o `pythonnet`)

---

## Como Executar

### 1. Instalar as dependências

#### Opção A — Automática (recomendado no Windows)

Dê dois cliques em **`instalar_dependencias.bat`** na pasta do projeto. O script é autossuficiente (não precisa de `requirements.txt`) e executa 4 etapas:

1. **Localiza ou instala o Python 3 (3.8+):** verifica o launcher `py -3`, o `PATH` (ignorando o atalho falso `\WindowsApps\` da Microsoft Store) e as pastas padrão (`Python38` a `Python314`). Se não encontrar, tenta instalar o **Python 3.12** via `winget` (`--scope user`, sem exigir administrador) ou exibe o link oficial lembrando de marcar **"Add python.exe to PATH"**.
2. **Atualiza o `pip` e instala `openpyxl` e `pywebview`:** caso falhe por permissão em máquinas restritas, tenta novamente com `--user`.
3. **Verifica o Microsoft Edge WebView2 Runtime:** consulta o Registro do Windows e, se não estiver instalado, tenta instalar `Microsoft.EdgeWebView2Runtime` silenciosamente via `winget` (exibindo o link manual caso falhe).
4. **Valida a instalação:** testa a importação real de `openpyxl`, `pywebview` e a presença do módulo `clr` (`pythonnet`), mostrando as versões e pausando a janela ao final para conferência.

> **Notas:** o instalador não inclui o `pyinstaller` (só necessário se você for gerar um `.exe` autocontido). Se o computador bloquear `winget` ou o WebView2, o `servidor_sobras.py` continua funcionando normalmente no navegador.

#### Opção B — Manual

```bash
pip install openpyxl pywebview
```

### 2. Executar o aplicativo

- **Modo Desktop (janela própria com `pywebview` e checagem de versão):**

```bash
python app_desktop.py
```

*(Ou `pythonw app_desktop.py` para abrir sem janela de terminal. Se a porta `8765` estiver ocupada, o app escolhe automaticamente outra porta livre.)*

- **Modo Navegador (servidor HTTP local em `http://127.0.0.1:8765`):**

```bash
python servidor_sobras.py
```

---

## Launcher Nativo em C# (Opcional)

Para abrir o aplicativo por um `.exe` leve (< 100 KB) sem janela de terminal e sem embutir o runtime do Python, usando `Launcher.cs` e `compilar_launcher.bat`:

1. Configure as variáveis no topo de `compilar_launcher.bat`:

```bat
set "NOME_EXE=MonitorSobras"
set "SCRIPT_PY=app_desktop.py"
set "ICONE_ICO="
```

2. Execute `compilar_launcher.bat` para gerar `MonitorSobras.exe` via `csc.exe` (.NET Framework 4).

> **Dica:** para manter a pasta principal limpa, mova os arquivos `.py`, `.html`, `.css` e `.json`/`.xlsx` para uma subpasta `app\` e use `SCRIPT_PY=app\app_desktop.py`. Caso prefira um `.exe` único autocontido (ex.: via PyInstaller), o código já suporta `sys._MEIPASS` para embutir `index.html` e `styles.css` mantendo os arquivos de dados na pasta do executável.

---

## Auto-Atualização via GitHub

No modo executável compilado (`.exe`), o `app_desktop.py` consulta o `version.json` configurado em `GITHUB_VERSION_URL` e baixa pacotes `.exe` ou `.zip` para aplicar via script temporário (`_aplicar_update.bat`).

Exemplo de `version.json`:

```json
{
  "versao": "1.0.1",
  "notas": "Correções e melhorias.",
  "url_download": "[https://github.com/SEU_USUARIO/SEU_REPO/releases/download/v1.0.1/MonitorSobras.exe](https://github.com/SEU_USUARIO/SEU_REPO/releases/download/v1.0.1/MonitorSobras.exe)"
}
```

> **Atenção:** substitua `SEU_USUARIO/monitor-sobras` em `GITHUB_VERSION_URL` dentro de `app_desktop.py` pelo endereço real do seu repositório antes de publicar a build.

---

## Endpoints da API Local

| Método | Rota | Descrição |
| :--- | :--- | :--- |
| `GET` | `/`, `/index.html`, `/styles.css` | Arquivos da interface (sem cache) |
| `GET` | `/api/config` | Configuração salva, regiões padrão, catálogo, fila, histórico e pendências |
| `GET` | `/api/estado_rapido?local=...` | Polling leve de pendências, lista de impressão e histórico |
| `GET` | `/api/versao` | Consulta versão remota no GitHub *(modo desktop)* |
| `POST` | `/api/conectar` | Valida link do SharePoint / arquivo local, baixa cache e salva em `config_sobras.json` |
| `POST` | `/api/listar` | Carrega e analisa linhas da aba regional (com opção `forcar`) |
| `POST` | `/api/consultar` | Consulta saldo FIFO de um código (registra `IMPRIMIR` se ausente) |
| `POST` | `/api/baixar` | Abate quantidade individual e registra pendência de edição/exclusão |
| `POST` | `/api/baixar_lote` | Calcula baixas virtuais FIFO em lote e retorna lista de conversões faltantes |
| `POST` | `/api/pendencias/toggle` | Marca/desmarca pendência manualmente |
| `POST` | `/api/pendencias/limpar` | Limpa todas as pendências |
| `POST` | `/api/codigos_acumulados/remover` | Remove itens específicos da lista de impressão |
| `POST` | `/api/codigos_acumulados/limpar` | Esvazia a lista de impressão |
| `POST` | `/api/historico/limpar` | Limpa o histórico universal |
| `POST` | `/api/catalogo/salvar` | Cria ou atualiza fator de conversão no Catálogo 1707 |
| `POST` | `/api/catalogo/remover` | Remove produto do Catálogo 1707 |
| `POST` | `/api/log_erro` | Exibe erros de JavaScript/Promise no console do servidor |
| `POST` | `/api/atualizar_app` | Baixa e aplica atualização do `.exe` *(modo desktop)* |

---

## Notas Técnicas e Pontos de Atenção

- **Link do SharePoint:** o arquivo precisa estar acessível para download direto sem login interativo; se retornar HTML em vez de `.xlsx`, a conexão acusa erro de formato.
- **Auto-atualização no modo script/launcher:** a função `baixar_e_aplicar_atualizacao` exige execução via `.exe` congelado (`sys.frozen`); rodando direto por Python ou launcher C#, a checagem de versão funciona, mas a substituição automática é bloqueada.
- **Código menor para limpeza futura:** em `servidor_sobras.py`, `LOCAIS_PADRAO` está declarado em duplicidade e `limpar_sigla_unidade` possui um `return norm` inalcançável após `return sem_s`.
- **Configuração legada:** o arquivo `sobras_online_config.json`, se presente na pasta, não é lido pela versão atual — as configurações ativas ficam em `config_sobras.json`.
