# Sistema de Auditoria e Monitoramento de Planilhas Excel

Motor de auditoria estrutural e de conteúdo para arquivos Excel (`.xlsx` / `.xlsm`), projetado para detectar alterações em tempo quase real, rastrear mudanças de fórmulas e valores com precisão semântica, manter histórico em planilha de log e gerar resumos JSON para automações (como Microsoft Power Automate).

---

## Sumário

- [Visão Geral](#visão-geral)
- [Arquitetura e Fluxo de Funcionamento](#arquitetura-e-fluxo-de-funcionamento)
- [Estrutura do Projeto](#estrutura-do-projeto)
- [Detalhamento Técnico dos Módulos](#detalhamento-técnico-dos-módulos)
  - [1. `service_monitor.py` — Serviço de Monitoramento Contínuo](#1-service_monitorpy--serviço-de-monitoramento-contínuo)
  - [2. `audit_engine.py` — Motor de Auditoria](#2-audit_enginepy--motor-de-auditoria)
  - [3. `backup_service.py` — Gerenciamento de Baseline (Backup)](#3-backup_servicepy--gerenciamento-de-baseline-backup)
  - [4. `logger_service.py` — Registro de Erros](#4-logger_servicepy--registro-de-erros)
- [Tipos de Eventos Auditados](#tipos-de-eventos-auditados)
- [Integração com VBA (`_AuditMeta` e Snapshot)](#integração-com-vba-_auditmeta-e-snapshot)
- [Integração com Power Automate e Alerta por E-mail](#integração-com-power-automate-e-alerta-por-e-mail)
- [Configuração (`config.json`)](#configuração-configjson)
- [Instalação e Execução](#instalação-e-execução)
- [Segurança e Privacidade](#segurança-e-privacidade)

---

## Visão Geral

Planilhas corporativas críticas (especialmente `.xlsm` compartilhadas em rede) frequentemente sofrem edições concorrentes ou alterações acidentais em fórmulas e colunas. Uma comparação ingênua por coordenada física (`A1`, `B2`, etc.) falha quando uma coluna é inserida ou removida, gerando centenas de falsos positivos.

Este projeto resolve esse problema com:
1. **Monitoramento não intrusivo** baseado em assinatura de arquivo (`mtime_ns` + tamanho) e verificação de estabilidade antes da leitura.
2. **Leitura segura por cópia temporária**, evitando conflitos de bloqueio com o Excel ou corrupção caso o snapshot mude durante a leitura.
3. **Comparação estrutural e semântica orientada a cabeçalhos** em modo esparso (`ws._cells`), evitando varrer milhões de células vazias.
4. **Detecção inteligente de colunas copiadas e derivadas**, inclusive com tradução relativa de fórmulas (`openpyxl.formula.translate.Translator`).
5. **Saída dupla**: log cumulativo em Excel (`AuditLog`) e resumo estruturado em JSON (`last_audit_summary.json`) pronto para gatilhos do Power Automate.

---

## Arquitetura e Fluxo de Funcionamento

```mermaid
flowchart TD
    A[service_monitor.py: Polling por mtime_ns + size] --> B{Mudança detectada?}
    B -- Não --> A
    B -- Sim --> C[wait_until_file_is_stable: 3 checagens consecutivas]
    C -- Instável --> A
    C -- Estável --> D[run_audit: Copia snapshot para diretório temporário]
    D --> E{Assinatura igual antes e depois da cópia?}
    E -- Não --> F[Aborta com RuntimeError e registra erro]
    E -- Sim --> G{Backup baseline existe?}
    G -- Não --> H[Cria backup inicial via backup_service.py]
    G -- Sim --> I[compare_workbooks: Compara cópia atual vs backup]
    I --> J{Alterações > 0?}
    J -- Não --> A
    J -- Sim --> K[save_log: Acrescenta eventos em AuditLog]
    K --> L[save_notification_summary: Atualiza JSON + fsync/utime]
    L --> M[update_backup: Atualiza baseline com versão atual]
    M --> A
```

---

## Estrutura do Projeto

```text
.
├── service_monitor.py        # Daemon de polling, estabilização de arquivo e orquestração
├── audit_engine.py           # Fachada pública e orquestração (run_audit, load_config)
├── backup_service.py         # Atualização atômica da versão de referência (baseline/backup)
├── logger_service.py         # Registro de erros em arquivo texto com fallback local
├── audit/                    # Pacote modular do motor de auditoria
│   ├── __init__.py           # Exportações públicas do pacote
│   ├── config.py             # Carregamento e modelo tipado AuditConfig
│   ├── normalizer.py         # Normalização de valores/fórmulas e classificação de eventos
│   ├── workbook_reader.py    # Leitura esparsa, cabeçalhos e metadados (_AuditMeta)
│   ├── similarity.py         # Detecção de colunas copiadas/derivadas e tradução de fórmulas
│   ├── comparator.py         # Comparação estrutural e de conteúdo (abas, colunas, células)
│   └── reporters.py          # Persistência em Excel (AuditLog) e resumo JSON
├── tests/
│   └── test_audit_engine.py  # Testes unitários automatizados (unittest)
├── vba/
│   ├── AuditSnapshotModule.bas # Módulo VBA para _AuditMeta e geração de snapshot
│   └── ThisWorkbook.cls        # Eventos Workbook_Open / BeforeSave / AfterSave
├── config/
│   └── config.example.json   # Modelo de configuração (copiar para config/config.json)
└── .gitignore                # Protege configs locais, planilhas, logs e artefatos sensíveis
```

> **Nota:** Diretórios operacionais como `logs/`, `backup/`, `monitored/`, `snapshots/`, `notifications/` e `system_errors/` são criados/populados em tempo de execução e ignorados pelo Git.

---

## Detalhamento Técnico dos Módulos

### 1. `service_monitor.py` — Serviço de Monitoramento Contínuo
Responsável por vigiar a lista `monitored_files` configurada no `config.json`:
- **Assinatura de arquivo (`get_file_signature`)**: combina `st_mtime_ns` (timestamp em nanossegundos) e `st_size` para detectar modificações reais sem abrir a planilha a cada ciclo.
- **Estabilização (`wait_until_file_is_stable`)**: após detectar mudança, aguarda `3` leituras consecutivas com intervalo de `2s` mantendo a mesma assinatura, garantindo que o salvamento em disco/rede terminou antes da auditoria.
- **Controle de concorrência e cooldown**: utiliza a flag `is_running` para impedir execuções simultâneas e aplica `monitor_cooldown_seconds` após cada ciclo de auditoria.

### 2. `audit_engine.py` e pacote `audit/` — Motor de Auditoria
O motor foi modularizado no pacote `audit/` mantendo `audit_engine.py` como fachada pública (`run_audit`, `load_config`, `compare_workbooks`):

- **`audit/config.py`**: carrega o JSON e expõe o dataclass imutável `AuditConfig` com valores padrão seguros e tipagem explícita.
- **`audit/normalizer.py`**: normaliza valores/fórmulas e classifica eventos (`CELL_FILLED`, `FORMULA_CHANGED`, `FORMULA_REPLACED_WITH_VALUE`, etc.).
- **`audit/workbook_reader.py`**: leitura em modo esparso (`ws._cells`), mapeamento de cabeçalhos com resolução de duplicatas (`__COPY_<COL>`) e extração de autoria da aba `_AuditMeta` (com fallback para `getpass.getuser()` e `socket.gethostname()`).
- **`audit/similarity.py`**: compara colunas novas contra o backup utilizando `openpyxl.formula.translate.Translator` para reconhecer fórmulas transladadas (ex.: `=A2+B2` → `=C2+D2`), classificando colunas como `COLUMN_COPIED`, `COLUMN_DERIVED` ou `COLUMN_ADDED` e registrando apenas exceções em colunas copiadas.
- **`audit/comparator.py`**: orquestra a comparação entre versões (abas adicionadas/removidas, colunas adicionadas/removidas/comuns, células fora dos cabeçalhos e fallback célula a célula).
- **`audit/reporters.py`**: grava eventos na aba `AuditLog` (forçando `data_type = "s"` para impedir avaliação acidental de fórmulas no log) e atualiza `last_audit_summary.json` com `flush()`, `os.fsync()` e `os.utime()`.
- **`audit_engine.py` (`run_audit`)**: copia o snapshot para um `TemporaryDirectory` validando a assinatura (`mtime_ns`, `size`) antes e depois da cópia para evitar leitura inconsistente.

### 3. `backup_service.py` — Gerenciamento de Baseline (Backup)
- Mantém a cópia de referência (`backup_file`) utilizada na próxima comparação.
- Na primeira execução (quando `backup_file` ainda não existe), cria automaticamente o baseline inicial e retorna status `backup_created`.
- Após qualquer auditoria que detecte alterações (`changes > 0`), atualiza o backup com `shutil.copy2` preservando metadados do arquivo.

### 4. `logger_service.py` — Registro de Erros
- Lê o caminho `error_log` em `config/config.json`.
- Caso o arquivo de configuração esteja inacessível ou inválido, utiliza automaticamente o fallback local `system_errors/error_log.txt`.
- Registra mensagens com timestamp no formato `[YYYY-MM-DD HH:MM:SS]`.

---

## Tipos de Eventos Auditados

| Grupo (`event_group`) | `change_type` | Descrição |
| :--- | :--- | :--- |
| `STRUCTURE` | `SHEET_ADDED` / `SHEET_REMOVED` | Aba adicionada ou removida do arquivo |
| `STRUCTURE` | `COLUMN_ADDED_WITH_FORMULAS` / `_VALUES` / `_MIXED_CONTENT` / `_EMPTY` | Nova coluna detectada e classificada pelo tipo de conteúdo |
| `STRUCTURE` | `FORMULA_COLUMN_COPIED_WITHIN_SHEET` / `_FROM_OTHER_SHEET` | Coluna de fórmulas copiada na mesma aba ou de outra aba |
| `STRUCTURE` | `VALUE_COLUMN_COPIED_WITHIN_SHEET` / `_FROM_OTHER_SHEET` | Coluna de valores copiada na mesma aba ou de outra aba |
| `STRUCTURE` | `MIXED_COLUMN_COPIED_WITHIN_SHEET` / `_FROM_OTHER_SHEET` | Coluna mista copiada na mesma aba ou de outra aba |
| `STRUCTURE` | `COLUMN_DERIVED` | Nova coluna com alta similaridade parcial em relação a uma coluna existente |
| `STRUCTURE` | `COLUMN_REMOVED` | Coluna existente no backup removida na versão atual |
| `CONTENT` | `CELL_FILLED` / `CELL_CLEARED` / `CELL_CHANGED` | Preenchimento, limpeza ou alteração de valor |
| `CONTENT` | `FORMULA_ADDED` / `FORMULA_CHANGED` / `FORMULA_REMOVED` / `FORMULA_REPLACED_WITH_VALUE` | Criação, edição, remoção ou sobrescrita de fórmula por valor estático |
| `CONTENT` | `FORMULA_ADDED_IN_NEW_COLUMN` / `VALUE_ADDED_IN_NEW_COLUMN` | Conteúdo inserido em coluna recém-criada |
| `CONTENT` | `COPIED_FORMULA_*` / `COPIED_COLUMN_VALUE_*` | Exceções pontuais onde uma coluna copiada divergiu da origem |
| `CONTENT` | `DERIVED_*` | Diferenças em relação à coluna base em colunas derivadas |

---

## Integração com VBA (`_AuditMeta` e Snapshot)

Para auditar planilhas compartilhadas sem bloquear o arquivo original enquanto os usuários trabalham, o sistema opera integrado aos módulos VBA disponíveis em `vba/` (`AuditSnapshotModule.bas` e `ThisWorkbook.cls`):

1. **Registro de autoria na aba `_AuditMeta`**: ao salvar ou modificar a planilha, o VBA grava metadados em formato chave-valor a partir da linha 2 (colunas `A` e `B`), incluindo `last_editor` (usuário) e `machine_name` (hostname).
2. **Geração do snapshot**: o VBA salva uma cópia de snapshot no caminho configurado em `current_file`.
3. **Leitura segura pelo Python**:
   - A aba `_AuditMeta` fica listada em `ignored_sheets` para que atualizações de metadados não gerem falsos positivos no diff.
   - O módulo `audit/workbook_reader.py` lê `last_editor` e `machine_name` diretamente dessa aba (com fallback para `getpass.getuser()` e `socket.gethostname()`).

---

## Integração com Power Automate e Alerta por E-mail

Sempre que uma auditoria detecta alterações (`total_changes > 0`), o arquivo `notifications/last_audit_summary.json` é atualizado com `flush()`, `os.fsync()` e `os.utime()`, servindo de gatilho para um fluxo no **Microsoft Power Automate**.

### Fluxo no Power Automate

```mermaid
flowchart LR
    T["When a file is modified<br/>(last_audit_summary.json)"] --> G["Get file content"]
    G --> C1["Compose / Parse JSON"]
    C1 --> Cond{"Condition<br/>(has_changes == true)"}
    Cond -- True --> Mail["Send an email (V2)<br/>(Outlook)"]
    Cond -- False --> End["Fim (sem envio)"]
```

1. **When a file is modified** (OneDrive / SharePoint): monitora alterações no `last_audit_summary.json`.
2. **Get file content**: lê o conteúdo JSON atualizado.
3. **Compose / Parse JSON**: interpreta a estrutura do resumo usando o schema do JSON.
4. **Condition**: valida se `has_changes` é `true` (e/ou se há alterações relevantes).
5. **Send an email (V2)**: dispara o alerta por e-mail via Outlook com os dados consolidados.

### Estrutura do JSON (`last_audit_summary.json`)

```json
{
    "has_changes": true,
    "timestamp": "2026-09-22 17:00:03",
    "monitored_name": "Planilha Exemplo",
    "last_editor": "usuario.exemplo",
    "computer": "PC-EXEMPLO-01",
    "file_name": "planilha_exemplo.xlsm",
    "source_file_path": "C:\\caminho\\para\\origem\\planilha_exemplo.xlsm",
    "total_changes": 2,
    "sheets": ["Aba Exemplo"],
    "change_types": [
        "CELL_FILLED",
        "VALUE_COLUMN_COPIED_WITHIN_SHEET"
    ],
    "first_changes": [
        {
            "timestamp": "2026-09-22 17:00:01",
            "user": "usuario.exemplo",
            "computer": "PC-EXEMPLO-01",
            "sheet": "Aba Exemplo",
            "cell": "R6",
            "event_group": "CONTENT",
            "change_type": "CELL_FILLED",
            "old_value": "",
            "new_value": "novo valor",
            "audit_id": "790b4f2e"
        }
    ]
}
```

### Exemplo de E-mail Disparado

- **Assunto**: `[Audit] Alteração detectada no Excel`
- **Corpo do e-mail**:
  - **Usuário**: `@{body('Parse_JSON')?['last_editor']}`
  - **Caminho**: `@{body('Parse_JSON')?['source_file_path']}`
  - **Máquina**: `@{body('Parse_JSON')?['computer']}`
  - **Horário**: `@{body('Parse_JSON')?['timestamp']}`
  - **Total de alterações**: `@{body('Parse_JSON')?['total_changes']}`
  - **Abas afetadas**: `@{join(body('Parse_JSON')?['sheets'], ', ')}`
  - **Tipos de alteração**: `@{join(body('Parse_JSON')?['change_types'], ', ')}`

---

## Configuração (`config.json`)

Copie `config/config.example.json` para `config/config.json` e ajuste conforme o ambiente:

| Chave | Tipo | Descrição |
| :--- | :--- | :--- |
| `monitored_files` | `list[dict]` | Lista de planilhas monitoradas (`name`, `current_file`, `backup_file`, `source_file`) |
| `notification_file` | `string` | Caminho do JSON de resumo atualizado a cada auditoria com mudanças |
| `log_file` | `string` | Caminho da planilha `.xlsx` onde os logs serão gravados (`AuditLog`) |
| `error_log` | `string` | Caminho do arquivo de log de erros do sistema |
| `ignored_sheets` | `list[string]` | Abas ignoradas na comparação (ex.: `["_AuditMeta"]`) |
| `header_row` | `int` | Número da linha de cabeçalho usada para mapear colunas (padrão: `1`) |
| `min_header_count` | `int` | Quantidade mínima de cabeçalhos para confiar no mapeamento por coluna |
| `detect_copied_columns` | `bool` | Habilita detecção de colunas copiadas/derivadas |
| `copied_column_similarity_threshold` | `float` | Limiar de similaridade (`0.0` a `1.0`) para classificar coluna como copiada |
| `derived_column_threshold` | `float` | Limiar de similaridade para classificar coluna como derivada (padrão: `0.70`) |
| `track_content_in_new_sheets` | `bool` | Registra todas as células preenchidas ao detectar nova aba |
| `track_content_in_added_columns` | `bool` | Registra células de novas colunas (quando não classificadas como cópia) |
| `track_content_in_removed_columns` | `bool` | Registra valores anteriores ao remover uma coluna |
| `monitor_polling_interval` | `int` | Intervalo (em segundos) entre ciclos de verificação no monitor |
| `monitor_cooldown_seconds` | `int` | Pausa (em segundos) após executar uma auditoria |

---

## Instalação e Execução

### Pré-requisitos
- Python 3.10+ (testado com Python 3.14)
- Dependência principal: `openpyxl` (e `pandas`, caso utilize scripts auxiliares)

### Instalação
```bash
pip install openpyxl pandas
```

### Configuração Inicial
```bash
copy config\config.example.json config\config.json
```
Edite `config/config.json` com os caminhos reais das planilhas e diretórios de saída.

### Execução
Para iniciar o monitoramento contínuo:
```bash
python service_monitor.py
```

Para rodar a suíte de testes unitários:
```bash
python -m unittest discover -s tests -v
```

Para executar uma auditoria avulsa em Python:
```python
from audit_engine import load_config, run_audit

config = load_config()
for file_cfg in config["monitored_files"]:
    result = run_audit(file_cfg)
    print(result)
```

---

## Segurança e Privacidade

- **Separação entre código e dados**: `config/config.json`, planilhas `.xlsx`/`.xlsm`, backups, snapshots, notificações JSON e logs de erro estão listados no `.gitignore` para evitar exposição acidental de caminhos de rede internos, nomes de usuários, hostnames ou dados de negócio.
- **Uso em arquivos confiáveis**: o módulo `openpyxl` realiza parsing de arquivos XML compactados (`.xlsx`/`.xlsm`). Utilize o motor apenas em planilhas de origem corporativa confiável.
- **Cuidado ao abrir `audit_log.xlsx`**: como o log preserva fórmulas literais (ex.: `=SUM(...)`) nas colunas `old_value` e `new_value` para rastreabilidade, evite habilitar execução automática de links/conteúdo externo caso audite planilhas de terceiros.
