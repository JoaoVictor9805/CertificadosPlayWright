# Plano de Implementação — Correções do Robô Societário (DET / Gov.br)

> **Escopo:** Correção exclusivamente dos **6 problemas definitivamente comprovados** na execução real (`log_execucao_2026-11-26_13-32-17.txt`, `Relatorio_Execucao_26-11-2026_13-32-17.xlsx`, capturas de tela do portal DET e análise do código-fonte).

---

## 1. Diagnóstico Consolidado (Causas Raiz Comprovadas)

| # | Problema Comprovado | Evidência Direta | Impacto em Produção |
| :-: | :--- | :--- | :--- |
| **1** | Estouro do limite `MAX_PATH` (260 caracteres) do Windows ao gravar o 2º print da Caixa Postal | `TECSUL`: `parte1_todas.jpg` = **257 chars** (salvou); `parte2_nao_lidas.jpg` = **261 chars** (`[Errno 2]`). `MATOS`: **258** vs **262 chars**. Pior caso atual chega a **298 chars** | Falha crítica na Caixa Postal que interrompe o item antes de chegar na aba **Notificações** (por isso não tirava print das notificações) |
| **2** | `SEM_PROCURACAO` (e `CNPJ_RECUSADO_DET`) incrementam o contador de "3 falhas seguidas" | Em `processar_sessao_certificado` (`L2860-2864`, `L2952-2955`), qualquer `sucesso == False` soma `falhas_seguidas += 1`. Na R1 e R2, 2 falhas + 1 `SEM_PROCURACAO` atingiram 3 e abortaram o grupo | Interrompeu os **244 CNPJs restantes** da planilha em vez de seguir para o próximo |
| **3** | Ausência de pré-validação de certificados instalados no Windows + reprocessamento indevido na Rodada 2 + falso positivo no filtro UIA | `abrir_sessao_det_certificado` (`L2503-2520`) marca certificado ausente como `NAO_EXECUTADO`, fazendo a Rodada 2 (`L3171`) tentar de novo; `buscar_item_na_arvore` (`L822`) usa `nome_limpo.lower() in termo_str.lower()` sobre todos os descendants UIA | Perde tempo abrindo Chrome para certificado inexistente, repete tudo na R2, joga em `CNPJs_Pendentes.xlsx` e tem risco de selecionar certificado errado |
| **4** | Mensagem `"CNPJ deve ser diferente do usuário logado"` não tratada + bug de dessincronização do `perfil_ref[0]` | `processar_item_det` (`L1479`, `L1499-1515`, `L1524-1545`) só detecta perfil próprio quando `eh_proprio_certificado and perfil_ref[0] == 0`, incrementa `perfil_ref[0]` antes de o DET aceitar o CNPJ e não reconhece a mensagem da Imagem 1 | Quebra quando a coluna `Certificado` não tem `:CNPJ`, quando o CNPJ perdeu zero à esquerda ou após retry/troca de perfil; um `Cancelar` no 1º item bagunça os `ArrowDown` dos itens seguintes |
| **5** | Validação frágil no modal `Trocar Perfil` (`"Não existe procuração entre..."`) | `time.sleep(2)` fixo (`L1522`) após clicar em `Selecionar` e busca de erro na página inteira (`L1536`) sem confirmar fechamento do modal após `Cancelar` | Se a API do DET levar > 2s para responder, o robô não vê o banner vermelho e quebra com o modal aberto |
| **6** | Perda silenciosa de CNPJs duplicados em `mapa_itens` | Log registrou **247 CNPJs** carregados; após 1 `SEM_PROCURACAO` na R1 deveriam restar **246**, mas a R2 iniciou com **241** (5 linhas sobrescritas por `mapa_itens[doc]` em `L3112-3115`) | Divergência entre planilha de entrada, contadores, Rodada 2 e relatório final |

---

## 2. Arquivos Impactados

- **Principal:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py)
- **Apoio (somente leitura/importação ou pequeno helper reutilizável):** [`src/certificados.py`](src/certificados.py)
- **Testes automatizados (novo):** `tests/test_correcoes_robo.py` *(testes unitários para helpers de caminho, validação de certificados, circuit breaker e deduplicação)*

---

## 3. Especificação Detalhada das 6 Alterações

### Alteração 1 — Encurtamento de Pastas/Arquivos e Proteção `MAX_PATH` (`<= 245` chars)

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `sanitizar_nome_pasta` (`L85-98`), `_capturar_caixa_postal_fluxo` (`L1296-1441`), `processar_item_det` (`L1547-1557`, `L1716`, `L1789`, `L1845`, `L1899`, `L1945-1953`, `L1991`, `L2020-2026`) e `processar_sessao_certificado` (`L2808`).

#### 1.1. Padrão de nome de pastas
Criar funções dedicadas:
- `sanitizar_nome_pasta(texto: str, max_len: int = 35) -> str`
  - Remove caracteres inválidos no Windows (`\/*?:"<>|`), colapsa espaços/underscores e remove `.` e espaços das pontas.
- `montar_nome_pasta_com_cnpj(nome: str, cnpj: str, max_nome: int = 20) -> str`
  - Normaliza o CNPJ (somente dígitos, com `zfill(14)` quando aplicável).
  - Extrai até `max_nome` (20) caracteres do nome sanitizado (sem cortar com espaço/ponto/underscore no final) e concatena `_{cnpj}` → **máximo de 35 caracteres**.
  - Se `nome` estiver vazio, usa apenas `{cnpj}`.
  - Se `cnpj` estiver vazio (ex.: certificado sem documento ou CPF/fallback), usa `sanitizar_nome_pasta(nome, max_len=35)`.
  - **Exemplos:**
    - Certificado: `FALAVINHA NEXT ASSES_20791304000121` (35 chars)
    - Empresa: `TECSUL EQUIPAMENTOS_03509766000194` (34 chars)
    - Filiais sem colisão: `CAPRIGEM COMERCIO DE_78134731000389`, `CAPRIGEM COMERCIO DE_78134731000460` (35 chars)

#### 1.2. Padrão encurtado dos arquivos individuais
*(Remover a repetição de `DDMMAAAA_HHMMSS` — já presente na pasta `26-11-2026_13-32-17` — e abreviar sufixos longos. Caso opte por manter a data curta `DDMMAA`, adicionar `_{data_curta}` acrescenta apenas 7 caracteres e mantém tudo seguro.)*

| Tipo | Novo padrão de arquivo | Tamanho |
| :--- | :--- | :---: |
| Caixa Postal — Todas | `{doc}_{prefixo}p1_todas.jpg` | 27–35 chars |
| Caixa Postal — Não lidas | `{doc}_{prefixo}p2_nao_lidas.jpg` | 31–39 chars |
| Caixa Postal — Sem mensagens | `{doc}_{prefixo}p1_sem_msg.jpg` | 29–37 chars |
| Notificações — Prints | `{doc}_p{n}.jpg` | 21–22 chars |
| Print de erro do item | `erro_{etapa_curta}.jpg` *(máx. 35 chars)* | ≤ 35 chars |
| Downloads (`ArquivosBaixados`) | Nome original do DET (`suggested_filename`), protegido pela trava abaixo | Dinâmico |

#### 1.3. Trava automática para qualquer arquivo (`garantir_caminho_seguro`)
Criar utilitário `garantir_caminho_seguro(caminho: Path, limite_total: int = 245) -> Path`:
- Calcula `len(str(caminho.resolve()))`.
- Se exceder `limite_total` (ex.: PDF baixado com nome de 120 chars ou pasta-raiz muito longa no OneDrive):
  - Calcula o espaço restante para o nome do arquivo preservando `caminho.suffix` (ex.: `.pdf`, `.jpg`).
  - Trunca `caminho.stem` ao espaço disponível (adicionando um sufixo curto de desempate caso já exista arquivo com o mesmo nome, evitando sobrescrita).
  - Garante `caminho.parent.mkdir(parents=True, exist_ok=True)`.
- Aplicar `garantir_caminho_seguro(...)` em **todos** os `page.screenshot(...)`, `pyautogui.screenshot(...)` e `download.save_as(...)`.

#### 1.4. Correção auxiliar de rastreabilidade da etapa no log
- Fazer `_capturar_caixa_postal_fluxo` atualizar uma referência de etapa compartilhada (ex.: `etapa_ref[0] = ...`), para que, em caso de erro real na Caixa Postal, o relatório mostre exatamente qual sub-etapa falhou (e não sempre `'Abrindo a Caixa Postal'`).

---

### Alteração 2 — Separar Erros de Negócio das Falhas Técnicas no Circuit Breaker

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `processar_sessao_certificado` (`L2853-2864`, `L2952-2956`).

- Definir explicitamente quais status são **falhas técnicas** (que justificam interromper o grupo após 3 ocorrências seguidas):
  ```python
  STATUS_FALHA_TECNICA = {"FALHA_SISTEMA", "SESSAO_EXPIRADA"}
  ```
- Definir os status de **regra de negócio / validação esperada** (que **não** podem abortar o lote):
  ```python
  STATUS_NEGOCIO_NAO_TECNICO = {
      "SEM_PROCURACAO",
      "CNPJ_RECUSADO_DET",
      "CNPJ_IGUAL_USUARIO_LOGADO",
      "CERTIFICADO_NAO_INSTALADO",
      "CERTIFICADO_EXPIRADO",
  }
  ```
- Atualizar a lógica de `falhas_seguidas`:
  - `if sucesso:` → `falhas_seguidas = 0`
  - `elif status_code in STATUS_FALHA_TECNICA:` → `falhas_seguidas += 1`
  - `else:` → **não incrementa** `falhas_seguidas` (mantém o valor atual e segue normalmente para o próximo CNPJ).

---

### Alteração 3 — Pré-Validação dos Certificados Instalados no Windows e Blindagem do Popup UIA

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `executar_robo_hibrido`, `processar_sessao_certificado` (`L2782+`), `abrir_sessao_det_certificado` (`L2503-2520`) e `selecionar_e_confirmar_certificado` (`L758-900`), reutilizando `obter_certificados_instalados_windows()` de [`src/certificados.py`](src/certificados.py) (`L21-93`).

#### 3.1. Resolução prévia do certificado antes de abrir o Chrome
Criar função `resolver_certificado_windows(cert_alvo: str, certs_instalados: list[dict]) -> tuple[str, Optional[dict]]`:
- Consulta `obter_certificados_instalados_windows()` **uma única vez** no início da execução.
- Se `cert_alvo` for vazio (modo padrão): retorna `("PADRAO", None)`.
- Faz correspondência determinística (sem falsos positivos):
  1. Match exato por **CNPJ/CPF de 14 ou 11 dígitos** extraído de `cert_alvo` vs `c["documento"]`.
  2. Match por **nome completo** (`cert_alvo.lower() == c["nome_completo"].lower()`).
  3. Match por **razão social** (normalizando espaços/maiúsculas: `cert_alvo` contido em `c["razao_social"]` ou `c["nome_completo"]`, exigindo comprimento mínimo seguro ≥ 4 caracteres).
- Retornos possíveis:
  - `("NAO_INSTALADO", None)` → marca todos os itens do grupo com status **`CERTIFICADO_NAO_INSTALADO`** (`"Certificado '...' não encontrado no repositório do Windows"`), **não abre o Chrome**, **não reprocessa na Rodada 2**, **não entra em `CNPJs_Pendentes.xlsx`** e segue imediatamente para o próximo grupo.
  - `("EXPIRADO", cert_info)` → marca todos os itens do grupo com status **`CERTIFICADO_EXPIRADO`** (`"Certificado '...' expirado em DD/MM/AAAA"`), sem abrir o Chrome nem repetir na Rodada 2.
  - `("VALIDO", cert_info)` → promove `cert_alvo_resolvido = cert_info["nome_completo"]` (ex.: `RAZAO SOCIAL:CNPJ`), garantindo que:
    - a seleção no popup do Windows use o identificador completo;
    - `extrair_cnpj_certificado(cert_alvo_resolvido)` sempre encontre o CNPJ real do certificado **mesmo quando o usuário escreveu só a Razão Social na planilha**.
- **Fallback se `obter_certificados_instalados_windows()` falhar (lista vazia por erro no PowerShell):** mantém o fluxo atual tentando via popup sem bloquear falsamente; e, se o popup não encontrar o certificado (`L2504`), marca os itens como **`CERTIFICADO_NAO_INSTALADO`** (em vez de `NAO_EXECUTADO`), evitando repetição na Rodada 2.

#### 3.2. Blindagem de `buscar_item_na_arvore()` no popup UIA (`L811-826`)
- Restringir a busca aos tipos de controle de itens de lista/tabela do diálogo do Chrome/Windows (`ListItem`, `DataItem`, `TreeItem`, `Text`, `TableItem`), ignorando botões (`OK`, `Cancelar`), cabeçalhos e títulos de janela.
- **Remover** a cláusula perigosa `or nome_limpo.lower() in termo_str.lower()` (`L822`), mantendo apenas:
  - match exato do CNPJ de 14 dígitos (`cnpj_busca in re.sub(r"\D", "", nome_limpo)`), ou
  - match do `termo_str` dentro do `nome_limpo` (ou igualdade normalizada da razão social).

---

### Alteração 4 — Tratamento de `"CNPJ deve ser diferente do usuário logado"` e Seleção Explícita de Perfil

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `eh_cnpj_do_certificado` (`L121-128`), `processar_item_det` (`L1479-1545`) e `processar_sessao_certificado` (`L2852`, `L2880`).

#### 4.1. Normalização de CNPJ na comparação de perfil próprio
- Em `eh_cnpj_do_certificado(cnpj_item, cert_nome)`: normalizar apenas dígitos e, quando `len(digitos) < 14` e `len(digitos) != 11`, fazer `zfill(14)` para suportar CNPJs que perderam zero à esquerda no Excel.
- Como a Alteração 3 já resolve o `nome_completo` (`RAZAO SOCIAL:CNPJ`) antes de chamar `priorizar_proprio_certificado_no_grupo`, a própria empresa do certificado passará a ser **sempre priorizada como 1ª consulta**, tirando os prints direto sem abrir `Trocar Perfil`.

#### 4.2. Seleção explícita de perfil no dropdown (eliminando bug do `perfil_ref[0]`)
Criar helper `_selecionar_opcao_dropdown_perfil(page, opcao_texto: str) -> bool`:
- Clica no dropdown `ng-select` / `.br-select` dentro do modal `Trocar Perfil`.
- Em vez de apertar `ArrowDown` baseado em `perfil_ref[0]`, localiza e clica diretamente na opção visível no painel aberto pelo texto:
  - Para terceiros: `"Procurador"` (`div.ng-option:has-text('Procurador')`, `[role='option']:has-text('Procurador')`).
  - Para o próprio titular: `"Empregador"` / `"Meu Perfil"` (primeira opção correspondente ao titular no dropdown do DET).
- Mantém fallback controlado por teclado apenas se o DOM do dropdown mudar, mas **só atualiza** `perfil_ref[0]` **depois** de o modal `Trocar Perfil` fechar com sucesso (nunca antes de clicar em `Selecionar`).

#### 4.3. Tratamento direto de `"CNPJ deve ser diferente do usuário logado"`
- Caso a mensagem `"CNPJ deve ser diferente do usuário logado"` apareça no modal `Trocar Perfil` (por exemplo, se a empresa própria rodar após outro CNPJ na mesma sessão ou se o certificado estiver em modo padrão sem `cert_alvo`):
  - **Se o perfil atual já for o próprio titular (`perfil_ref[0] == 0`):** fecha o modal clicando em `Cancelar` e segue direto para **Caixa Postal** e **Notificações** normalmente.
  - **Se o perfil atual estiver em outro cliente (`perfil_ref[0] > 0`):** seleciona no mesmo modal a opção do perfil próprio (`Empregador` / titular), clica em `Selecionar`, confirma o fechamento do modal, reseta `perfil_ref[0] = 0` e segue direto para **Caixa Postal** e **Notificações** normalmente.
  - **Fallback defensivo:** se por qualquer motivo não conseguir retornar ao perfil próprio, fecha o modal (`Cancelar`) e retorna `(False, "CNPJ_IGUAL_USUARIO_LOGADO", "CNPJ coincide com o usuário logado e não foi possível alternar para perfil próprio")` sem incrementar `falhas_seguidas`.

---

### Alteração 5 — Espera Ativa e Leitura Restrita ao Modal `Trocar Perfil` (`"Não existe procuração..."`)

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `processar_item_det` (`L1520-1545`).

Criar helpers dedicados:
1. `_fechar_modal_trocar_perfil(page)`:
   - Clica em `Cancelar` dentro do modal; verifica se o modal sumiu (até 3s); se ainda estiver visível, tenta clicar no botão fechar (`×` / `button[aria-label*='Fechar']`) ou enviar `Escape`.
2. `_aguardar_resultado_trocar_perfil(page, timeout_s: float = 8.0) -> tuple[str, str]`:
   - Substitui o `time.sleep(2)` fixo por um loop com polling curto (a cada `0.25s`, até `8s`) após clicar em `Selecionar`.
   - Escopa a busca **exclusivamente ao container do modal** (`div.br-modal, .modal-content, [role='dialog']`, com fallback seguro para elementos de alerta `.br-message.danger, .feedback.danger, [role='alert']`).
   - Encerra imediatamente assim que detectar uma das condições:
     1. **Modal fechou / sumiu da tela** → retorna `("SUCESSO", "")`.
     2. **Erro `"CNPJ deve ser diferente do usuário logado"`** → retorna `("PROPRIO_USUARIO", texto_alerta)`.
     3. **Erro `"CNPJ inválido"`** (ou CPF inválido) → fecha modal e retorna `("CNPJ_RECUSADO_DET", texto_alerta)`.
     4. **Erro de procuração/vínculo** (`"não existe procuração"`, `"procuração"`, `"vínculo"`, `"não encontrado"`, `"não autorizado"`, `"perfil não"`) → fecha modal e retorna `("SEM_PROCURACAO", texto_alerta)` gravando a **mensagem real do DET** no relatório (ex.: `Não existe procuração entre J E A ASSESSORIA EMPRESARIAL LTDA e 03.509.766/0001-94 para o Domicílio Eletrônico Trabalhista`).
     5. **Timeout (modal continuou aberto sem mensagem conhecida)** → fecha modal e retorna `("FALHA_SISTEMA", "Tempo limite aguardando resposta ao trocar perfil no DET")`.

---

### Alteração 6 — Correção da Chave de `mapa_itens` e Deduplicação Transparente

**Onde alterar:** [`src/automacao_hibrida_final.py`](src/automacao_hibrida_final.py) — `executar_robo_hibrido` (`L3100-3216`), `processar_sessao_certificado`, `abrir_sessao_det_certificado`, `_marcar_itens_pendentes_nao_executados` e `registrar_pulo_2fa`.

- Passar a indexar `mapa_itens` por chave composta `(cert_chave, doc)` em vez de apenas `doc`:
  - Permite o mesmo CNPJ existir sob **dois certificados diferentes** sem sobrescrever nenhum dos dois no relatório.
  - Se houver linhas **exatamente duplicadas** (`mesmo certificado + mesmo CNPJ`), deduplicar na leitura da planilha e emitir um `logger.warning` explícito listando a quantidade e os CNPJs duplicados ignorados.
- Garantir que `total_itens = len(mapa_itens)` seja sempre igual à soma dos itens em `grupos_certificados`, mantendo 100% de coerência entre:
  - barra/log de progresso (`X/N`),
  - Rodada 2,
  - `Relatorio_Execucao_*.xlsx`, e
  - `CNPJs_Pendentes.xlsx`.

---

## 4. Matriz Consolidada de Status (Comportamento Final)

| Status Final | Conta em `falhas_seguidas`? | Vai para Rodada 2? | Vai para `CNPJs_Pendentes.xlsx`? | Cor no Relatório Excel |
| :--- | :---: | :---: | :---: | :--- |
| `SUCESSO` | Zera (`= 0`) | Não | Não | Verde (`E2EFDA`) |
| `SEM_PROCURACAO` | **Não** | Não | Não | Cinza/Azul claro (`D9E1F2`) |
| `CNPJ_RECUSADO_DET` | **Não** | Não | Não | Cinza/Azul claro (`D9E1F2`) |
| `CERTIFICADO_NAO_INSTALADO` | **Não** | **Não** | **Não** | Amarelo/Laranja claro (`FFF2CC`) |
| `CERTIFICADO_EXPIRADO` | **Não** | **Não** | **Não** | Amarelo/Laranja claro (`FFF2CC`) |
| `CNPJ_IGUAL_USUARIO_LOGADO` *(fallback)* | **Não** | Não | Não | Amarelo claro (`FFF2CC`) |
| `EXIGE_2FA` | N/A (pula grupo) | Não | Sim | Amarelo (`FFF2CC`) |
| `FALHA_SISTEMA` | **Sim (`+1`)** | Sim | Sim | Vermelho claro (`FCE4D6`) |
| `NAO_EXECUTADO` *(ex.: portal fora do ar / abortado)* | N/A | Sim | Sim | Vermelho claro (`FCE4D6`) |

*Obs.: Também atualizar o log de resumo final (`L3217-3229`) para discriminar sucessos, validações de negócio (sem procuração / certificado ausente / CNPJ inválido), bloqueados por 2FA e falhas técnicas pendentes.*

---

## 5. Ordem Recomendada de Implementação

1. **Helpers de caminho e nomes** (`montar_nome_pasta_com_cnpj`, `garantir_caminho_seguro`, nomes curtos dos prints e downloads + propagação de `etapa_ref`).
2. **Chave composta `(cert_chave, doc)` e deduplicação** em `executar_robo_hibrido` e assinaturas das funções de sessão/relatório.
3. **Pré-validação de certificados** (`resolver_certificado_windows`) + blindagem de `buscar_item_na_arvore()` no popup UIA + novos status `CERTIFICADO_NAO_INSTALADO` / `CERTIFICADO_EXPIRADO`.
4. **Modal `Trocar Perfil`** (`_selecionar_opcao_dropdown_perfil`, `_aguardar_resultado_trocar_perfil`, `_fechar_modal_trocar_perfil`, tratamento de `"CNPJ deve ser diferente do usuário logado"` e normalização de CNPJ em `eh_cnpj_do_certificado`).
5. **Circuit breaker e relatório/resumo** (separação de `STATUS_FALHA_TECNICA`, cores no Excel e resumo final detalhado).
6. **Testes unitários e validação final.**

---

## 6. Plano de Verificação e Testes

### 6.1. Testes unitários automatizados (`tests/test_correcoes_robo.py`)
- **`MAX_PATH`:**
  - Validar que, usando o caminho base real de produção (`C:\Users\dp.falavinha\Desktop\RoboSocietario-V2\Resultados\CapturasDeTela-Downloads\26-11-2026_13-32-17`), todos os cenários (empresa com 90 chars, `filiais_p1_sem_msg.jpg`, `p2_nao_lidas.jpg`, PDF baixado com 150 chars) resultam em caminhos `<= 245` caracteres.
  - Validar que filiais com mesmo início de nome (`CAPRIGEM ... FILILA 03` vs `FILILA 04`) geram pastas distintas sem colisão.
- **Circuit breaker:**
  - Simular sequência de 5 `SEM_PROCURACAO` + 2 `CNPJ_RECUSADO_DET` + 1 `SUCESSO` e garantir que o grupo **não** é interrompido.
  - Simular 3 `FALHA_SISTEMA` seguidas e garantir que o grupo continua sendo interrompido corretamente.
- **Pré-validação de certificados:**
  - Testar match por CNPJ, por nome completo, por Razão Social sem CNPJ (resolvendo o CNPJ real do certificado), certificado expirado (`CERTIFICADO_EXPIRADO`) e certificado inexistente (`CERTIFICADO_NAO_INSTALADO`).
- **Perfil próprio e normalização de CNPJ:**
  - Testar `eh_cnpj_do_certificado` com CNPJ de 14 dígitos, CNPJ sem zero à esquerda (13 dígitos) e certificado resolvido a partir de Razão Social.
- **Deduplicação e `mapa_itens`:**
  - Simular planilha com CNPJs repetidos no mesmo certificado e com o mesmo CNPJ em dois certificados diferentes, validando consistência total de contadores e ausência de perda silenciosa.

### 6.2. Validação prática (homologação antes de compilar o `.exe`)
1. Rodar uma planilha de teste contendo:
   - 1 empresa com **nome bem longo** (ex.: `SKS AMBIENTAL...`) e **mensagens na Caixa Postal + Notificações** → conferir que salva `p1_todas`, `p2_nao_lidas` e todos os prints de `Notificacao` sem erro.
   - **4 empresas seguidas sem procuração** → conferir que o robô grava a mensagem real do DET como `SEM_PROCURACAO` e **segue até o fim da planilha**.
   - **1 grupo com certificado não instalado** + **1 grupo válido** → conferir que o ausente é pulado instantaneamente (`CERTIFICADO_NAO_INSTALADO`), não entra na Rodada 2 e o grupo válido executa normalmente.
   - **Próprio CNPJ do certificado** (inclusive testando coluna `Certificado` só com Razão Social e também aparecendo após outro cliente) → conferir que tira os prints normalmente sem quebrar em `"CNPJ deve ser diferente do usuário logado"`.
2. Recompilar o executável via `compilar_executavel.bat` após aprovação da homologação.
