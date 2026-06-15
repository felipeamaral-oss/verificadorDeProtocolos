# Conferir Protocolo — Guia de Execução
**PPF Advocacia · Controladoria Jurídica**

---

## Arquivos da pasta

| Arquivo | Função |
|---|---|
| `process_cp.py` | Script principal |
| `config.yaml` | Configuração de e-mail e tabela de advogados |
| `RELATORIO_MANHA.bat` | Fase 1 da manhã — gera relatório sem disparar e-mails (8h) |
| `DISPARAR_MANHA.bat` | Fase 2 da manhã — reexporta e dispara e-mails D e E (9h) |
| `DISPARAR_TARDE.bat` | Ciclo da tarde — recobrança dos E sem resposta (14h) |
| `historico/` | Logs JSON diários (controle de e-mails enviados) |

---

## Configuração inicial (fazer uma vez)

### 1. Instalar dependências
Abra o Prompt de Comando e rode:
```
pip install pandas openpyxl pyyaml
```

### 2. Preencher o config.yaml
Abra o `config.yaml` no Bloco de Notas e preencha:
- `senha_app`: senha de app do Gmail da conta legalops@ppf.adv.br
- `email` de cada advogado marcado com `PREENCHER`
- Advogados externos ou sem e-mail: trocar para `null`

---

## Uso diário

### Manhã — Fase 1: Relatório (8h)

**Exports necessários do Legal One:**
- `base_agenda_DDMM.xlsx` — base completa de tarefas (todos os status)
- `cp_DDMM.xlsx` — relatório filtrado de Conferir Protocolo do dia

Renomeie os arquivos exportados com esse padrão e salve na pasta.

**Executar:**
Clique duas vezes em `RELATORIO_MANHA.bat`

**O que acontece:**
1. Script gera o relatório HTML e abre no navegador
2. Você revisa as categorias A, B, C e faz as ações manuais no Legal One:
   - **A** — Prazo cumprido → confirmar nos autos e cumprir o CP
   - **B** — Prazo cancelado → cancelar o CP no Legal One
   - **C** — Fatal não informado → calcular e preencher o Prazo Fatal no Legal One
3. As categorias D e E são apenas visualizadas — **os e-mails ainda não são enviados**

---

### Manhã — Fase 2: Disparo (9h)

**Antes de executar:** reexporte a base do Legal One com os dados já atualizados. Salve na pasta com o mesmo nome, substituindo o arquivo anterior.

**Executar:**
Clique duas vezes em `DISPARAR_MANHA.bat`

**O que acontece:**
1. Script recarrega os dados atualizados
2. Casos que eram C e agora têm fatal preenchido aparecem como D ou E no relatório
3. Script exibe lista numerada das categorias D e E para confirmação
4. Você pode enviar para todos (ENTER) ou excluir casos específicos (ex: `x2,x5`)
5. E-mails são disparados e registrados no log do dia

> **Por que reexportar?** O prazo fatal fica gravado no Legal One na tarefa de Prazo,
> não no CP. O script precisa de um export atualizado para capturar os fatais
> preenchidos na Fase 1 e decidir se o caso vai para D ou E.

---

### Ciclo da tarde (14h)

**Exporte novamente** o `cp_DDMM.xlsx` do Legal One (dados atualizados).

Clique duas vezes em `DISPARAR_TARDE.bat`

**O que acontece:**
1. Script gera relatório atualizado
2. Casos marcados `[JÁ COBRADO]` = e-mail enviado de manhã
3. Antes de disparar, sinalize na lista quais advogados já responderam
4. Recobrança vai apenas para os E ainda pendentes sem resposta

---

### Ciclo das 17h

Sem novo disparo automático. Basta verificar no relatório da tarde
quais E ainda estão abertos e acompanhar por telefone/oral.

---

## Convenção de nomes de arquivo

| Export | Nome esperado |
|---|---|
| Base completa | `base_agenda_DDMM.xlsx` — ex: `base_agenda_2705.xlsx` |
| Conferir Protocolo | `cp_DDMM.xlsx` — ex: `cp_2705.xlsx` |

O script detecta automaticamente o arquivo mais recente com esse padrão.

---

## Controle de e-mails enviados

Cada dia gera um arquivo em `historico/YYYY-MM-DD.json` com registro de
todos os e-mails enviados, horário, categoria e destinatário.

O ciclo da tarde lê esse arquivo para identificar quem já foi cobrado
de manhã e exibir o badge `[JÁ COBRADO]` no relatório.

---

## Problemas comuns

**"python não é reconhecido"**
→ Reinstale o Python marcando "Add to PATH"

**"ModuleNotFoundError"**
→ Rode: `pip install pandas openpyxl pyyaml`

**"e-mail não encontrado para 'Nome do Advogado'"**
→ Preencha o e-mail desse advogado no `config.yaml`

**Prazo fatal aparece como "não informado" (categoria C)**
→ O campo Prazo Fatal não foi preenchido no lançamento do Legal One.
Calcular manualmente e preencher no sistema antes do próximo ciclo.

---

*Gerado automaticamente · CO-OPS Legal Services · PPF Advocacia*
