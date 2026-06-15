# E-mail — Proposta: Radar de Conferência de Protocolos

**Para:** Luiz Muller; [demais envolvidos]
**Assunto:** Proposta de automação — Conferir Protocolo

---

Muller, bom dia.

Quero compartilhar uma proposta que desenvolvemos para dar mais estrutura e segurança ao processo de Conferir Protocolo, hoje conduzido quase inteiramente pela Thamyres. O objetivo é que todos possam avaliar e trazer contribuições antes de colocarmos em produção.

---

**Contexto**

O Conferir Protocolo é uma tarefa crítica: ela garante que os prazos cumpridos pelos advogados tenham sido de fato protocolados nos tribunais, dentro do prazo fatal. Hoje esse acompanhamento depende da memória e da disponibilidade da Thamyres em um momento de alta demanda — o que gera risco operacional e dificulta a escalabilidade do processo à medida que o escritório cresce.

---

**O que a solução faz**

A ideia é transformar o export diário do Legal One em um painel de controle estruturado, com disparo automático de alertas por e-mail para os advogados responsáveis.

O fluxo funciona em três momentos do dia:

**Manhã (8h–9h).** A Thamyres exporta dois relatórios do Legal One — a base completa de tarefas e o relatório específico de Conferir Protocolo — e aciona o script. Ele cruza automaticamente cada CP com o prazo associado no sistema, classifica todas as tarefas em cinco categorias e gera um relatório HTML para revisão:

- **A** — Prazo já cumprido → a Thamyres confirma nos autos e encerra o CP no Legal One.
- **B** — Prazo cancelado → o CP é cancelado no Legal One.
- **C** — Prazo fatal não informado → a Thamyres calcula manualmente e preenche antes do próximo ciclo.
- **D** — Fatal amanhã → e-mail automático ao advogado responsável, pedindo ciência e confirmação do protocolo.
- **E** — Fatal hoje → e-mail urgente ao advogado responsável, com solicitação de confirmação imediata.

O relatório traz uma visão panorâmica por tribunal (TJBA, TRT5, TJSP etc.), permitindo que a checagem seja feita tribunal por tribunal — que é como os sistemas funcionam na prática.

**Tarde (14h).** A Thamyres exporta novamente o CP do Legal One, já com as atualizações do dia. O script recarrega o relatório, marca quem já foi notificado de manhã e dispara uma recobrança apenas para os advogados com fatal hoje que ainda não responderam.

**Final do dia (17h).** Sem novo disparo automático. A Thamyres consulta o relatório da tarde para saber quais casos de fatal hoje ainda estão em aberto e faz o acompanhamento por telefone ou oralmente.

---

**O que melhora**

O ganho principal não é velocidade — é rastreabilidade e redução de risco. Hoje, se um CP cai nas lacunas da rotina, não existe evidência do que foi verificado, quando e por quem. Com a solução:

- Todo disparo de e-mail fica registrado em log com horário, categoria e destinatário, permitindo auditoria posterior.
- Os advogados passam a receber alertas formais e padronizados, com os dados do processo (CNJ, cliente, subtipo, prazo previsto, prazo fatal), reduzindo ruído e mal-entendidos.
- A Thamyres deixa de depender de memória e planilhas paralelas: o relatório diário consolida tudo o que precisa de ação em um único lugar.
- A supervisão do Muller fica facilitada: o relatório e os logs são acessíveis e autoexplicativos.

---

**O que não será feito agora — e por quê**

A solução cobre o monitoramento e a comunicação, mas não automatiza a verificação em si. Dois pontos específicos ficam fora do escopo desta fase:

**Acesso automático aos portais dos tribunais.** Verificar se o protocolo foi realizado exige login nos sistemas de cada tribunal (PJe, PROJUDI, e-SAJ, entre outros), navegação em páginas que variam por tribunal e por instância, e muitas vezes leitura do PDF protocolado para confirmar se é o documento correto. Automatizar isso de forma confiável é viável tecnicamente, mas exige um esforço de desenvolvimento significativamente maior e manutenção contínua à medida que os portais mudam. Optamos por deixar para uma segunda fase, quando tivermos validado que o fluxo manual assistido funciona bem na prática.

**Marcação automática no Legal One.** O Legal One possui API, mas preferimos não usá-la agora para não introduzir mutações automáticas no sistema enquanto o processo ainda está sendo calibrado. A Thamyres continua fazendo as atualizações manualmente, o que mantém um humano no loop e reduz o risco de inconsistências.

---

**Próximos passos**

O script está desenvolvido e testado com os exports reais do dia 25/05. Antes de colocar em produção, precisamos:

1. Validar os textos dos e-mails (categorias D e E) — especialmente o tom e o nível de detalhamento que queremos comunicar aos advogados.
2. Preencher os e-mails dos advogados que ainda não constam no cadastro da ferramenta.
3. Definir quem fica em cópia nos disparos (se alguém além do destinatário principal).
4. Combinar com a Thamyres a rotina de execução diária.

---

Peço que avaliem a proposta e me tragam qualquer dúvida, ajuste de escopo ou sugestão de melhoria. Se preferirem, podemos alinhar em uma chamada curta.

Obrigado.

---
*Theônio Freitas — CO-OPS Legal Services*
