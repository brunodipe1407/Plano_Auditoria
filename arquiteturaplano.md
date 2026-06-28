# arquiteturaplano.md — Especificação do app "CAGE/RS – Plano de Auditoria"

> Documento de arquitetura e requisitos para construção do aplicativo a partir do template
> Excel `plano_cage.xlsx` (CAGE/SEFAZ-RS). Esta especificação é **autossuficiente**: descreve
> estrutura, regras de cálculo, fluxo entre módulos, dinamização de campos, identidade visual e
> critérios de aceitação. Quem construir deve seguir este arquivo como fonte da verdade.
>
> **Arquivos de apoio que devem estar na mesma pasta do projeto:**
> - `plano_cage.xlsx` — template original (extrair daqui as listas longas: unidades, coordenadores, supervisores, auditores).
> - `cage_RS.png` — logomarca oficial da CAGE (embutir em base64 no HTML).

---

## 1. Visão geral

- **O que é:** ferramenta de planejamento de auditoria baseada na metodologia de risco do TCU
  (Roteiro de Auditoria de Gestão de Riscos, TCU/2017, adaptado), usada pela CAGE/RS.
- **Objetivo:** transformar o template Excel de preenchimento em um aplicativo interativo, com
  fluxo encadeado entre as "planilhas", cálculo ao vivo e blocos dinâmicos — **sem remover nenhum campo**.
- **Usuário:** auditor do Estado (CAGE). Uso individual por trabalho de auditoria.
- **Deploy:** arquivo único, publicável no GitHub Pages (`brunodipe1407.github.io`) ou aberto localmente.

### Princípios inegociáveis
1. **Nenhum campo do template é removido.** Só a forma de interagir melhora.
2. **Arquivo único, HTML, offline, autocontido.** Sem dependências externas (CDN, fontes remotas, APIs). Tudo embutido.
3. **Modelo de dados central e reativo.** Uma única estrutura de estado alimenta todos os módulos; mudou em um lugar, reflete em todos (substitui as fórmulas cruzadas e o `postMessage` do Excel).
4. **Motor de cálculo nativo em JS** replicando exatamente a lógica das abas `Tabelas` e `Mapa de Calor`.
5. **Sem erros `#REF!`.** O template original tem referências quebradas nas Matrizes de Achados/Referência — devem ser corrigidas religando o fluxo corretamente.

---

## 2. Stack e restrições técnicas

- HTML + CSS + JavaScript puro (vanilla). Sem framework obrigatório; se usar algo, deve ser embutido inline (sem `<script src>` externo).
- **Proibido** depender de `localStorage` para funcionar — ele é usado só para autosave de conveniência (ver §11). O estado real vive em memória e é exportável como JSON.
- Logo embutida como `data:image/png;base64,...` (arquivo `cage_RS.png`, 621×166, ~32 KB).
- Responsivo o suficiente para uso em desktop, smartphone e tablet.
- Linguagem em **português do Brasil**.

---

## 3. Identidade visual

Manter o esquema de cores **da planilha** (não inventar paleta nova).

| Token | Hex | Uso |
|---|---|---|
| `--cage-navy` | `#002060` | Cor estrutural dominante: cabeçalhos de seção, barras, títulos. Texto sobre navy = branco. |
| `--cage-teal` | `#00C4B3` | Acento (botões de ação, destaques, foco, a cor da logo). |
| `--cage-red` | `#C00000` | Alertas, exclusões, validações negativas. |
| `--cage-yellow` | `#FFFF00` | Realce pontual (campo que precisa de atenção). |

**Escala de calor / classificação de risco** (fiel à aba Matriz de Riscos):

| Classificação | Hex de fundo | Texto |
|---|---|---|
| Crítico | `#FF9F9F` | `#5A0000` |
| Alto | `#FFE285` | `#5A3D00` |
| Moderado | `#FFFFBD` | `#5A5A00` |
| Baixo | `#B5E6A2` | `#1E4A12` |
| Irrelevante | `#ECECEC` (neutro claro) | `#444` |

- **Tipografia:** `'Segoe UI', system-ui, Roboto, sans-serif` (a planilha usa Segoe UI nos títulos e Calibri no corpo).
- **Cabeçalho do app:** logo CAGE à esquerda + título **"CAGE/RS – Plano de Auditoria"**. Barra superior navy.

---

## 4. Modelo de dados central (estado reativo)

Toda a aplicação opera sobre **um objeto de estado**. Sugestão de formato (preservar nomes existentes na planilha, pode criar se necessário,
mas manter a semântica e o encadeamento):

```js
const state = {
  meta: { versao: "1.0", criadoEm: null, atualizadoEm: null },

  entendimento: {
    unidadeAuditada: "",      // dropdown travado (Listas)
    numBaseAuditoria: "",
    objeto: "",
    coordenador: "",          // dropdown travado (Listas)
    equipe: "",
    elaboradoPor: "", elaboradoData: "",     // auditor (dropdown) + data
    revisadoPor: "",  revisadoData: "",
    supervisionadoPor: "", supervisionadoData: "",
    objetivos: [ { id, texto } ],            // DINÂMICO (ver §8)
    fluxoDescritivo: "",
    normativas: "",
    entendimentoObjeto: ""
  },

  riscos: [
    {
      id, ref: "R1",                          // ref recalculada na renumeração
      objetivoId: null,                       // referencia entendimento.objetivos[].id
      texto: "",                              // "R1 - ..."
      fonteRisco: { tipo: "interna|externa", categoria: "" },  // alimenta sugestão de causas
      causas:        [ { id, ref: "Cs 1.1", texto: "" } ],     // DINÂMICO, inicia com 2
      consequencias: [ { id, ref: "Cq 1.1", texto: "" } ],     // DINÂMICO, inicia com 2

      // Matriz de Riscos e Controles (mesmo risco):
      probabilidade: "",        // dropdown (Raro..Esperado)
      impacto: "",              // dropdown (Irrelevante..Crítico)
      controlesChave: "",
      avaliacaoControle: "",    // dropdown (Forte..Inexistente)
      comentariosPreliminar: "",
      conclusaoCoordenador: "", // dropdown: "Escopo" | "Não será avaliado"
      justificativaEscopo: "",

      // Overrides manuais das colunas calculadas (null = usar valor calculado):
      override: {
        classificacaoInerente: null, justificativaClassInerente: "",
        classificacaoResidual: null, justificativaClassResidual: "",
        testeRecomendado: null,      justificativaTeste: "",
        prioridade: null,            justificativaPrioridade: ""
      }
    }
  ],

  planejamento: {
    questaoGeral: "",
    // subquestões pertencem a riscos EM ESCOPO (ver §9); cada risco em escopo tem suas subquestões:
    subquestoesPorRisco: {
      [riscoId]: [ { id, ref: "1.1", texto: "", criterio: "", procedimentos: "", pt: "PT1.1" } ]  // DINÂMICO
    },
    respostaQuestaoGeral: ""
  },

  achados: {
    // gerado a partir das subquestões planejadas; cada linha pode ter situação/conclusão/recomendação
    linhas: [ { id, riscoId, subquestaoId, situacaoEncontrada: "", conclusaoFinal: "", recomendacao: "", beneficioEsperado: "", observacoesRevisor: "" } ]
  }
};
```

**Regra-mestre de reatividade:** qualquer alteração em `entendimento` (Unidade/Base/Objetivos),
em `riscos[].texto`, `causas`, `consequencias`, ou nas decisões de escopo deve recalcular/propagar
automaticamente para todos os módulos que dependem disso (ver grafo no §9).

---

## 5. Navegação

**Híbrida:** todas as abas livremente acessíveis (menu lateral ou abas no topo) **+ indicador de progresso**
mostrando o quanto cada módulo está preenchido (ex.: barra/percentual ou check por seção).

Ordem lógica das abas:
1. Entendimento → 2. Identificação e Análise de Riscos → 3. Matriz de Riscos e Controles →
4. Mapa de Calor → 5. Matriz de Planejamento → 6. Matriz de Achados → 7. Matriz de Referência →
(apoio) Catálogo de Vulnerabilidades · Tabelas (referência) · Orientações.

O auditor pode pular entre abas, mas o indicador sinaliza dependências não satisfeitas
(ex.: "defina riscos em escopo antes de planejar").

---

## 6. Módulos (campo a campo — nenhum removido)

### 6.1 Entendimento (cabeçalho-mestre)
Campos: Unidade Auditada *(dropdown travado)*, N° da Base de Auditoria *(texto)*, Objeto da Auditoria
*(texto)*, Coordenador *(dropdown travado)*, Equipe de Auditoria *(texto)*, Elaborado por *(dropdown auditor)* +
Data *(date picker)*, Revisado por *(dropdown)* + Data, Supervisionado por *(dropdown)* + Data.

- **Objetivos do Trabalho:** lista **DINÂMICA** (Objetivo 1, 2, 3, …) com adicionar/remover (§8). Esses objetivos viram opções do dropdown "Objetivo" na Identificação.
- **Fluxo Descritivo / Mapeamento do Processo:** textarea. Placeholder com a orientação original ("Descrever o fluxo do processo em nível de detalhe adequado… evitar insuficiência de informações e desperdício de recursos…").
- **Normativas Aplicáveis:** textarea.
- **Entendimento do Objeto do Trabalho:** textarea.

A Unidade e a Base preenchidas aqui aparecem (somente leitura) no topo de todas as outras abas.

### 6.2 Identificação e Análise de Riscos
Cabeçalho: Unidade/Base (auto), Elaborado por + Data.
Lista de **riscos DINÂMICA** (inicia com **3**). Para cada risco:

- **Objetivo:** dropdown com os objetivos do Entendimento.
- **Risco:** texto, rotulado "R{n} - …" (n = posição, renumerada).
- **Fonte do Risco:** seletor estruturado **Fonte Interna / Externa → Categoria** (ver catálogo §13). A escolha **sugere causas automaticamente** (ver regra abaixo).
- **Possíveis Causas:** lista **DINÂMICA**, inicia com **2** ("Cs {n}.{m} - …"), com item clicável para adicionar e para remover causa. **Campo de texto sempre editável.**
- **Possíveis Consequências:** lista **DINÂMICA**, inicia com **2** ("Cq {n}.{m} - …"), adicionar/remover. **Sempre editável.**

> **Sugestão automática de causas:** ao escolher a Fonte do Risco (categoria), o app **pré-preenche/seeds**
> os campos de causa com itens do catálogo de Vulnerabilidades daquela categoria (§13), mas o auditor
> pode editar, apagar ou trocar livremente. O importante é **garantir o encadeamento numérico** (Cs/Cq
> sempre coerentes com o número do risco e renumerados ao adicionar/remover). Mesma lógica vale para consequências.

### 6.3 Matriz de Riscos e Controles
É o **mesmo conjunto de riscos** da Identificação (o texto do risco vem de lá; não redigitar). Por risco:

| Coluna | Tipo | Origem |
|---|---|---|
| Objetivo | auto | da Identificação |
| Referência do Risco | auto | "R{n}" |
| Risco | auto | da Identificação |
| Probabilidade | **dropdown** | Raro/Improvável/Possível/Provável/Esperado |
| Probabilidade (P) | **calc** | pontuação 1–5 (ver §7) |
| Impacto | **dropdown** | Irrelevante/Baixo/Moderado/Alto/Crítico |
| Impacto (I) | **calc** | pontuação 1–5 |
| Índice Inerente (P×I) | **calc** | P × I |
| Classificação do Risco Inerente | **calc** | faixa 1–25 (ver §7) |
| Controles-Chave | texto | — |
| Avaliação Preliminar do Controle (Teste de Desenho) | **dropdown** | Forte/Satisfatório/Mediano/Fraco/Inexistente |
| Situação do Controle | **calc** | descrição do nível de controle (§7) |
| Classificação do Risco Residual (após Teste de Desenho) | **calc** | matriz combinada (§7) |
| Síntese da Avaliação Preliminar | **calc** | comentário da matriz combinada (§7) |
| Comentários Sobre a Avaliação Preliminar | texto | — |
| Teste Recomendado | **calc** | matriz combinada (§7) |
| Prioridade | **calc** | matriz combinada (§7) |
| Conclusão do Coordenador | **dropdown** | "Escopo" / "Não será avaliado" |
| Justificativa para incluir ou excluir risco da avaliação | texto | — |

> **Override + justificativa (regra confirmada):** as colunas **calc** mostram o valor calculado ao vivo,
> mas o auditor pode **sobrepor manualmente** (Classificação Inerente, Classificação Residual, Teste
> Recomendado, Prioridade). Ao sobrepor, **abre um campo de justificativa obrigatório** e o valor exibe
> marca visual de "ajustado pelo auditor", mantendo o valor sugerido visível ao lado.

### 6.4 Mapa de Calor
Grade 5×5 **interativa** (Impacto × Probabilidade) que **plota a posição de cada risco analisado**
(usar Impacto e Probabilidade escolhidos). Ver valores e correção de bug no §12.

### 6.5 Matriz de Planejamento
Cabeçalho: Unidade/Base (auto), Elaborado por + Data.
- **Questão Geral de Auditoria:** texto.
- **Só recebe os riscos marcados como "Escopo"** (§9). Para cada risco em escopo:
  - **Subquestões DINÂMICAS** ("1.1, 1.2, …, 1.n"), com adicionar/remover e renumeração.
  - Por subquestão: Critério, Procedimentos de Auditoria, Programa de Trabalho ("PT1.1, …").
- **Resposta à Questão Geral de Auditoria:** texto.

### 6.6 Matriz de Achados
Gerada a partir das subquestões planejadas. Colunas: Risco, Causa(s), Consequência(s), Subquestão,
Critério(s), Situação Encontrada *(texto)*, Conclusão Final *(texto)*, Recomendação *(texto)*,
Benefício Esperado *(texto)*, Observações do Revisor *(texto)*. Cabeçalho: Entidade/Base (auto),
Elaborado/Revisado por + Datas. **Religar tudo corretamente — sem `#REF!`.**

### 6.7 Matriz de Referência
Variante da Matriz de Achados com ordem de colunas: Subquestão, Risco, Causa(s), Consequência(s),
Critério(s), Situação Encontrada, Recomendação, Benefício Esperado, Observações do Revisor.
Mesma origem de dados; também **sem `#REF!`**.

### 6.8 Catálogo de Vulnerabilidades (apoio)
Painel navegável (§13) que alimenta a sugestão de causas. Mostra Fontes Internas/Externas → categorias → itens, com botão "inserir como causa".

### 6.9 Tabelas (apoio/referência)
Exibir as escalas (Probabilidade, Impacto, Nível de Risco Inerente/Residual, Confiança no Controle) como referência para o auditor, com as descrições do §7.

### 6.10 Orientações (ajuda contextual)
Cada campo tem um ícone ℹ️ com o texto-guia correspondente (extrair os textos completos da aba `Orientações` do `plano_cage.xlsx`). Resumo dos campos cobertos: Objeto da Auditoria, Objetivo do Objeto, Fluxo Descritivo, Normativas, Entendimento do Objeto, Questão de Auditoria, Risco, Fonte do Risco, Possíveis Causas, Possíveis Consequências, Probabilidade, Impacto, Risco Inerente, Controles-chave, Avaliação Preliminar do Controle, Situação do Controle, Risco Residual, Comentários, Tipo de Teste, Conclusão do auditor, Justificativa para não avaliar, Questão Geral, Subquestão, Critério, Procedimentos, Resposta à Questão Geral.

---

## 7. Motor de cálculo (replicar exatamente)

### 7.1 Pontuação de Probabilidade (1–5)
`Raro=1, Improvável=2, Possível=3, Provável=4, Esperado=5`

### 7.2 Pontuação de Impacto (1–5)
`Irrelevante=1, Baixo=2, Moderado=3, Alto=4, Crítico=5`

### 7.3 Índice Inerente
`Índice = P × I` (de 1 a 25). Se faltar P ou I, exibir vazio.

### 7.4 Classificação do Risco Inerente (faixas)
> **Correção do template:** o Excel original tem lacunas (os valores 11 e 21–24 caíam em branco).
> Usar **faixas contíguas** cobrindo 1–25:

| Faixa (P×I) | Classificação |
|---|---|
| 1–5 | Irrelevante |
| 6–10 | Baixo |
| 11–15 | Moderado |
| 16–20 | Alto |
| 21–25 | Crítico |

### 7.5 Níveis de Confiança no Controle (Avaliação Preliminar do Controle)
Pontuação e descrição da "Situação do Controle" (coluna calc):

| Nível | Pontuação | Funcionamento | Descrição (Situação do Controle) |
|---|---|---|---|
| Forte | 5 | Efetivo | O controle funciona adequadamente. Institucionalizado e sustentado por ferramentas adequadas, em nível de "melhor prática"; mitiga o risco em todos os aspectos relevantes. |
| Satisfatório | 4 | Necessita de pequenas melhorias | Pequenas inconsistências. Institucionalizado, passível de aperfeiçoamento, mas mitiga o risco razoavelmente. |
| Mediano | 3 | Necessita de grandes melhorias | Apresenta inconsistências. Razoavelmente institucionalizado, pode falhar por não contemplar todos os aspectos ou por desenho/ferramentas inadequados. |
| Fraco | 2 | Necessita ser redesenhado | Grandes inconsistências. Não institucionalizado; na esfera pessoal dos operadores; em geral manual. |
| Inexistente | 1 | Necessário desenvolver | Controle não existe, não funciona ou não está implementado. |

> Nota do template: não há controle perfeito (RC nunca < 0,20); limitações: custo-benefício, burla pela administração, conluio, erro de julgamento, falha humana, eventos externos.

### 7.6 Matriz combinada Risco Inerente × Controle → (Residual, Síntese, Teste, Prioridade)
Esta é a tabela auxiliar central (aba `Tabelas`, V:AB). **Chave = Classificação Inerente + Avaliação do Controle.**
Reproduzir as 25 combinações:

| Risco Inerente | Avaliação do Controle | Risco Residual | Síntese (comentário) | Teste Recomendado | Prioridade |
|---|---|---|---|---|---|
| Irrelevante | Inexistente | Insignificante | Pelo princípio da eficiência e custo-benefício, não é justificável trabalhar estes riscos. | Realizar testes apenas se o auditor julgar necessário | Mínima |
| Irrelevante | Fraco | Insignificante | (idem acima) | Realizar testes apenas se o auditor julgar necessário | Mínima |
| Irrelevante | Mediano | Insignificante | (idem) | Realizar testes apenas se o auditor julgar necessário | Mínima |
| Irrelevante | Satisfatório | Insignificante | (idem) | Realizar testes apenas se o auditor julgar necessário | Mínima |
| Irrelevante | Forte | Insignificante | (idem) | Realizar testes apenas se o auditor julgar necessário | Mínima |
| Baixo | Inexistente | Baixo | Pelo custo-benefício, não seria necessário trabalhar; mas poderão ser testados conforme avaliação do auditor. | Realizar testes apenas se o auditor julgar necessário | Muito baixa |
| Baixo | Fraco | Baixo | (idem) | Realizar testes apenas se o auditor julgar necessário | Muito baixa |
| Baixo | Mediano | Baixo | (idem) | Realizar testes apenas se o auditor julgar necessário | Muito baixa |
| Baixo | Satisfatório | Baixo | (idem) | Realizar testes apenas se o auditor julgar necessário | Muito baixa |
| Baixo | Forte | Baixo | (idem) | Realizar testes apenas se o auditor julgar necessário | Muito baixa |
| Moderado | Inexistente | Médio | Controle inexiste. Exame pode confirmar consequências adversas da ausência do controle. | Testes substantivos | Alta |
| Moderado | Fraco | Baixo/Médio | Controle inadequado. Exame pode confirmar consequências adversas da inadequação. | +Testes substantivos | Alta, dependerá do nível dos riscos que o controle pretende mitigar |
| Moderado | Mediano | Baixo/Médio | Efetividade pode ser testada; ao mesmo tempo confirmar consequências de funcionamento não ideal. | Testes substantivos/Testes de Controles | Alta, dependerá do nível dos riscos que o controle pretende mitigar |
| Moderado | Satisfatório | Baixo/Médio | Adequado na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Baixa |
| Moderado | Forte | Baixo | Forte na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Baixa |
| Alto | Inexistente | Alto | Controle inexiste. Exame pode confirmar consequências adversas. | Testes substantivos | Muito alta |
| Alto | Fraco | Médio/Alto | Controle inadequado. Exame pode confirmar consequências da inadequação. | +Testes substantivos | Alta |
| Alto | Mediano | Médio/Alto | Efetividade pode ser testada; confirmar consequências de funcionamento não ideal. | Testes substantivos/Testes de Controles | Alta, dependerá do nível dos riscos que o controle pretende mitigar |
| Alto | Satisfatório | Médio | Adequado na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Baixa |
| Alto | Forte | Baixo/Médio | Forte na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Baixa |
| Crítico | Inexistente | Extremo | Controle inexiste. Exame pode confirmar consequências adversas. | Testes substantivos | Muito alta |
| Crítico | Fraco | Alto/Extremo | Controle inadequado. Exame pode confirmar consequências da inadequação. | +Testes substantivos | Muito alta |
| Crítico | Mediano | Alto | Efetividade pode ser testada; confirmar consequências de funcionamento não ideal. | Testes substantivos/Testes de Controles | Muito alta |
| Crítico | Satisfatório | Médio/Alto | Adequado na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Alta |
| Crítico | Forte | Médio | Forte na avaliação preliminar; testar aplicação/efetividade. | Testes substantivos/Testes de Controles | Alta |

Implementar como objeto de lookup: `tabelaCombinada["{inerente}|{controle}"] = { residual, sintese, teste, prioridade }`.

---

## 8. Regras de dinamização (adicionar/remover + renumeração)

Blocos dinâmicos confirmados e suas regras:

| Bloco | Inicia com | Mínimo | Renumeração |
|---|---|---|---|
| **Riscos** | 3 | 1 | R1, R2, R3… (sequencial; ao remover, renumera tudo e propaga às causas/consequências/matrizes) |
| **Causas** (por risco) | 2 | 1 | Cs {risco}.{seq} |
| **Consequências** (por risco) | 2 | 1 | Cq {risco}.{seq} |
| **Objetivos do Trabalho** | 1 (sugерir 1–4) | 1 | Objetivo 1, 2, 3… |
| **Subquestões + Programa de Trabalho** (por risco em escopo) | 1 | 1 | Subquestão {risco}.{seq} e PT{risco}.{seq} |

Regras gerais:
- Cada item dinâmico tem `id` estável internamente; o **rótulo numérico (ref)** é recalculado a cada inserção/remoção.
- Botões claros de **"+ adicionar"** e **"× remover"** por item.
- Ao remover um risco, remover/renumerar em cascata suas causas, consequências, linha na Matriz de Riscos, subquestões no Planejamento e linhas nos Achados — **sem quebrar referências**.
- Confirmar remoção quando houver conteúdo preenchido (evitar perda acidental).

---

## 9. Fluxo de escopo enforçado (grafo de dependências)

```
Entendimento (Unidade, Base, Objetivos)
   │  (propaga Unidade/Base para todas as abas; Objetivos alimentam dropdown de Objetivo)
   ▼
Identificação e Análise (riscos + causas + consequências + fonte do risco)
   │  (texto do risco, causas e consequências fluem adiante)
   ▼
Matriz de Riscos e Controles (P, I, controle → cálculos → Conclusão do Coordenador)
   │  *** FILTRO ***  apenas riscos com Conclusão = "Escopo"
   ▼
Matriz de Planejamento (somente riscos em escopo → subquestões + PT)
   │  (apenas subquestões planejadas)
   ▼
Matriz de Achados  /  Matriz de Referência  (geradas das subquestões; sem #REF!)
```

**Regra confirmada:** o filtro de escopo é **obrigatório**. Riscos marcados como "Não será avaliado"
não aparecem no Planejamento; subquestões inexistentes não aparecem nos Achados. É isso que elimina
os `#REF!` do template e dá sentido ao encadeamento.

---

## 10. Override de cálculos + justificativa
Já descrito em §6.3. Resumo: colunas calculadas (Classificação Inerente, Classificação Residual,
Teste Recomendado, Prioridade) aceitam override manual; ao sobrepor → **campo de justificativa
obrigatório** + marca visual "ajustado pelo auditor" + valor sugerido permanece visível.

---

## 11. Persistência e exportação (confirmado)

1. **Salvar/retomar auditoria como arquivo JSON:** botão "Baixar auditoria" (serializa `state` → `.json`) e "Abrir auditoria" (lê `.json` → repopula tudo). É a forma confiável de guardar dados confidenciais como arquivo.
2. **Salvar automático no navegador (localStorage):** autosave em segundo plano, com indicador de "última gravação" e botão "Nova auditoria" (limpa o estado com confirmação).
   - ⚠️ Não funciona dentro de iframes isolados; funciona normalmente com o arquivo aberto localmente ou no GitHub Pages.
3. **Exportar relatório (PDF/Word/Excel):**
   - Visão de impressão otimizada (`@media print`) para "Salvar como PDF" pelo navegador.
   - Download em **Word** (gerar `.doc` via HTML com cabeçalho Word, ou `.docx` se preferir). Deve conter, em layout institucional, todos os módulos preenchidos (Entendimento, Riscos, Matriz de Riscos com classificações, Planejamento, Achados).
   - Download em **Excel** (gerar `.xlsx` via HTML). Deve conter, em layout institucional, todos os módulos preenchidos (Entendimento, Riscos, Matriz de Riscos com classificações, Planejamento, Achados), buscar reproduzir o arquivo 'plano_cage.xlsx'.


---

## 12. Mapa de Calor — valores e correção

Grade 5×5. Pesos (do template):
- **Impacto (linhas):** Crítico=10, Alto=8, Moderado=5, Baixo=3, Irrelevante=1.
- **Probabilidade (colunas):** Raro=1, Improvável=3, Possível=5, Provável=8, Esperado=10.
- **Célula = peso_impacto × peso_probabilidade.**

> **Correção de bug do template:** no Excel original, as linhas "Moderado/Baixo/Irrelevante" usavam
> por engano o peso da linha de cima (referências absolutas erradas). Usar os pesos corretos acima.

Grade correta (Impacto ↓ / Probabilidade →):

| | Raro (1) | Improvável (3) | Possível (5) | Provável (8) | Esperado (10) |
|---|---|---|---|---|---|
| **Crítico (10)** | 10 | 30 | 50 | 80 | 100 |
| **Alto (8)** | 8 | 24 | 40 | 64 | 80 |
| **Moderado (5)** | 5 | 15 | 25 | 40 | 50 |
| **Baixo (3)** | 3 | 9 | 15 | 24 | 30 |
| **Irrelevante (1)** | 1 | 3 | 5 | 8 | 10 |

Colorir as células pela escala de calor (§3) e **destacar a célula de cada risco** conforme (Impacto, Probabilidade) escolhidos. Observação: este mapa é ilustrativo (escala 1/3/5/8/10); a **classificação oficial** do risco usa P×I com escala 1–5 e as faixas do §7.4.

---

## 13. Catálogo de Vulnerabilidades (fonte da sugestão de causas)

Estrutura: **Fontes Internas** e **Fontes Externas**, cada uma com categorias e itens. Usar para o seletor
"Fonte do Risco" e para pré-preencher causas.

### Fontes Internas
- **Pessoas:** Alta rotatividade; Descumprimento de norma interna; Descumprimento de norma legal; Desmotivadas; Desvios éticos; Falha intencional; Número insuficiente; Perfil inadequado; Sem capacitação.
- **Processos:** Deficiência em gerenciamento de contrato; Falha na concepção do processo (falha de desenho); Falha na gestão e fiscalização de contratos e convênios; Falha nos processos de avaliação de proponentes; Falha operacional / erro de execução; Falta de aprovação ou homologação competente; Falta ou deficiência de procedimentos de análise/conciliação/conferência/revisão; Falta ou deficiência de procedimentos de inventário; Falta ou falha de política ou procedimentos formais; Falta ou falha de procedimento de monitoramento; Falta ou insuficiência de documentação de suporte; Sem manuais ou instruções formalizadas; Sem segregação de funções; Sem transparência.
- **Sistemas:** Baixo grau de automação; Falha nos procedimentos de teste/homologação de sistemas; Falta ou ineficiência de sistema informatizado operacional ou de controle; Inexistência de controles de acesso lógico/backups; Obsoletos; Sem integração com outros sistemas; Sem manuais de operação.
- **Infraestrutura Física:** Falha no controle de acesso físico; Falha ou deficiência na localização da infraestrutura; Falha ou deficiência nas instalações; Inexistência de controles de acesso físico; Instalações ou leiaute inadequados.
- **Tecnologia:** Controles insuficientes sobre a transferência de dados; Falha ou deficiência nos dispositivos de backup; Falta de investimento em TI; Falta ou falha de integração entre sistemas; Processo produtivo sem proteção contra espionagem; Técnica ultrapassada/produto obsoleto; Tecnologia sem proteção de patentes.
- **Governança:** Centralização ou descentralização excessiva de responsabilidades; Competências e responsabilidades não identificadas ou desrespeitadas; Deficiência em gerenciamento de contrato; Deficiência na estrutura de controles internos; Deficiência nos fluxos de informação e comunicação; Delegações exorbitantes; Falta de definição de estratégia de controle para avaliar/direcionar/monitorar; Falta de formalização de instruções; Falta de rodízio de pessoal; Pressão competitiva; Produção/disponibilização de informações de apoio à decisão incompletas.
- **Planejamento:** Ausência de planejamento; Planejamento elaborado sem embasamento técnico; Planejamento em desacordo com a realidade; Planejamento em desacordo com as normas vigentes; Planejamento com objetivos e estratégias inadequados.

### Fontes Externas
- **Ambientais:** Epidemia; Incêndio; Inundação; Mudança climática brusca.
- **Econômicas:** Contingenciamento; Crise de credibilidade; Elevação ou redução da carga tributária; Oscilações de juros, câmbio e preços; Queda de arrecadação.
- **Legais/jurídicas:** Ações judiciais; Alterações na jurisprudência de tribunais; Novas leis e normas reguladoras; Novos regulamentos.

---

## 14. Listas (dropdowns travados — sem digitação livre)

**Regra confirmada:** Unidade Auditada e responsáveis são **listas travadas**; o usuário não digita
valor fora da lista. Se faltar algo, revisamos a lista (não liberar campo livre).

Enums fixos (hardcode):
- **Probabilidade:** Raro, Improvável, Possível, Provável, Esperado.
- **Impacto:** Irrelevante, Baixo, Moderado, Alto, Crítico.
- **Avaliação Preliminar do Controle:** Forte, Satisfatório, Mediano, Fraco, Inexistente.
- **Conclusão do Coordenador (escopo):** Escopo; Não será avaliado.
- **Conclusão da avaliação:** Satisfatório; Insatisfatório; Inconclusivo; Não Aplicável.
- **Status da Execução:** Não Iniciado; Em execução; Concluído.

Listas longas (extrair da aba `Listas` do `plano_cage.xlsx` e embutir como arrays):
- **Unidades Auditadas** (≈66 órgãos do Estado do RS — AGERGS, BADESUL, BANRISUL, Brigada Militar, BRDE, CADIP, CEASA, CRM, DAER, DETRAN, DPE, EGR, FADERS, FAPERGS, FASE, FEPAM, FGTAS, FPERGS, IPE Prev, IPE Saúde, IRGA, …).
- **Coordenadores**, **Supervisores**, **Auditores** (nomes das respectivas colunas da aba `Listas`).

Datas: usar **date picker** (input `type="date"`), exibindo no formato dd/mm/aaaa.

---

## 15. Correções a fazer em relação ao template original
1. **Faixas de classificação inerente contíguas** (1–5 / 6–10 / 11–15 / 16–20 / 21–25) — eliminar as lacunas de 11 e 21–24.
2. **Matriz de Achados e Matriz de Referência:** religar as referências (hoje `#REF!`) ao fluxo de escopo (§9).
3. **Mapa de Calor:** corrigir os pesos das linhas Moderado/Baixo/Irrelevante (§12).

---

## 16. Checklist de aceitação
- [ ] Arquivo único HTML, abre offline, sem nenhuma requisição externa.
- [ ] Logo CAGE embutida (base64) e título "CAGE/RS – Plano de Auditoria".
- [ ] Paleta navy/teal + escala de calor fiéis à planilha.
- [ ] Todos os campos do template presentes (nada removido), com ajuda contextual (Orientações).
- [ ] Riscos dinâmicos (inicia 3), com renumeração R1, R2…; causas/consequências dinâmicas (inicia 2 cada) com Cs/Cq renumerados; objetivos e subquestões/PT dinâmicos.
- [ ] Fonte do Risco sugere causas do catálogo; causa/consequência permanecem editáveis.
- [ ] Probabilidade/Impacto/Controle como dropdowns; P, I, índice, classificações, situação do controle, risco residual, síntese, teste e prioridade **calculados ao vivo** conforme §7.
- [ ] Override manual das colunas calculadas abre **justificativa obrigatória**.
- [ ] Filtro de escopo obrigatório: só "Escopo" → Planejamento → Achados; sem `#REF!`.
- [ ] Mapa de Calor 5×5 interativo plotando os riscos (pesos corrigidos).
- [ ] Salvar/abrir JSON; autosave em localStorage com indicador; exportar PDF (print), Word e Excel.
- [ ] Unidade e responsáveis travados (sem entrada livre); datas via date picker.

---

