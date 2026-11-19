# Viabilidade de Projetos

App web para explorar a viabilidade de um projeto de investimento a partir do modelo financeiro em Excel.

A app começa vazia: não tem parâmetros nem números definidos. Quando importas um `.xlsx`, ela:

- lê os parâmetros e os resultados do ficheiro;
- recalcula as fórmulas do próprio Excel no browser, sem servidor e sem enviar o ficheiro para lado nenhum;
- cria os ecrãs de decisão, sensibilidade, cenários e superfícies.

O Excel continua a ser a única fonte de verdade: a app não tem nenhuma conta programada.

## O que a app faz depois de importar

**Ecrã principal (Modelo)**

- **Topo:** interruptor **VAL | TIR**. Muda o critério em todo o ecrã.
- **Meio:** o modelo. Mostra o valor atual, o veredito e quatro vistas:
  - **Superfície:** z = f(x, y), com a fronteira, o plano tangente em P e as derivadas parciais. Arrasta para rodar.
  - **Mapa:** a mesma superfície vista de cima. Toca para mover P.
  - **Perfil:** o critério em função de um parâmetro, com o valor crítico.
  - **Tempo:** o critério em função do horizonte, uma curva por tratamento do valor final.
- **Fundo:** as barras dos parâmetros, filtráveis por grupo. A zona vermelha é onde o VAL fica negativo. ▶ varre o intervalo.

A barra em que tocas passa a ser o eixo x do modelo, e a anterior passa a ser o eixo y. Assim, o gráfico mostra sempre aquilo em que estás a mexer.

**Separadores no fundo**

| Separador | Conteúdo | Conceitos |
|---|---|---|
| **Modelo** | O ecrã acima. | Plano tangente como sensibilidade linear; TIR = taxa ⇔ VAL = 0 (HO III, slides 21 a 23) |
| **Sensibilidade** | Tornado (±10% ou ±20%) e valores críticos com margem de segurança. | HO VI, p. 182 a 187 |
| **Cenários** | Cenários da folha Cenarios com probabilidades ajustáveis, E[X], σ e P(< 0). «Aplicar às barras» leva um cenário para o modelo. | HO VI, p. 188 a 191 |
| **Cálculos** | Decisão, leitura do modelo (derivadas, valor crítico linear e exato, horizonte mínimo), rastreio de fórmulas e séries. | — |
| **Mais** | Importar outro Excel, exportar o Excel com os valores escolhidos, repor, verificação das fórmulas e avisos. | — |

No computador, o modelo fica à esquerda e as barras à direita.

**Exportar Excel com estes valores** devolve o mesmo ficheiro com os novos valores na coluna Base. Os resultados vêm já recalculados.

## Privacidade: começa sempre do zero

- A app não tem contas, servidor nem base de dados.
- Não usa cookies, localStorage nem IndexedDB: nada fica guardado no browser.
- O Excel é lido no próprio browser e nunca sai do computador ou do telemóvel de quem o importa.
- Ao recarregar, fechar a página ou carregar em **Mais → Fechar ficheiro e limpar tudo**, a app volta ao ecrã vazio.
- Quem abrir o link a seguir não vê nada do que outra pessoa fez.
- O repositório só tem o código e um exemplo de formato com os dados públicos do Handout III. Os modelos de cada projeto ficam com quem os fez.

## Versão com um modelo embutido

Para publicar a app já carregada com um projeto, define `window.VP_EMBED` antes dos scripts. Usa o `.xlsx` em base64 e, opcionalmente, `window.VP_EMBED_NAME`. Ao abrir, a app importa esse ficheiro.


## Como preparar o Excel

### Folha `Parametros` (obrigatória)

Uma linha por parâmetro, com estas colunas no cabeçalho (a ordem não importa):

| Coluna | Para que serve |
|---|---|
| **ID** | Identificador curto, sem espaços (por exemplo, `P_DOM`). |
| **Nome** | Texto que aparece na app. |
| **Grupo** | Agrupa as barras (Mercado, Custos, Investimento, …). |
| **Base** | **O input.** As fórmulas do modelo têm de apontar para esta célula. Escreve um número, não uma fórmula. |
| **Mín / Máx / Passo** | Intervalo da barra. Sem Mín e Máx válidos, o parâmetro fica fixo. |
| **Unidade** | `€`, `%`, `anos`, `€/t`… As percentagens guardam-se como fração (0,21 com unidade `%`). |
| **Tipo** | `Controlável`, `Mercado` ou `Analista`. Os controláveis tornam-se condições; os de mercado, riscos a acompanhar. |
| **Fonte / justificação** | Aparece por baixo da barra quando lhe tocas. |
| **Conceito** | Referência ao handout ou à teoria. |
| **Papel** (opcional) | `horizonte` para o número de anos (ativa o fator tempo); `opcoes` para escolhas discretas, com a Unidade no formato `1=Venda do equipamento; 2=Perpetuidade`. |

### Folha `Resultados` (obrigatória)

Colunas **ID · Nome · Valor · Formato · Papel**.

- **Valor** é uma fórmula que aponta para o modelo (por exemplo, `=SUM(Modelo!B18:Q18)`).
- **Formato**: `eur`, `pct`, `anos`, `num` ou `bool`.
- **Papel**:
  - `principal`: o critério de decisão, normalmente o VAL. Tem de existir um.
  - `tir`: ativa a superfície da TIR.
  - `taxa`: a taxa de atualização, comparada com a TIR.
  - `kpi`: aparece em Cálculos e nos cenários.
  - `restricao`: uma condição VERDADEIRO/FALSO, por exemplo «biomassa dentro do máximo contratável».

### Folha `Cenarios` (opcional)

- Coluna **ID** com os IDs dos parâmetros e uma coluna por cenário, com valores absolutos.
- Linhas especiais: `Descrição` e `Probabilidade` (frações que somam 1).

### Folha `Series` (opcional)

- Linha 1: rótulos dos períodos.
- Cada linha seguinte: nome na coluna A e valores ao lado (podem ser fórmulas).

### Regras para as fórmulas

- **Funções suportadas:** ABS, AND, AVERAGE, CHOOSE, CONCATENATE, COUNT, COUNTIF, EXP, IF, IFERROR, INDEX, INT, IRR, ISBLANK, ISERROR, ISNUMBER, LN, LOG, LOG10, MATCH, MAX, MIN, MOD, NOT, NPV, OR, PMT, POWER, PRODUCT, PV, ROUND, ROUNDDOWN, ROUNDUP, SIGN, SQRT, SUM, SUMIF, SUMPRODUCT, VLOOKUP, TRUE, FALSE.
  - No Excel em português são, por exemplo, SOMA, SE, SE.ERRO, TIR, VAL, PGTO, ÍNDICE, CORRESP, PROCV e ARRED. O ficheiro guarda-as em inglês, por isso funcionam na mesma.
- **Evitar:** tabelas de dados, DESLOCAMENTO, INDIRETO, fórmulas matriciais, macros e ligações a outros ficheiros. A análise de sensibilidade e o Atingir Objetivo são feitos pela app.
- **VAL com fatores explícitos:** prefere CF × 1/(1 + r)^t somado ao VAL() do Excel, que assume o primeiro fluxo em t = 1 (HO III, slide 30).
- **Abrir o ficheiro guardado no Excel ou no LibreOffice antes de importar.** A verificação compara com os valores que o Excel guardou.

## Exemplo de formato

`exemplos/Lavandaria_HO_III.xlsx` é o caso da Lavandaria do Handout III, com horizonte variável e duas abordagens para o valor final. Ao importar dá:

- VAL de 57 791,71 €
- TIR de 27,89%
- recuperação atualizada de 3,35 anos
- IRP de 1,58

São os valores do handout.

## Publicar no GitHub Pages

1. Cria um repositório (por exemplo, `viabilidade-de-projetos`) e envia estes ficheiros para a raiz.
2. Em **Settings → Pages**, escolhe **Deploy from a branch**, ramo `main`, pasta `/ (root)`.
3. Ao fim de um minuto, a app fica em `https://<utilizador>.github.io/viabilidade-de-projetos/`.

Não há passo de compilação nem dependências: é HTML, CSS e JavaScript. Só a fonte vem do Google Fonts; sem ela, o browser usa a fonte do sistema.

## Estrutura

```
index.html            interface
css/app.css           estilos (tema claro e escuro)
js/formula.js         tokenizador e parser de fórmulas do Excel
js/engine.js          livro em memória e avaliação das fórmulas
js/xlsx.js            leitura e escrita de .xlsx (zip + XML) sem bibliotecas
js/contract.js        leitura das folhas Parametros, Resultados, Cenarios e Series
js/app.js             ecrãs, gráficos e interação
exemplos/             Excel de exemplo (caso público do Handout III)
```

## Limitações

- **Tamanho do modelo:** o motor cobre o subconjunto do Excel usado em modelos de avaliação de projetos. A Verificação diz se o teu ficheiro sai do subconjunto. Em modelos muito grandes, as grelhas da superfície ficam menos densas para manter a app fluida.
- **Exportação:** o ficheiro exportado guarda os resultados recalculados e pede ao Excel para recalcular ao abrir.
