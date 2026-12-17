# FII Invest – Simulador de Fundos Imobiliários

Planilha em Excel que simula aportes mensais em FIIs (Fundos de Investimento Imobiliário): quanto o patrimônio cresce, quanto ele paga de dividendos e como dividir cada aporte entre os tipos de fundo, de acordo com o perfil do investidor.

📥 **Arquivo:** [`FII_INVEST.xlsx`](FII_INVEST.xlsx)

> Todos os valores do arquivo (salário, aporte, metas e viagem) são **de exemplo**. Os percentuais por perfil são didáticos e **não são recomendação de investimento**.

![Simulador – perfil Moderado](prints/simulador-moderado.png)

---

## Como usar

1. Abra a aba **Simulador**.
2. Preencha os campos **brancos** (aporte, prazo, rentabilidade, salário, dividendos e meta). Os campos **cinza** são calculados pela planilha.
3. Escolha o perfil na lista suspensa **Seu perfil de investidor** (Conservador, Moderado ou Arrojado).
4. Se quiser, clique em **Planejar minhas férias** para ir à segunda aba.

---

## As 5 perguntas que a ferramenta responde

| # | Pergunta | Onde aparece a resposta |
|---|----------|-------------------------|
| 1 | **Quanto vou ter acumulado** investindo X por mês durante N anos? | Aba *Simulador*, bloco **Sua simulação**, célula `C24` (`patrimonio`) |
| 2 | **Quanto vou receber de dividendos por mês** com esse patrimônio? | Aba *Simulador*, bloco **Sua simulação**, célula `C25` (`dividendos`) |
| 3 | **E se eu investir por mais tempo?** (2, 5, 10, 20 e 30 anos) | Aba *Simulador*, tabela **E se eu investir por mais tempo?** (`B28:D33`) e linha azul do gráfico *Como o patrimônio cresce com o tempo* |
| 4 | **E se eu guardar 30% do salário?** | Aba *Simulador*, bloco **Seus dados** (`G24`, aporte sugerido) e tabela **E se eu guardar 30% do salário?** (`F28:H33`), além da linha amarela do gráfico |
| 5 | **Como dividir o aporte de acordo com meu perfil?** | Aba *Simulador*, tabela **Como dividir o aporte** (`B36:D43`) e gráfico de pizza *Como fica a divisão do aporte* |

Além das cinco, a planilha também responde:

- **Quanto preciso ter para viver de renda?** Bloco **Minha meta de renda passiva** (`C51` a `C54`): o patrimônio necessário, quantos anos levo para chegar lá e quanto teria de investir por mês para chegar no prazo.
- **Quanto guardar por mês para viajar sem parcelar?** Aba **Férias**.

---

## Como o `VF` e o `PROCV` entram nos cálculos

> O arquivo foi feito no Excel em português, então as fórmulas aparecem como `VF` e `PROCV`. Internamente o Excel grava `FV` e `VLOOKUP`, e é assim que elas aparecem num Excel em inglês.

### `VF` – Valor Futuro (crescimento do patrimônio)

```excel
=VF(taxa_mensal; anos*12; -aporte)
```

- `taxa_mensal` → quanto a carteira rende por mês (ex.: 0,80%)
- `anos*12` → o prazo é convertido de anos para meses, porque o aporte é mensal
- `-aporte` → entra negativo porque é dinheiro que **sai** do bolso. Assim o resultado sai positivo.

O mesmo `VF` é usado em:

| Onde | Fórmula |
|------|---------|
| Patrimônio acumulado (`C24`) | `=VF(taxa_mensal;anos*12;-aporte)` |
| Tabela "E se eu investir por mais tempo?" | `=VF(taxa_mensal;$B29*12;-aporte)` |
| Tabela "E se eu guardar 30% do salário?" | `=VF(taxa_mensal;$F29*12;-aporte_sugerido)` |
| Projeção ano a ano do gráfico (aba *Apoio*, `L4:M33`) | `=VF(taxa_mensal;K4*12;-aporte)` |
| Férias: quanto terei na data da viagem | `=VF(ferias_taxa;ferias_meses;-ferias_aporte_fixo;-ferias_guardado)` |

Os **dividendos** saem do resultado do VF: `=patrimonio*rendimento_carteira`.

### `PROCV` – busca do percentual de cada tipo de fundo

```excel
=PROCV(perfil&B37; tab_perfis; 4; FALSO)
```

- `perfil&B37` → monta uma **chave** juntando o perfil escolhido com o tipo de fundo (ex.: `ModeradoTijolo - Logística`)
- `tab_perfis` → tabela na aba *Apoio* cuja 1ª coluna tem a mesma chave (`=B4&C4`)
- `4` → devolve a 4ª coluna, o percentual
- `FALSO` → só aceita correspondência exata

Depois, `=C37*aporte` transforma o percentual em reais. Como a chave depende de `perfil`, **trocar o perfil na lista suspensa muda toda a divisão e o gráfico de pizza na hora**.

A aba *Férias* usa a mesma lógica: `=PROCV(ferias_tipo&B18;tab_ferias;4;FALSO)`.

---

## Intervalos nomeados

Criei **24 intervalos nomeados** para as fórmulas ficarem legíveis (`=VF(taxa_mensal;anos*12;-aporte)` em vez de `=VF($C$23;$C$22*12;-$C$21)`).

### Simulador

| Nome | Célula | O que guarda |
|------|--------|--------------|
| `aporte` | `Simulador!C21` | Quanto vou investir por mês |
| `anos` | `Simulador!C22` | Prazo em anos |
| `taxa_mensal` | `Simulador!C23` | Rentabilidade mensal da carteira |
| `patrimonio` | `Simulador!C24` | Patrimônio acumulado (VF) |
| `dividendos` | `Simulador!C25` | Dividendos mensais |
| `salario` | `Simulador!G21` | Salário |
| `rendimento_carteira` | `Simulador!G22` | Dividend yield mensal |
| `perc_sugestao` | `Simulador!G23` | % do salário para investir (30%) |
| `aporte_sugerido` | `Simulador!G24` | `salario*perc_sugestao` |
| `perfil` | `Simulador!G25` | Perfil escolhido na lista |
| `renda_desejada` | `Simulador!C50` | Renda passiva desejada por mês |
| `patrimonio_necessario` | `Simulador!C51` | Patrimônio necessário para essa renda |

### Férias

| Nome | Célula | O que guarda |
|------|--------|--------------|
| `ferias_custo` | `Férias!C7` | Custo total da viagem |
| `ferias_meses` | `Férias!C8` | Meses até a viagem |
| `ferias_guardado` | `Férias!C9` | Quanto já tenho guardado |
| `ferias_taxa` | `Férias!C10` | Rendimento mensal da aplicação |
| `ferias_tipo` | `Férias!C11` | Tipo de viagem (lista) |
| `ferias_aporte` | `Férias!C12` | Quanto preciso guardar por mês (PGTO) |
| `ferias_aporte_fixo` | `Férias!G7` | Valor fixo que consigo guardar |

### Apoio (tabelas e listas)

| Nome | Intervalo | Uso |
|------|-----------|-----|
| `tab_perfis` | `Apoio!A4:D21` | Tabela do PROCV dos perfis (chave, perfil, tipo, %) |
| `lista_perfis` | `Apoio!F4:F6` | Lista suspensa de perfis (validação de dados) |
| `tab_projecao` | `Apoio!K4:O33` | Projeção ano a ano que alimenta o gráfico de linha |
| `tab_ferias` | `Apoio!Q4:T21` | Tabela do PROCV das férias |
| `lista_viagens` | `Apoio!V4:V6` | Lista suspensa de tipos de viagem |

---

## Percentuais de cada perfil

| Tipo de fundo | Conservador | Moderado | Arrojado |
|---------------|:-----------:|:--------:|:--------:|
| Tijolo – Lajes Corporativas | 10% | 20% | 25% |
| Tijolo – Logística | 15% | 20% | 25% |
| Tijolo – Shoppings | 5% | 15% | 20% |
| Papel (Recebíveis/CRI) | 40% | 25% | 15% |
| Híbridos | 15% | 10% | 5% |
| Fundo de Fundos (FoF) | 15% | 10% | 10% |
| **Total** | **100%** | **100%** | **100%** |

**De onde vieram:** são um **exemplo didático** que eu defini. Não são recomendação nem foram copiados de uma carteira real. O critério foi simples:

- **Conservador:** mais peso em **Papel (CRI)**, que paga renda mais previsível e corrigida por indexador, e em **Híbridos/FoF**, que já são diversificados. Pouco em shoppings, que dependem mais do ciclo econômico.
- **Moderado:** equilíbrio entre tijolo (55%) e papel/diversificados (45%).
- **Arrojado:** mais peso em **Tijolo** (70%), que tem maior potencial de valorização dos imóveis, mas também mais oscilação de preço e de vacância.

Os percentuais ficam na aba **Apoio** e podem ser alterados. A coluna **Fecha 100%?** (`=SOMASE(...)`) confere se cada perfil soma 100%.

---

## O que mudei em relação à ferramenta do Expert

1. **Comparativo "E se eu guardar 30% do salário?"**: nova tabela e nova linha no gráfico, usando o aporte sugerido (`salario*perc_sugestao`) lado a lado com o aporte informado.
2. **Meta de renda passiva**: bloco novo que calcula o patrimônio necessário (`renda_desejada/rendimento_carteira`), o tempo para chegar lá com `NPER` (nos dois cenários de aporte) e o aporte necessário para chegar no prazo com `PGTO`, com aviso "Dá tempo!" / "Vai passar dos N anos".
3. **Aba Planejador de Férias**: calcula quanto guardar por mês para pagar a viagem à vista (`PGTO`), quanto terei guardando um valor fixo (`VF`), quantos meses faltam (`NPER`) e a divisão do orçamento por tipo de viagem (Econômica, Conforto, Luxo) com `PROCV`.
4. **Visual**: identidade "FII Invest" com banner, cores azul-marinho e dourado, campos de entrada (brancos) separados dos calculados (cinza), gráfico de pizza da divisão do aporte, gráfico de linha do patrimônio ano a ano e botões de navegação entre as abas.

---

## Evidência: a mesma simulação em perfis diferentes

Mesma simulação nos três casos: **aporte de R$ 800/mês, 10 anos, 0,80% ao mês, dividendos de 0,70% ao mês, salário de R$ 4.500**.

- Patrimônio acumulado: **R$ 160.173,98**
- Dividendos por mês: **R$ 1.121,22**

Só o perfil muda e, com ele, a divisão do aporte. Cada perfil fecha 100% (R$ 800,00):

![Comparativo entre perfis](prints/comparativo-perfis.png)

| Perfil Conservador | Perfil Arrojado |
|---|---|
| ![Conservador](prints/simulador-conservador.png) | ![Arrojado](prints/simulador-arrojado.png) |

### Planejador de Férias

![Férias](prints/ferias.png)

### Aba Apoio (tabelas do PROCV e conferência de 100%)

![Apoio](prints/apoio.png)

---

## Checagem antes de publicar

- [x] A planilha abre sem erro de fórmula (`#N/D`, `#VALOR!`, `#REF!` etc.): verificada com recálculo completo
- [x] Responde às cinco perguntas
- [x] Trocar o perfil muda a divisão do aporte, e cada perfil soma 100%
- [x] Salário e valores são de exemplo

---

**Autor:** Francisco Santos · Projeto de portfólio em Excel (Análise de Dados / BI)
