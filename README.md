![Banner Simulador de Carteira e FIIs](banner.png)

# 📊 Simulador de Carteira e FIIs — Excel
![Ferramenta](https://img.shields.io/badge/FERRAMENTA-MICROSOFT%20EXCEL-217346?style=flat-square&logo=microsoftexcel&logoColor=white)
![Bootcamp](https://img.shields.io/badge/BOOTCAMP%20DIO-DADOS%20E%20IA%20NA%20PR%C3%81TICA-0E7490?style=flat-square)
![Fórmulas](https://img.shields.io/badge/F%C3%93RMULAS-VF%20%7C%20PROCV-1E3A8A?style=flat-square)
![Domínio](https://img.shields.io/badge/DOM%C3%8DNIO-CARTEIRA%20%26%20FIIS-047857?style=flat-square)
![Finalidade](https://img.shields.io/badge/PORTF%C3%93LIO%20%26%20ESTUDO-4B5563?style=flat-square)

Ferramenta desenvolvida em Microsoft Excel durante o **Bootcamp Reclame Aqui - Dados e IA na Prática** (DIO), sob instrução de **Felipe Aguiar (Felipão)**, projetada com visual de aplicativo para simular aportes mensais, projetar patrimônio acumulado e dividendos ao longo do tempo e distribuir automaticamente o investimento por perfil de risco e segmentos de Fundos Imobiliários (FIIs).

> **Aviso Educacional:** Todos os valores, taxas e percentuais utilizados neste projeto são meramente ilustrativos e têm finalidade exclusivamente didática, não constituindo recomendação de investimento.

---

## 🎯 Perguntas de Negócio Respondidas pela Ferramenta

Na aba principal (`Simulador_investimentos`), a planilha responde de forma visual e automática às seguintes perguntas:

1. **Quanto investir por mês?** — Informado pelo usuário na célula `C8` (ex.: R$ 200,00), com referência à sugestão de 30% do salário calculada na área de *Configurações* (`C5`, `=(C3*30%)`).
2. **Por quantos anos?** — Prazo da simulação informado na célula `C9` (ex.: 5 anos).
3. **Qual a taxa de rendimento mensal?** — Taxa estimada de retorno mensal informada na célula `C10` (ex.: 1,08% a.m.).
4. **Quanto de patrimônio vai acumular?** — Calculado automaticamente na célula `C11` a partir do aporte, prazo e taxa informados.
5. **Quanto vai receber de dividendos por mês?** — Calculado na célula `C12` multiplicando o patrimônio acumulado pelo rendimento mensal da carteira (`=(patrimonio*rendimento_carteira)`).

Além disso, a ferramenta entrega:
- **Projeção de Cenários (`A15:D19`, com cabeçalho em `B14` e `D14`):** Simulação comparativa de patrimônio (`C15:C19`) e dividendos mensais (`D15:D19`) para **2, 5, 10, 20 e 30 anos** (prazos na coluna `A`).
- **Alocação por Perfil de Investidor (`B23:D33`):** Seleção de perfil em `C23`, valor mensal em `C24` (`=C8`), divisão entre 6 segmentos de FIIs (`B27:B32`: *PAPEL, TIJOLO, HÍBRIDO, FOFs, DESENVOLVIMENTO e HOTELARIA*), percentuais em `C27:C32`, valores em reais em `D27:D32` e total em `D33` (`=SOMA(D27:D32)`), acompanhada de gráfico.

---

## ⚙️ Como as Fórmulas e Recursos Funcionam

### 1. Cálculo de Patrimônio Futuro (`VF` / `FV`)
Para descobrir quanto os aportes mensais acumulam ao longo dos anos com juros compostos, foi utilizada a função financeira `VF` (em inglês, `FV`):

- Fórmula na célula `C11`: `=VF(taxa_mensal; qtd_anos*12; aporte*-1)`
- `taxa_mensal`: taxa de retorno mensal.
- `qtd_anos*12`: converte o prazo de anos para meses.
- `aporte*-1`: informa o aporte como saída de caixa (negativo) para que o resultado final seja exibido como valor positivo.
- Nos **Cenários (`C15:C19`)**, a fórmula usa `=VF($C$10;$A15*12;$C$8*-1)` (e nas linhas seguintes até `19`), travando a taxa (`$C$10`) e o aporte (`$C$8`) e referenciando os anos na coluna `A`.

### 2. Busca de Percentuais com Chave Composta (`PROCV` / `VLOOKUP`)
Na aba `Tabela_apoio`, cada combinação de **Perfil + Tipo de FII** gera uma chave única na coluna `B` (`B4:B21`, por meio de `=C4&"-"&D4`, como `Conservador-PAPEL`), com o perfil em `C4:C21`, o tipo de FII em `D4:D21` e o percentual na coluna `E` (`E4:E21`). Na aba `Simulador_investimentos`, a fórmula combina o perfil escolhido em `$C$23` com o segmento da linha (`B27` a `B32`) e busca o percentual na coluna 4 da tabela de apoio:

- Fórmula (ex. na linha 27): `=PROCV($C$23&"-"&B27; Tabela_apoio!$B$3:$E$21; 4; FALSO)`

### 3. Intervalos Nomeados Criados
Para tornar as fórmulas mais legíveis e fáceis de auditar sem depender apenas de coordenadas de células, foram definidos os seguintes nomes na aba `Simulador_investimentos`:
- `salario` (`$C$3`)
- `rendimento_carteira` (`$C$4`)
- `sugestao_investimento` (`$C$5` — rótulo *"Sugestão de Investimento (30%)"*)
- `aporte` (`$C$8`)
- `qtd_anos` (`$C$9`)
- `taxa_mensal` (`$C$10`)
- `patrimonio` (`$C$11`)

---

## 🛠️ Ferramentas e Recursos Aplicados

- **Microsoft Excel** (compatível com Excel Web e Desktop)
- Funções financeiras e de busca (`VF`, `PROCV`, `SOMA`, concatenação com `&`) e referências absolutas/relativas
- Intervalos nomeados, validação de dados e formatação numérica
- Gráficos para visualização da carteira

---

## 👩‍💼 Autoria

![Autoria](https://img.shields.io/badge/AUTORIA-MRCB-0F172A?style=flat-square) — *Análise de Dados & Inteligência de Negócios*
