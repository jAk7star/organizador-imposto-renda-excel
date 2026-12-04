# Organizador de Dados para Imposto de Renda (IRPF)

Todo começo de ano a rotina se repete: baixar informes de rendimento em vários bancos, procurar notas de corretagem no e-mail, juntar recibos médicos e conferir dados de dependentes antes de abrir o programa da Receita Federal. Quando tudo fica espalhado em PDFs e anotações soltas, é fácil esquecer um saldo ou digitar um CNPJ errado.

Esta planilha centraliza esses dados em um único arquivo de Excel com cara de aplicativo: você preenche seus números apenas nas células brancas de borda azul e o restante se calcula, valida e organiza sozinho.

> **Aviso importante:** todos os dados cadastrais e financeiros preenchidos no arquivo (`Mariana Costa Ferreira`, CPF `123.456.789-09`, saldos, rendimentos e despesas) são **exemplos fictícios** para demonstração. Esta ferramenta tem fins educacionais e de organização pessoal — não substitui as regras oficiais da Receita Federal nem orientação contábil.

---

## Como as 5 abas estão organizadas

1. **`RESUMO`** — Tela inicial com os totais consolidados (patrimônio em 31/12, rendimentos tributáveis, isentos e IRRF retido), contagem de documentos pendentes, gráficos por tipo de instituição e o comparativo automático entre declaração **Simplificada** e **Completa**.
2. **`TITULAR`** — Cadastro pessoal (CPF, título de eleitor, telefone, ocupação, endereço) e tabela de dependentes e despesas dedutíveis, já aplicando os tetos legais (como o limite anual de educação e o valor fixo por dependente).
3. **`INFORMES`** — Controle de contas em bancos e corretoras. Ao escolher a instituição na lista, o tipo e o CNPJ são preenchidos sozinhos, os saldos e impostos são somados e uma lista auxiliar acompanha o nome do PDF de cada informe.
4. **`NOTAS`** — Registro cronológico de notas de corretagem (FIIs, ações, ETFs), notas fiscais de serviço (NFS-e) e aluguéis, com resumo automático da quantidade de lançamentos, taxas e volume líquido por categoria.
5. **`APOIO`** — Base de instituições financeiras ([`dados/bancos_apoio.csv`](dados/bancos_apoio.csv)), listas das caixas de seleção, limites legais do IRPF e guia visual de cores.

---

## O que a planilha faz nos bastidores

### Navegação lateral e links rápidos
Todas as abas trazem o mesmo menu à esquerda para pular direto de uma seção para outra sem depender só das guias inferiores, além de quatro atalhos externos que levam direto para páginas oficiais úteis na época da declaração:
- **Meu Imposto de Renda** (Receita Federal)
- **Portal e-CAC**
- **Consulta Restituição**
- **Tabelas IRPF (Gov.br)**

### Máscaras numéricas sem complicação
Nos campos de **CPF**, **CNPJ**, **CEP**, **Telefone** e **Título de Eleitor**, você digita apenas os números (sem pontos, barras ou traços). A formatação personalizada do Excel exibe a pontuação correta na hora e o campo de CPF bloqueia valores fora da faixa de 11 dígitos.

### Listas suspensas conectadas à base `bancos_apoio`
As 15 instituições financeiras da tabela `APOIO` (baseadas em [`dados/bancos_apoio.csv`](dados/bancos_apoio.csv)) alimentam as listas suspensas das abas `INFORMES` e `NOTAS`. O mesmo vale para ocupação, UF, categorias dedutíveis, categorias de notas e status de conferência (`Conferido`, `Pendente`, `Isento / N/A`).

### Fórmulas que evitam digitação repetida
- **`PROCV` (`VLOOKUP`)**: na aba `INFORMES`, basta escolher o banco na coluna `E` para as colunas `F` e `G` buscarem o tipo de instituição e o CNPJ na tabela de apoio.
- **`SOMASE` (`SUMIF`)**: soma os saldos e rendimentos por tipo de instituição (`Banco Tradicional`, `Banco Digital` e `Corretora`) na aba `RESUMO` e agrupa taxas e volumes por categoria na aba `NOTAS`.
- **`CONT.SE` (`COUNTIF`)**: conta quantos informes ou comprovantes ainda estão marcados como `Pendente` e exibe o alerta logo no topo do painel `RESUMO`.
- **Comparativo Simplificada vs. Completa**: compara o desconto padrão de 20% (limitado ao teto legal) com a soma das despesas dedutíveis apuradas na aba `TITULAR`, apontando qual modelo deixa a base tributável menor.

---

## Intervalos nomeados criados

| Nome | Referência | Para que serve |
|---|---|---|
| `tabela_bancos` | `APOIO!$E$7:$H$21` | Tabela completa usada pelo `PROCV` para buscar tipo e CNPJ |
| `lista_bancos` | `APOIO!$E$7:$E$21` | Alimenta o menu suspenso de bancos e corretoras |
| `categorias_notas` | `APOIO!$K$7:$K$10` | Categorias válidas na aba `NOTAS` |
| `categorias_dedutiveis` | `APOIO!$L$7:$L$11` | Categorias de deduções aceitas na aba `TITULAR` |
| `status_doc` | `APOIO!$M$7:$M$9` | Opções de status (`Conferido`, `Pendente`, `Isento / N/A`) |
| `teto_simplificado` | `APOIO!$M$18` | Limite anual do desconto simplificado de 20% |
| `deducao_dependente` | `APOIO!$M$19` | Valor anual dedutível por dependente |
| `limite_educacao` | `APOIO!$M$20` | Teto anual de dedução com instrução/educação |
| `isencao_anual` | `APOIO!$M$21` | Faixa de referência para isenção anual |
| `total_patrimonio` | `INFORMES!$I$15` | Soma total dos saldos em 31/12 |
| `total_tributavel` | `INFORMES!$J$15` | Soma total dos rendimentos tributáveis |
| `total_isentos` | `INFORMES!$K$15` | Soma total dos rendimentos isentos |
| `total_irrf` | `INFORMES!$L$15` | Soma total do imposto retido na fonte |
| `total_deducoes` | `TITULAR!$J$27` | Total dedutível já respeitando os tetos legais |

---

## Capturas de tela (`/images`)

### 1. Painel Resumo (`RESUMO`)
![Painel Resumo](images/01_painel_resumo.png)

### 2. Dados do Titular e Despesas Dedutíveis (`TITULAR`)
![Cadastro do Titular](images/02_cadastro_titular.png)

### 3. Informes Bancários e Rastreabilidade de PDFs (`INFORMES`)
![Informes Bancários](images/03_informes_bancarios.png)

### 4. Notas de Corretagem e Movimentações (`NOTAS`)
![Notas e Movimentações](images/04_notas_movimentacoes.png)

### 5. Base `bancos_apoio`, Listas e Regras Fiscais (`APOIO`)
![Tabelas de Apoio](images/05_tabelas_apoio.png)

---

## Como usar ou gerar a planilha novamente

1. **Uso direto no Excel:** baixe o arquivo [`organizador_irpf.xlsx`](organizador_irpf.xlsx) e preencha apenas as células brancas com borda azul.
2. **Reproduzir via Python:** caso queira adaptar a estrutura ou gerar uma cópia limpa por código, instale o `openpyxl` e execute:

```bash
pip install openpyxl
python3 gerar_organizador_irpf.py
```
