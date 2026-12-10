# Simulador de Investimentos em Fundos Imobiliários (FIIs) no Excel

Ferramenta desenvolvida no Microsoft Excel com visual de aplicativo para simular o acúmulo de patrimônio e a geração de dividendos mensais em Fundos Imobiliários (FIIs). O painel permite testar aportes, prazos e taxas de rendimento, projetar cenários de 2 a 30 anos e distribuir automaticamente o aporte mensal entre seis categorias de fundos conforme o perfil de investidor selecionado.

---

## 1. Perguntas de Negócio Respondidas e Onde Cada Resposta Aparece

Na aba principal (`Simulador`), o bloco **1. Parâmetros da Simulação (5 Perguntas)** (`B6:E11`) organiza as entradas do usuário (células brancas editáveis) e as respostas calculadas (células cinzas protegidas):

| Pergunta de Negócio | Onde Aparece (`Simulador`) | Intervalo Nomeado | Tipo / Preenchimento |
| :--- | :---: | :---: | :--- |
| **Quanto investir por mês?** | Célula `D7` | `aporte` | Entrada editável (ex.: `R$ 1.200,00`) |
| **Por quantos anos?** | Célula `D8` | `prazo_anos` | Entrada editável (ex.: `15 anos`) |
| **Qual a taxa de rendimento mensal?** | Célula `D9` | `taxa_mensal` | Entrada editável (ex.: `0,85%`) |
| **Quanto de patrimônio vai acumular?** | Célula `D10` | `patrimonio_final` | Resposta calculada automaticamente |
| **Quanto vai receber de dividendos por mês?** | Célula `D11` | `dividendos_mensais` | Resposta calculada automaticamente |

Além desse painel principal:
* **Cenários de 2 a 30 anos (`B20:F28`):** mostra a evolução do total investido, do patrimônio acumulado e dos dividendos mensais nos horizontes de **2, 5, 10, 15, 20, 25 e 30 anos**.
* **Simulação comparativa com 30% do salário (`B13:E18`):** calcula a sugestão de aporte baseada em um salário fictício de referência (`D14`) e exibe o patrimônio e os dividendos mensais correspondentes (`D17` e `D18`).
* **Alocação por perfil (`G6:M15`):** exibe quanto investir por mês em cada um dos 6 tipos de FII conforme o perfil escolhido na lista suspensa (`I7`).

---

## 2. Como `VF` e `PROCV` Entram nos Cálculos

### Função `VF` (Valor Futuro) — Patrimônio Acumulado e Dividendos
A função `VF` calcula o montante acumulado com juros compostos a partir de aportes mensais constantes e reinvestimento integral dos dividendos:

```excel
=VF(taxa_mensal; prazo_anos * 12; -aporte)
