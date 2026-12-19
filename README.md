# Distribuição automática de demandas

Fluxo em nuvem que lê um relatório diário em Excel, filtra as demandas válidas e distribui cada uma para o analista certo.

> **Todos os dados deste repositório são fictícios.** Esta é uma versão de demonstração: nomes, números, datas e analistas foram inventados.

**Tecnologias:** Power Automate · Office Scripts (TypeScript) · Excel Online · Teams

## O problema

Todos os dias, o relatório era tratado à mão: filtrar linhas, calcular dias úteis, conferir o que já tinha responsável e dividir o restante entre os analistas.

## A solução

```mermaid
flowchart TD
    A[Relatório salvo na pasta] --> B[Filtra demandas válidas e calcula dias úteis]
    B --> C{Já está na base?}
    C -- Sim --> D[Mantém o analista atual]
    C -- Não --> E{Volume dentro do esperado?}
    E -- Não --> F[Para sem gravar e informa o motivo]
    E -- Sim --> G[Aplica as regras de distribuição]
    G --> H[Grava na base]
    H --> I[Envia resumo no Teams]
```

### Regras, em ordem

| Regra | Quem recebe | Acima do limite |
|---|---|---|
| 1. Região RJ | Analistas A e B, metade para cada | Grupo geral |
| 2. Interior de SP / ABC | Analista C | 5 mais novas para o Analista D |
| 3. Cirurgia eletiva / Fidelização | Analista E | 5 mais novas para o Analista F |
| 4. Cobrança / Reembolso | Analista F | 5 mais novas para o Analista E |
| 5. Consulta | Analista G (até 5) e H (até 3) | Grupo geral |
| 6. Geral | Analistas I, J, K e L, por igual | Distribuição manual |

### Travas de segurança

- Ninguém recebe mais de 10 demandas no dia.
- Uma demanda que já está na base não é distribuída de novo.
- Se não houver demandas novas, ou se o volume passar do esperado, o script para antes de gravar.

## Resultado no exemplo

Das 60 linhas do relatório fictício, 44 são distribuídas e 16 ficam de fora: 6 já estavam na base, 4 são sub-demandas, 3 vêm de outra fonte e 3 passaram do prazo.

![Relatório com a situação de cada linha](imagens/relatorio.png)

![Resultado da distribuição](imagens/resultado.png)

## Como testar

1. Baixe [`exemplo/demandas_exemplo.xlsx`](exemplo/demandas_exemplo.xlsx) e abra no Excel Online com uma conta que tenha a guia **Automatizar**.
2. Em **Automatizar > Novo script**, cole [`scripts/distribuirDemandas.ts`](scripts/distribuirDemandas.ts).
3. Execute. A aba `RESULTADO` é recalculada.

O repositório demonstra a etapa de filtro e distribuição. O gatilho da pasta e o aviso no Teams ficam no Power Automate e não estão incluídos.

## Autor

Guilherme Guimarães Damasceno, com apoio do time de dados no projeto original.
