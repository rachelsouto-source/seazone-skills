# Análise Ambiental Comparativa — Trancoso

Skill para análise ambiental de terrenos em Trancoso/BA, com benchmark contra o **Trancoso Spot [1634]** já lançado.

## Arquivos desta skill

| Arquivo | Descrição |
|---|---|
| `SKILL.md` | Definição completa da skill (passos, regras, entregáveis) |
| `gerar_relatorio.js` | Script Node.js que gera o relatório .docx final |
| `outputs/Analise_Ambiental_12049_vs_1634.docx` | Relatório gerado para o Terreno 12049 (Porto Seguro, BA, Trancoso) |

## Como usar

### Para executar a skill em um novo terreno
1. Dê ao Claude o ID do terreno e o link da pasta no Google Drive
2. Referencie este SKILL.md como contexto
3. O Claude seguirá os 5 passos: Levantamento → Comparativo → Análise → Benchmark → Matriz de Riscos

### Para regenerar o relatório .docx

```bash
# Na pasta desta skill:
npm install docx
node gerar_relatorio.js
```

O arquivo gerado aparece em `outputs/`.

## Primeira execução — Terreno 12049

- **Terreno**: ID 12049 — Rua do Telégrafo, 500 — Trancoso, Porto Seguro-BA
- **Área**: 3.214,79 m² | **Valor**: R$ 7.000.000,00
- **Zoneamento**: ZT — Zona de Turismo | **Aprovação**: Hotelaria
- **Recomendação**: **GO COM RESSALVAS** — vegetação nativa predominante (Amescla, Copaíba, Ingá, Juerana, Biriba) com estágio sucessional não confirmado
- **Próximo passo obrigatório**: contratar biólogo habilitado para laudo de campo antes de fechar a compra

### Diferença crítica em relação ao benchmark (Trancoso Spot)

| | Trancoso Spot [1634] | Terreno 12049 |
|---|---|---|
| Vegetação dominante | Mangueira, Jaqueira, Bambú (EXÓTICAS) | Amescla, Copaíba, Biriba (NATIVAS) |
| Estágio sucessional | Inicial — confirmado | Médio/avançado — A CONFIRMAR |
| Licença ambiental | Obtida | Pendente |
| Laudos ambientais | 3 laudos completos | Nenhum |

## Contexto técnico

O levantamento topográfico do terreno (jan/2023) usa o formato `ESPÉCIE + DAP + ALTURA + COPA` nos marcadores de árvores:

```
AMESCLA4062 → Amescla, DAP 40 cm, Altura 6 m, Copa 2 m
COPUBA2053  → Copaíba, DAP 20 cm, Altura 5 m, Copa 3 m
BIRIBA1542  → Biriba,  DAP 15 cm, Altura 4 m, Copa 2 m
```

A presença de Copaíba (indicador de floresta matura) e Amescla como espécie dominante, sem exóticas cultivadas, sugere estágio successional mais avançado que o Trancoso Spot.

---

*Executada em 26/06/2026 por Claude Sonnet 4.6 | Seazone Investimentos*
