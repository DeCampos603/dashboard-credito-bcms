# Regras de Negócio — Dashboard de Crédito BCMS (`Dashboard-Credito-BCMS`)

- **Saldo disponível oficial (SIAFI / Tesouro Gerencial):** o saldo disponível de Notas de Crédito (NCs) **NUNCA** deve ser calculado como `(provisão - empenhos emitidos)`, pois concessões sofrem anulações e recolhimentos sem gerar NE (ex.: `2026NC413505` com estorno via `NC415712` e recolhimento residual via `NC416161`). Usar estritamente o campo `cred` registrado no SIAFI/TG.
- **Matching estrito ND + Ação LOA:** células com ND específica (`339030`, `339039`, etc.) não podem agrupar empenhos de outros elementos (salvo elemento genérico `339000`) e devem filtrar rigorosamente pela mesma Ação Orçamentária.
- **Transparência Liquidado e Pago:** todas as visualizações de empenho (modais de NC, Célula, Credor, Processo e relatórios Excel) devem expor obrigatoriamente **Liquidado** e **Pago** do SIAFI.
- **Precisão financeira:** operar em centavos inteiros (`int(round(v * 100))`) ou checar `Math.abs(num) < 0.005`, retornando rigorosamente `R$ 0,00` (proibido `-R$ 0,00`). Recolhimentos negativos `< R$ 1,00` são classificados como `AJUSTE TECNICO DE CENTAVOS`.
- **Google Sheets export (> 9.300 linhas):** usar `?output=csv` em vez de `?output=xlsx` na URL publicada da planilha EMPENHOS (evita erro HTTP 500). No download XLSX, validar assinatura mágica `PK\x03\x04` com fallback para `data/credito_disp_cache.xlsx` e `data/empenhos_cache.xlsx`.
- **UI/UX analítico (IBCS + WCAG AAA):**
  - Widescreen fluido (`max-width: min(98vw, 1860px)`) com cabeçalhos sticky (`top: 0`) e `tabular-nums`.
  - **Drill-down integral** por clique na linha inteira (`role="button"`, `tabindex="0"`, Enter/Space, chevron `›`) — zero botão isolado "Ficha"/"Detalhar" na última coluna.
  - Busca inteligente: concatenar descrição do PI em elementos genéricos e desmarcar automaticamente "Ocultar Zeradas" ao digitar `>= 3` caracteres.
- **Pipeline unificado:** `gerar_dashboard.py` executa ETL → `build_dashboard_v2.build()` → validação via `scripts/pipeline_sentinel.py`.
