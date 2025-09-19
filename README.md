# Midrah Helpdesk Analytics

Aplicação web interativa desenvolvida em Dash para análise dos tickets de Helpdesk da Midrah. Permite o upload de arquivos Excel, cruzamento automático com a aba **Executivos** e entrega de indicadores, gráficos e relatórios exportáveis.

## Requisitos

```bash
pip install -r requirements.txt
```

## Executando localmente

```bash
python app.py
```

A aplicação estará disponível em `http://127.0.0.1:8050`.

## Funcionalidades principais

- Upload de planilha Excel com dados de tickets e aba de executivos.
- Painel completo de filtros por período, equipe, responsável, status e causa raiz.
- Indicadores com total de tickets, TMA, tempo aguardando e concluídos.
- Visualizações (barras, pizza, heatmap) e tabelas dinâmicas com hierarquia e cruzamentos.
- Insights automáticos, destaques e resumo pronto para envio por WhatsApp.
- Exportação dos dados filtrados em PDF e Excel.
- Design responsivo, com paleta da Midrah (#1d3557) e fonte Montserrat.
