# Sistema de Monitoramento Estratégico da SED Joinville

Sistema de monitoramento de metas, OKRs e indicadores do Plano Estratégico Institucional (PEI) 2025-2029 da Secretaria Municipal de Educação de Joinville/SC.

Esta pasta é uma cópia demonstrativa do código, mantida no portfólio. Não contém IDs de planilha, chaves nem dados de usuários reais: os usuários e os responsáveis de `PopularTeste.js` são fictícios.

## Tecnologias

- Google Apps Script
- Google Sheets (banco de dados)
- HTML5 / CSS3 / JavaScript
- Chart.js / D3.js

## Estrutura

- **Code.js**: roteamento, configuração e lógica principal
- **DashboardService.js**: agregação de dados para dashboards
- **DataService.js**: operações de dados
- **Auth.js**: autenticação e perfis (GERENCIA, PLANEJAMENTO, SECRETARIO)
- **App.html** / **Login.html**: interface web

## Configuração

Os valores abaixo são lidos de Propriedades do script (Configurações do projeto > Propriedades do script) e não ficam no código:

- `SPREADSHEET_ID`: planilha usada como banco de dados
- `SPREADSHEET_2026_ID`: planilha de acompanhamento 2026
- `API_KEY`: chave exigida pelo `doPost` de `ApiService.js`
- `SENHA_PROVISORIA`: senha provisória aplicada na criação e no reset de usuários

Nesta cópia a senha é comparada em texto simples (`Auth.js`). Em produção ela deve ser guardada como hash (SHA-256 com salt).

## Funcionalidades

- Acompanhamento de Objetivos Estratégicos (OE), Resultados, OKRs e Atividades
- Indicadores por eixo (Alunos, Professores, Gestão Escolar, Capacidade Institucional)
- Importação de dados da planilha de acompanhamento 2026
- Dashboards com métricas de execução e atingimento de metas
