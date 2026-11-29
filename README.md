# Portfólio — Matheus Bianco

Site do portfólio profissional: dados, sistemas e análises de políticas públicas para secretarias de educação e organismos internacionais.

🔗 **Acesse:** https://matheus-bianco.github.io/portfolio/

## O que tem no site

- **Início** — apresentação, escopo das soluções em operação (escolas, matrículas, painéis públicos no ar) e projetos em destaque.
- **Sobre** — atuação atual (UNESCO/SEDUC-RS, BID/SED Joinville, FGV/SEED Sergipe), experiência anterior, formação e perguntas frequentes sobre arquitetura, tratamento de dados de estudantes e uso de IA no setor público.
- **Competências** — stack e métodos de trabalho.
- **Projetos** — 17 fichas de projeto (`projects/project1.html` … `project17.html`): painéis públicos, sistemas internos de secretaria e análises.
- **Contato** — LinkedIn, GitHub e e-mail.
- **Relatório em PDF** — `portfolio-report.html` é a versão impressa do portfólio, gerada com `npm run generate-pdf`.

## Stack

HTML5, CSS3 (Flexbox/Grid) e JavaScript puro, sem framework, para máxima portabilidade. Fontes Google (Inter, Source Sans 3) e Font Awesome. Dados estruturados `schema.org/Person` e `sitemap.xml` para indexação.

## Estrutura

```text
./
├── index.html, about.html, skills.html, projects.html, contact.html, 404.html
├── projects/                 # Fichas individuais de cada projeto
├── assets/
│   ├── css/, js/, images/    # Estilos, scripts e imagens do site
│   ├── files/                # CV em PDF
│   └── visualizations/       # Gráficos e mapas incorporados nas fichas
├── sistema-planejamento-jvl/ # Cópia demonstrativa (Google Apps Script) do Sistema de Monitoramento Estratégico da SED Joinville, sem IDs, chaves ou dados reais
├── scripts/                  # resize-images.js e generate-pdf-report.js (Node)
├── portfolio-report.html     # Fonte do relatório em PDF
├── INSTRUCOES_IMAGENS.md     # Como adicionar fotos e arquivos
└── sitemap.xml, favicon.svg, .nojekyll
```

## Scripts

```bash
npm install
npm run resize-images   # redimensiona as imagens em assets/images para o padrão do site
npm run generate-pdf    # gera o relatório em PDF a partir de portfolio-report.html (Puppeteer)
```

## Publicação

GitHub Pages servindo a raiz da branch `main`. Qualquer push publica o site.

---

© Matheus Ibelli Bianco · [LinkedIn](https://www.linkedin.com/in/matheus-ibelli-bianco-505155220/) · [GitHub](https://github.com/Matheus-Bianco)
