# Lex Societário 360º — Corporate OS

Plataforma societária funcional da LBCA construída a partir do protótipo e dos relatórios anexados. A aplicação implementa a jornada operacional completa em 15 módulos: visão executiva, cadastro/QSA, linha do tempo, obrigações, estúdio de atos, livros, inscrições e licenças, Junta Comercial, due diligence, filiais, e-BEF, tarefas, cofre, Hub/LGPD e BI/auditoria.

## Executar

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

A primeira execução cria `lex360.db` e uma sociedade demonstrativa. Todas as inclusões e alterações registram trilha de auditoria.

## O que está implementado

- Cadastro mestre de sociedades e QSA.
- Agenda de obrigações com classificação de risco por vencimento.
- Linha do tempo consolidada e registros da Junta Comercial.
- Estúdio de atos com emissão de PDF e DOCX, SHA-256 e registro no cofre.
- Livros societários plenos ou em branco e termo de abertura demonstrativo.
- Licenças, filiais, tarefas e fluxo paralegal.
- Due diligence com separação obrigatória entre sugestão de IA e decisão humana.
- Cadeia e-BEF, Hub de oportunidades, controles LGPD e auditoria.
- Identidade visual baseada nas cores institucionais LBCA.

## Decisões de reengenharia

O protótipo anterior cumpriu a função de descoberta, mas não deve ser levado diretamente à produção. Foram abandonadas como arquitetura final: persistência em `localStorage`/IndexedDB, processamento pesado no navegador, chaves de IA no front-end, geração oficial de PDF exclusivamente client-side e crescimento por enxertos sucessivos em um único HTML.

A versão deste repositório é um **MVP funcional executável**. A arquitetura de produção recomendada é:

1. Front-end web desacoplado e API stateless.
2. PostgreSQL multi-tenant com Row-Level Security.
3. Object storage privado para documentos e URLs temporárias.
4. Filas assíncronas para OCR, extração e RAG.
5. Gateway server-side de IA, não retenção e revisão humana obrigatória.
6. Gotenberg/Chromium para renderização determinística, PDF/A e controle de laudas.
7. Assinatura PAdES/ICP-Brasil, carimbo do tempo e validação LTV.
8. Observabilidade, backup, disaster recovery e testes de segurança.

## Critérios de produção documental

A emissão oficial deve validar: A4 e margens; cabeçalho/rodapé sem sobreposição; numeração; tabelas e assinaturas indivisíveis; termos em páginas próprias; fontes incorporadas; PDF/A; tamanho de arquivo; checksum; versionamento; assinatura; visualização e impressão em Chrome, Edge e leitores PDF independentes.

## Estratégia de implantação

- **Onda 1:** cadastro, agenda, tarefas, cofre e auditoria.
- **Onda 2:** estúdio de atos, templates jurídicos e emissão controlada.
- **Onda 3:** livros digitais e assinatura.
- **Onda 4:** DD, e-BEF, RAG e integrações externas.

## Limites atuais

Este MVP usa SQLite e ReportLab para demonstrar fluxos end-to-end. Não representa certificação DREI/Junta, integração oficial com Receita/Juntas, autenticação corporativa ou assinatura ICP-Brasil. Esses itens exigem ambiente, credenciais, homologação e testes regulatórios próprios.
