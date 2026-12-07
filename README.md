# AUDITOR 5x2 - Versao 0.2.2

Aplicativo Streamlit para auditar planilhas de escala 5x2, preservando a planilha original e criando a aba `AUDITORIA - CORRECOES`.

## O que mudou na versao 0.2.2

- Nao exige mais quantidade fixa de linhas, colunas ou blocos semanais.
- Localiza automaticamente a linha de cabecalhos e as colunas de codigo/colaborador.
- Localiza as datas em qualquer coluna da linha de cabecalhos.
- Identifica os colaboradores pelas linhas com codigo e nome, ignorando cabecalhos repetidos no meio da planilha.
- Calcula o periodo efetivamente preenchido: se a planilha tem dados somente ate 03/01/2027, nao audita 04/01 em diante, mesmo que existam datas futuras nos cabecalhos.
- Celulas vazias dentro do periodo efetivamente preenchido continuam sendo sinalizadas; datas apos o horizonte preenchido sao ignoradas.
- Agrupa semanas pelo calendario (segunda a domingo), sem depender de blocos de colunas fixos.
- Semanas parciais nao sao usadas para concluir limite semanal ou compensacao dominical, evitando conclusoes com periodo incompleto.
- Mantem as regras de referencia: limite semanal 42h, jornadas 08:24/08:48, domingo trabalhado 6h, folga fixa amarela, folga variavel, feriados/fechamentos, ferias e sequencia maxima de cinco dias.

## Executar localmente

```bash
python -m venv .venv
# Windows: .venv\\Scripts\\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Publicar no Streamlit Community Cloud

1. Envie os arquivos desta pasta para a raiz do repositorio GitHub.
2. No Streamlit Community Cloud, selecione o repositorio, branch `main` e `app.py`.
3. Use Python 3.12 nas configuracoes avancadas.
4. Publique ou aguarde o redeploy automatico apos o commit.

## Privacidade e homologacao

O processamento e feito em memoria, sem banco de dados nesta versao. Ainda assim, use dados ficticios ou anonimizados ate validar politicas de acesso e protecao de dados. O sistema e apoio a auditoria; revise ocorrencias com o responsavel pela escala e instrumentos coletivos aplicaveis.
