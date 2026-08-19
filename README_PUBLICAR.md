# Publicar o Painel de Faturamento

Este projeto é um app Streamlit. Depois de publicado, a pessoa acessa um link, anexa o extrato `.xlsx`, visualiza a análise e baixa os relatórios.

## Arquivos que devem ir para o GitHub

- `app.py`
- `faturamento_lib.py`
- `requirements.txt`
- `.streamlit/config.toml`
- `.gitignore`
- `gerar_relatorio_faturamento.py` e `iniciar.bat` são opcionais, úteis para uso local.

As planilhas `.xlsx` ficam ignoradas no Git por segurança.

## Publicar no Streamlit Community Cloud

1. Suba este projeto para um repositório no GitHub.
2. Acesse `https://share.streamlit.io`.
3. Clique em `Create app`.
4. Escolha o repositório, a branch e o arquivo principal `app.py`.
5. Em alguns minutos o Streamlit gera uma URL do app.
6. Envie essa URL para a pessoa que vai anexar o extrato e fazer a análise.

## Observações

- O limite de upload está configurado em `.streamlit/config.toml` para 400 MB.
- Não publique planilhas reais no GitHub.
- Se os dados forem sensíveis, prefira repositório/app privado ou ambiente controlado.
