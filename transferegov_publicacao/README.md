# Painel Gerencial TransfereGov — CEHAB

## Estrutura do repositório

```text
transferegov-cehab/
├── painel_transferegov.py
├── requirements.txt
└── 03_RESULTADOS/
    ├── consolidado_instrumentos.xlsx
    └── medicoes_externas.xlsx
```

## Antes de publicar

1. O pacote já inclui um consolidado completo extraído em 14/12/2026. Antes de publicar, substitua-o pela extração mais recente do seu computador, se houver uma versão posterior, mantendo o nome `consolidado_instrumentos.xlsx`.
2. O pacote já inclui a planilha de medições externas atualizada, com o nome `medicoes_externas.xlsx`. Substitua-a quando houver novos lançamentos manuais.
3. Confirme que os dois arquivos estão atualizados e que não contêm dados diferentes daqueles que se pretende disponibilizar publicamente.
4. Não inclua o robô Selenium, credenciais, cookies, arquivos de sessão ou documentos que não façam parte da base pública.

## Publicação no Streamlit Community Cloud

1. Crie um repositório público no GitHub e envie a estrutura acima.
2. Acesse https://share.streamlit.io/ e entre com sua conta GitHub.
3. Clique em **Create app**.
4. Selecione o repositório, branch `main` e arquivo principal `painel_transferegov.py`.
5. Em configurações avançadas, selecione Python 3.12 (padrão indicado atualmente pela documentação do Community Cloud).
6. Clique em **Deploy**.
7. Após a publicação, copie o endereço `.streamlit.app` gerado.

## Atualização futura dos dados

O painel hospedado lê os arquivos que estiverem dentro da pasta `03_RESULTADOS` do repositório. A execução do robô no computador local não atualiza automaticamente o painel hospedado.

Para publicar uma nova extração:
1. Execute o robô localmente.
2. Substitua `03_RESULTADOS/consolidado_instrumentos.xlsx` pela extração oficial mais recente no repositório GitHub.
3. Substitua `03_RESULTADOS/medicoes_externas.xlsx` quando houver novos lançamentos manuais.
4. Registre as alterações no GitHub (commit). O Streamlit Community Cloud acompanha as alterações do repositório e atualiza o aplicativo.

## Observação sobre visibilidade

Ao publicar o repositório como público, tanto o código quanto os arquivos Excel enviados ao repositório poderão ser vistos e baixados por qualquer pessoa. O aplicativo público também poderá ser aberto por qualquer pessoa que tenha o link e poderá ser encontrado publicamente, conforme as configurações de compartilhamento do Streamlit.
