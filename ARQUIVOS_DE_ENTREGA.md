# Arquivos de Entrega

## Coleta Offline em 15/12/2026

O pacote atual inclui arrastar fotos e áudios no computador, selecionar vários
arquivos por vez e Arnaldo Neto na lista de técnicos. Mantém o aplicativo
anterior, sem intranet. Consulte `ATUALIZACAO_OFFLINE_2026.12.15.02.md`.
O gerador online não foi alterado.

## Atualizacao do Gerador Online em 20/10/2026

`atualizacao_gerador_online_2026.10.20.01.zip`

Extraia e substitua `app.py` e `requirements.txt` na raiz do GitHub para corrigir
o processamento da IA e gerar relatorios em portugues do Brasil, espanhol e
ingles, no idioma do atendimento. Confira `Gerador 2026.10.20.01` no rodape
do Streamlit apos a publicacao. Esta atualizacao nao exige novo APK nem mudanca
na coleta offline do iPhone/iPad.

Esta revisao tambem separa a leitura das fotos da redacao e corrige nomes de
arquivo com cidade/provincia da Argentina. Nao publique os pacotes de teste
nem os dados de atendimento existentes em `teste_auditoria_final_codex`.

A revisao atual identifica municipio/UF de coordenadas brasileiras com malhas
do IBGE e confere identificadores da tela em leituras separadas. Inclui a
dependencia Shapely, portanto publique tambem `requirements.txt`. Consulte
`ATUALIZACAO_GERADOR_2026.10.20.01.md` para limites e testes.

## Projeto completo e gerador online

Arquivo:

`arquivos_finais_github.zip`

Use este pacote para atualizar o repositório principal e o aplicativo Streamlit. Ele contém o gerador online, a coleta offline, o projeto Android, o workflow do APK, o modelo Word, os guias e o manual.

## Android

Arquivo:

`agres_offline_android_project.zip`

Use este pacote para gerar o APK pelo GitHub Actions. Extraia e envie as pastas `.github`, `android-apk` e `docs` mantendo exatamente essa estrutura. Depois, execute o workflow `Build Android APK`.

Versão esperada:

`Agres Offline 1.0.20` (versionCode 21)

## iPhone e iPad

Arquivo:

`agres_offline_iphone_ipad_pwa.zip`

O iPhone/iPad utiliza uma PWA, não um APK. Extraia e publique a pasta `docs` pelo GitHub Pages. Abra o link HTTPS no Safari e use `Compartilhar > Adicionar à Tela de Início`.

## Manual

Arquivo:

`MANUAL_UTILIZACAO_RELATORIOS_TECNICOS_AGRES_ABNT_1.0.18.docx`

Manual separado por plataforma, com capítulos próprios para APK Android e iPhone/iPad.
