# Atualizacao do Gerador Online

Data: 05/10/2026
Versao do gerador: 2026.10.05.01

## Publicacao

Extraia `atualizacao_gerador_online_2026.10.05.01.zip` e substitua `app.py` e
`requirements.txt` na raiz do repositorio `gerador-laudos-agres` no GitHub.
As dependencias continuam nas mesmas versoes. O modelo Word existente continua
sendo usado. Aguarde a atualizacao do Streamlit e confira a versao no rodape.

Esta atualizacao modifica somente o gerador online. Nao e necessario instalar
outro APK nem atualizar a coleta offline do iPhone/iPad. Pacotes existentes
continuam compativeis. Reimporte o mesmo pacote e tente gerar novamente.

## Idiomas e Recuperacao

- Audios e anotacoes podem estar em portugues do Brasil, espanhol ou ingles.
- A IA identifica o idioma predominante do relato do tecnico e escreve o
  relatorio nesse idioma. Os metadados automaticos e os menus fotografados nao
  devem determinar o idioma do atendimento.
- Titulos, rotulos de equipamentos, legendas padrao e assinaturas do Word sao
  traduzidos. Nomes de pessoas, papeis preenchidos e legendas personalizadas
  permanecem como informados pelo tecnico.
- Modelos Agres, numeros de serie, zeros iniciais e versoes sao preservados.
- A resposta da IA usa esquema JSON com campos e tipos definidos.
- Respostas vazias, invalidas ou interrompidas acionam nova tentativa automatica.
  Se necessario, o gerador recupera a transcricao dos audios e a leitura das
  imagens antes de tentar estruturar novamente, com no maximo quatro chamadas.
- Uma falha definitiva mantem o pacote importado e informa que a geracao pode
  ser repetida. Nao e produzido um Word silenciosamente incompleto usando
  apenas metadados quando a interpretacao dos audios falha.
- O parser considera chaves dentro de strings, quebras de linha e acentos, e
  rejeita campos duplicados e respostas com varios objetos conflitantes.
- Caracteres de controle incompativeis com XML/Word sao removidos sem alterar
  acentos, texto legivel, quebras de linha ou identificadores tecnicos.
- Corrigido o reconhecimento de modelos para que `ISO34` seguido por uma
  linha `S/N` nao se torne `ISO34S` no nome do arquivo. `agroNave 12W` tambem
  mantem seu sufixo.

## Validacao Realizada

- 50 verificacoes da bateria existente do projeto: aprovadas.
- 39 testes adicionais do gerador: aprovados, incluindo simulacao de respostas
  invalidas, erros transitorios, falhas de upload, recuperacao, preservacao dos
  arquivos locais e geracao estrutural de Word/ZIP nos tres idiomas.
- 3 chamadas reais a API configurada, com relatos ficticios curtos em portugues,
  espanhol e ingles: idioma de saida e processamento estruturado aprovados.
- O teste externo utilizou texto; reconhecimento real de voz/fotos neste caso
  argentino nao foi reproduzido porque o pacote do tecnico nao foi fornecido.
- Integridade dos DOCX/ZIP, imagens, assinaturas, quebras de pagina e ausencia
  de `secrets.toml` nos pacotes de entrega verificadas.
- Renderizacao visual dos DOCX nao concluida nesta maquina: LibreOffice nao
  esta disponivel no runtime fornecido. As verificacoes de Word foram estruturais.

## Repetir os Testes

Com as dependencias do projeto instaladas:

```text
python tools/audit_project_50_tests.py
python tools/test_online_multilingual.py
```

O teste `tools/validate_online_live.py` usa a chave local dos Secrets e faz
chamadas a API, portanto pode consumir a cota configurada. Ele nao inclui a
chave em mensagens ou artefatos. Os testes automatizados de recuperacao usam
respostas simuladas e nao fazem chamadas externas.
