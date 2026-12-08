# Gerador da planilha do BI de mpox (e-SUS Sinan + GAL)

Programa para a equipe de vigilância epidemiológica que mantém a planilha de casos de mpox que alimenta um painel
público. A cada rodada ele lê três arquivos, cruza as fichas e os exames e devolve a planilha atualizada, com tudo o que
precisa ser conferido pintado e explicado item a item.

Versão 0.1.5. Desenvolvido para a vigilância de mpox da Secretaria da Saúde do Ceará (SESA-CE): os nomes das colunas
da planilha, a lista de municípios e as grafias aceitas são os de lá.

## O que entra

1. a exportação do **e-SUS Sinan** (mpox), em `.csv` ou `.xlsx`;
2. a exportação do **GAL** (exames de mpox), em `.csv`;
3. a **planilha do BI** como está hoje, em `.xlsx`, com a aba `DADOS BI`.

Opcional: o arquivo de memória da rodada anterior (`espelho_<data>.json`), quando a rodada é feita em outro computador.

## O que faz

Regra geral: o e-SUS é a base, o GAL completa e atualiza a classificação, a planilha do BI é o resultado.

- Só mexe nas linhas com Data de notificação de 2026 até o ano em que a rodada é feita. As outras saem como entraram.
- **Linha que já existe:** nada muda, a não ser
  - a Classificação Final de uma linha em investigação (ou em branco), quando o e-SUS ou o GAL já trazem a classificação;
  - as células cujo valor mudou no e-SUS desde a rodada anterior (por isso a memória entre rodadas);
  - a Data de notificação e a Data Sintomas em branco, preenchidas pela ficha do e-SUS.
- **Notificação do e-SUS que ainda não está na planilha** entra como linha nova, no fim, salvo quando é a segunda
  ficha da mesma pessoa em até 90 dias de outra ficha.
- **Classificação:** vem do código de classificação final da ficha; para ficha ainda sem classificação, vale o exame do
  GAL da mesma pessoa (Detectável confirma; só Não Detectável descarta). A tabela está em
  `app/nucleo/gerador/bi_regras.py`.
- **Pessoa:** fichas e exames são ligados por CPF, por CNS ou por nome, data de nascimento e sexo.
- **Nenhuma linha é apagada** e o que a equipe corrigiu à mão continua valendo: quando a planilha difere do e-SUS e o
  e-SUS não mudou, a célula só é pintada.

Saídas de cada rodada, em uma pasta própria:

| Arquivo | Conteúdo |
|---|---|
| `BI_mpox_completa_<data>.xlsx` | todas as colunas, linhas antigas na mesma posição, linhas novas no fim |
| `BI_mpox_integra_<data>.xlsx` | só as colunas que o painel usa, mesmas linhas e mesma ordem |
| `CONFERIR_<data>.txt` | a legenda das cores e, item a item, o que conferir |
| `registro_<data>.txt` | o que o programa fez, só com contagens |
| `espelho_<data>.json` | a memória da rodada, entrada da rodada seguinte |

Antes de dar a rodada como boa, o programa confere a saída contra a planilha de entrada (número de linhas, nenhuma
célula alterada fora dos anos acompanhados, número de notificação intacto, alterações iguais às que ele declarou). Se
uma conferência reprova, nada daquela rodada fica com nome utilizável.

## O que não faz

- Não altera a planilha de origem nem os arquivos de entrada: grava arquivos novos, e a equipe decide o que usar.
- Não envia nada pela internet.
- Não instala nada no computador.

## Sigilo

**Este repositório não contém dado de paciente.** Os testes usam só valores inventados.

Os arquivos de entrada têm nome, CPF e outros dados pessoais: o programa os lê no próprio computador, só para ligar
fichas e exames, e não leva nome nem CPF do e-SUS ou do GAL para nenhuma saída. As planilhas de saída, o `CONFERIR` e o `espelho` têm
número de notificação e de requisição e devem ser tratados com o mesmo cuidado dos arquivos de entrada. A tela e o
`registro` só trazem contagens.

## Como usar no Windows, sem instalar nada

1. Monte o pacote (seção "Montar o pacote do Windows") ou receba o zip pronto de quem mantém o programa.
2. Descompacte o zip em qualquer pasta. Não precisa de senha de administrador.
3. Selecione os três arquivos do dia e arraste os três juntos sobre `gerar_bi_mpox.bat`. A ordem e os nomes não
   importam: o programa reconhece cada arquivo pelo conteúdo.

O passo a passo completo, as perguntas que o programa pode fazer e o que fazer quando algo dá errado estão no
`LEIA-ME.txt`.

## Como rodar pelo código

Testado com Python 3.14.

```
python -m venv .venv
.venv/bin/pip install -r requirements.txt          # no Windows: .venv\Scripts\pip
.venv/bin/python app/rodar_bi.py <e-SUS> <GAL> <planilha do BI> [espelho_<data>.json]
```

As rodadas ficam em `BI_mpox/rodadas/`, na pasta do usuário; `--pasta <pasta>` escolhe outra.

## Testes

```
.venv/bin/python -m pytest tests -q
```

Os testes montam um cenário inventado com verdade conhecida (fichas, exames e planilha) e conferem a saída célula a
célula: linhas novas, classificação pelo GAL, segunda rodada com mudança no e-SUS, linhas sem data, formato das datas,
virada do ano, leiautes de 150 e de 173 colunas da exportação, e que nenhum valor de registro aparece na tela ou no
`registro`.

## Montar o pacote do Windows

```
./build_windows_zip.sh
```

Baixa o Python "embeddable" de python.org (com o sha256 conferido) e as bibliotecas do PyPI, junta a pasta `app/` e
grava `dist/gerador_bi_mpox_v<versão>.zip`. Roda em Linux ou no WSL.

## Limites

- As 36 colunas da aba `DADOS BI` são fixas (`app/nucleo/gerador/colunas_bi_2026-11-12.txt`). Se uma coluna muda de
  nome ou de lugar, o programa para e diz qual.
- A lista de municípios é a do Ceará (IBGE). Para outro estado é preciso trocar a lista e as grafias aceitas
  (`app/nucleo/gerador/spec/`).
- A exportação do e-SUS precisa trazer todas as notificações, não só as do ano corrente: linha da planilha cuja
  notificação não está na exportação sai marcada como "fora do e-SUS".
- O programa foi testado com dado inventado; com dado real, a conferência é a da equipe, pelas células pintadas e
  pelo `CONFERIR`, a cada rodada.

## Papel da inteligência artificial

O código, os testes e este texto foram escritos com apoio de inteligência artificial (Claude, da Anthropic), sob
direção do autor. As regras (o que o programa atualiza, o que só marca, a tabela de classificação, a janela de 90 dias)
foram decididas pelo autor com a equipe de vigilância. Os testes automáticos foram escritos pela mesma IA que escreveu o
código, o que não é conferência independente; a conferência com dado real é a que a equipe faz a cada rodada.

## Licença

MIT. Veja `LICENSE`.
