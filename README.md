# Gerador da planilha do BI de mpox (e-SUS Sinan + GAL)

Programa para a equipe de vigilância epidemiológica que mantém a planilha de casos de mpox que alimenta um painel
público. A cada rodada ele lê três arquivos, cruza as fichas e os exames e devolve a planilha atualizada, com tudo o que
precisa ser conferido pintado e explicado item a item.

Versão 0.1.5. Desenvolvido para a vigilância de mpox da Secretaria da Saúde do Ceará (SESA-CE): os nomes das colunas
da planilha, a lista de municípios e as grafias aceitas são os de lá.

## Baixar o programa pronto (Windows)

**[Baixar gerador_bi_mpox_v0.1.5.zip](https://github.com/cgarciafilho/gerador-sinan-gal-mpox/releases/download/v0.1.5/gerador_bi_mpox_v0.1.5.zip)**

O zip já traz o Python e as bibliotecas de que o programa precisa: é descompactar e usar, sem instalar nada (veja
[Como usar no Windows, sem instalar nada](#como-usar-no-windows-sem-instalar-nada)). Todas as versões publicadas ficam
na página [Releases](https://github.com/cgarciafilho/gerador-sinan-gal-mpox/releases).

Atenção: o botão verde **Code → Download ZIP** desta página baixa só o código-fonte, sem o Python e sem as bibliotecas.
Para usar o programa, baixe pelo link acima.

## O que entra

1. a exportação do **e-SUS Sinan** (mpox), em `.csv` ou `.xlsx`;
2. a exportação do **GAL** (exames de mpox), em `.csv`;
3. a **planilha do BI** como está hoje, em `.xlsx`, com a aba `DADOS BI`.

Opcional: o arquivo de memória da rodada anterior (`espelho_<data>.json`), quando a rodada é feita em outro computador.

O formato de cada um, coluna por coluna e com exemplo, está em
[Modelo dos três arquivos de entrada](#modelo-dos-três-arquivos-de-entrada).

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

## Cores da planilha

O programa pinta as duas planilhas de saída com uma cor por situação; são 11. O `CONFERIR_<data>.txt` traz a mesma legenda, com o número de itens de cada cor e a lista deles.

| Cor | O que é pintado | O que significa |
|---|---|---|
| **verde** | a linha inteira | Linha nova, incluída pelo gerador: notificação do e-SUS que ainda não estava na planilha. Conferir e, se estiver certo, não precisa fazer nada. |
| **azul** | a célula | Classificação Final atualizada pelo gerador: a linha estava em investigação (ou em branco) e o GAL ou o e-SUS já trazem a classificação. |
| **verde-água** | a célula | Célula atualizada pelo gerador porque o valor no e-SUS mudou desde a rodada anterior. |
| **bege** | a célula | Data de notificação ou Data Sintomas estava em branco na planilha e foi preenchida pelo gerador com a data do e-SUS. Conferir. |
| **marrom** | a célula | Data Sintomas em branco em linha do ano, sem data que o gerador pudesse buscar no e-SUS. A linha fica fora do que conta o ano pela data de início dos sintomas. Conferir a ficha e preencher à mão; as confirmadas vêm primeiro na lista. |
| **amarelo** | a célula | Célula diferente do e-SUS. NÃO foi alterada (o que já estava na planilha vale). Conferir qual dos dois está certo. |
| **vermelho** | a célula | Classificação Final da planilha contradiz o resultado do GAL para a pessoa. NÃO foi alterada. Conferir e corrigir à mão, se for o caso. |
| **laranja** | a célula do número (na planilha de 6 colunas, a linha inteira) | Número de notificação repetido na planilha (duas ou mais linhas com o mesmo número). Nada foi alterado nem removido. |
| **lilás** | a célula do número (na planilha de 6 colunas, a linha inteira) | Número de notificação que não está na exportação do e-SUS (excluído na origem, digitado errado ou de outro agravo). Nada foi alterado. |
| **cinza** | a célula do número (na planilha de 6 colunas, a linha inteira) | Segunda ficha da mesma pessoa em até 90 dias de outra ficha (pela regra, ficaria só a mais antiga). A linha foi mantida. |
| **rosa** | a célula | Rótulo que o gerador não reconheceu (grafia fora da lista) ou valor que ele não soube escrever. A célula não foi comparada; conferir à mão. |

A planilha de 6 colunas é a `BI_mpox_integra_<data>.xlsx`.

## Modelo dos três arquivos de entrada

O programa reconhece cada arquivo pelo conteúdo, não pelo nome. Em todos, a primeira linha é o cabeçalho e cada linha seguinte é um registro. No e-SUS e no GAL, maiúsculas, acentos, espaços e sublinhados não fazem diferença nos nomes de coluna, colunas a mais são ignoradas e a ordem das colunas é livre. Na planilha do BI, o cabeçalho é fixo.

Os exemplos abaixo são inventados: nenhum valor é de pessoa real.

### 1. Exportação do e-SUS Sinan (fichas de notificação)

- **Arquivo:** `.csv` (UTF-8 ou Latin-1; separador `;`, `,`, tabulação ou `|`, detectado pelo cabeçalho) ou `.xlsx` (lida a primeira aba).
- **Reconhecido por:** ter a coluna `NU_NOTIFIC` ou `NU_NOTIFICACAO` e as colunas `DT_NOTIFIC` e `CLASSI_FIN`.
- **Uma linha por ficha**, com todas as notificações de mpox, e não só as do ano corrente.
- **Datas:** `dd/mm/aaaa`, `aaaa-mm-dd`, `aaaammdd`, `ddmmaaaa`, número de série do Excel; no `.xlsx`, também célula de data.

| Coluna | Obrigatória | O que traz |
|---|---|---|
| `NU_NOTIFIC` ou `NU_NOTIFICACAO` | sim | Número da notificação. É a chave que liga a ficha à linha da planilha do BI (coluna `Notificação`). |
| `DT_NOTIFIC` | sim | Data da notificação. Define se a ficha é do período acompanhado e a contagem dos 90 dias entre fichas da mesma pessoa. |
| `DT_SIN_PRI` | sim | Data dos primeiros sintomas. Vai para `Data Sintomas`. |
| `CLASSI_FIN` | sim | Código da classificação final. Vai para `Classificação Final` (tabela abaixo). Em branco = ficha ainda sem classificação. |
| `CS_SEXO` | sim | Sexo, em código: 1 = masculino, 2 = feminino, 9 = ignorado. Vai para `Sexo` e entra na ligação da pessoa. |
| `HIV` | sim | HIV, em código: 1 = sim, 2 = não, 9 = ignorado. Outro código ou em branco deixa a célula em branco. Vai para `HIV Positivo`. |
| `CO_UF_RES` | sim | Código do IBGE da UF de residência (2 dígitos). Em branco, vale o começo do código do município. Vai para `UF`. |
| `ID_MN_RESI` | sim | Código do IBGE do município de residência, com 6 ou 7 dígitos. Vai para `Municipio de Residência`. |
| `NU_IDADE_N` | sim | Idade em anos (0 a 130), ou no formato 4000 + anos (4034 = 34 anos). Vai para `Idade`. |

Para ligar a ficha aos exames da mesma pessoa, o programa usa o CPF, o CNS ou o conjunto nome, data de nascimento e sexo. Nenhuma dessas colunas é obrigatória sozinha, mas o arquivo precisa ter ao menos uma linha com CPF, com CNS ou com os três dados juntos:

| Dado | Nomes de coluna aceitos (vale o primeiro que existir) | Formato |
|---|---|---|
| CPF | `NU_CPF`, `CPF`, `CO_CPF`, `NR_CPF` | CPF, com ou sem pontuação. CPF com dígito verificador errado é ignorado. |
| CNS | `NU_CARTAO_SUS`, `ID_CNS_SUS`, `NU_CNS`, `CNS`, `CARTAO_SUS`, `CO_CNS` | Cartão Nacional de Saúde, 15 dígitos. Número inválido é ignorado. |
| Nome | `NO_NOME_PACIENT`, `NO_NOME_PACIENTE`, `NM_PACIENT`, `NM_PACIENTE`, `NO_PACIENTE`, `NOME_PACIENTE`, `NOME` | Nome completo do paciente. Acentos, maiúsculas e as partículas DE, DA, DO, DOS, DAS, E não fazem diferença. |
| Data de nascimento | `DT_NASCIMENTO`, `DT_NASC`, `DATA_NASCIMENTO` | Data de nascimento. |
| Sexo | `CS_SEXO`, `TP_SEXO` | Sexo, usado na ligação da pessoa: M: `M`, `1`, `MASCULINO`; F: `F`, `2`, `FEMININO`. É a mesma coluna da tabela acima. |

Código de `CLASSI_FIN` e o que o programa escreve em `Classificação Final`:

| `CLASSI_FIN` | Classificação Final |
|---|---|
| 1 | Confirmado (Laboratorialmente) |
| 2 | Descartado |
| 3 | Provável |
| 4 | EM-INVESTIGACAO |
| 5 | Descartado |
| 6 | Perda de seguimento |
| 8 | Descartado — ou, havendo exame da pessoa no GAL, o que ele dá: `Detectável` confirma; só `Não Detectável` descarta |
| em branco | EM-INVESTIGACAO — ou, havendo exame da pessoa no GAL, o que ele dá: `Detectável` confirma; só `Não Detectável` descarta |

O programa copia a grafia que a própria planilha do BI já usa para cada classificação.

Exemplo (`.csv` com `;`):

```text
NU_NOTIFIC;DT_NOTIFIC;DT_SIN_PRI;CLASSI_FIN;CS_SEXO;HIV;CO_UF_RES;ID_MN_RESI;NU_IDADE_N;NU_CPF;NU_CARTAO_SUS;NO_NOME_PACIENT;DT_NASCIMENTO
260000000001;05/01/2026;02/01/2026;1;1;2;23;230440;34;;;PESSOA INVENTADA UM;10/03/1991
260000000002;10/02/2026;08/02/2026;2;2;9;23;231290;27;;;PESSOA INVENTADA DOIS;21/07/1998
260000000003;20/11/2026;17/11/2026;;1;2;23;230440;41;;;PESSOA INVENTADA TRES;02/11/1985
```

### 2. Exportação do GAL (exames de mpox)

- **Arquivo:** `.csv`, com as mesmas tolerâncias de codificação e separador.
- **Reconhecido por:** ter as colunas `Requisição` e `MPOX`.
- **Uma linha por exame.** Uma pessoa pode ter vários.
- **Datas:** `dd/mm/aaaa`, `dd/mm/aaaa hh:mm`, `dd/mm/aaaa hh:mm:ss`, `aaaa-mm-dd`, `dd-mm-aaaa`, `aaaammdd`, número de série do Excel.

| Coluna | Obrigatória | O que traz |
|---|---|---|
| `MPOX` | sim | Resultado do exame, escrito exatamente `Detectável` ou `Não Detectável`. Linha com outro resultado ou em branco não classifica ninguém (é só contada). |
| `Requisição` | sim | Número da requisição. Aparece no `CONFERIR`, ao lado da classificação que o exame deu. |
| `Data da Liberação` | sim | Data da liberação do resultado. Aparece no `CONFERIR`. |
| `Estado de Residência` | não | Texto livre. O programa só o repete no aviso de exame `Detectável` sem ficha no e-SUS. |

Identificação da pessoa, com a mesma regra do e-SUS:

| Dado | Nomes de coluna aceitos (vale o primeiro que existir) | Formato |
|---|---|---|
| CPF | `CPF do Paciente` | CPF, com ou sem pontuação. CPF com dígito verificador errado é ignorado. |
| CNS | `CNS do Paciente` | Cartão Nacional de Saúde, 15 dígitos. Número inválido é ignorado. |
| Nome | `Paciente` | Nome completo do paciente. Acentos, maiúsculas e as partículas DE, DA, DO, DOS, DAS, E não fazem diferença. |
| Data de nascimento | `Data de Nascimento` | Data de nascimento. |
| Sexo | `Sexo` | Sexo, usado na ligação da pessoa: M: `MASCULINO`, `M`, `1`; F: `FEMININO`, `F`, `2`. |

Exemplo (`.csv` com `;`):

```text
Requisição;Paciente;CPF do Paciente;CNS do Paciente;Data de Nascimento;Sexo;Estado de Residência;MPOX;Data da Liberação
260099900001;PESSOA INVENTADA DOIS;;;21/07/1998;FEMININO;CEARA;Não Detectável;13/02/2026
260099900002;PESSOA INVENTADA TRES;;;02/11/1985;MASCULINO;CEARA;Detectável;23/11/2026
```

### 3. Planilha do BI

- **Arquivo:** `.xlsx` com uma aba chamada `DADOS BI`. As outras abas não são lidas e não vão para as saídas.
- **Reconhecido por:** ter a aba `DADOS BI`.
- **Cabeçalho:** a linha 1 traz exatamente as 36 colunas abaixo, com estes nomes e nesta ordem. Se uma coluna for inserida, retirada ou renomeada, o programa para.
- **Uma linha por notificação**, a partir da linha 2. Célula em branco é aceita em qualquer coluna.
- **O que o programa escreve:** `Classificação Final`, `Municipio de Residência`, `UF`, `Sexo`, `HIV Positivo`, `Idade`, `Data Sintomas` e `Data de notificação`, além do número nas linhas novas. As 23 colunas de sintomas, `Orientação Sexual` e as 3 de IST são só da equipe: nas linhas novas saem em branco.
- **Valores:** o programa só entende as grafias das listas abaixo (maiúsculas e acentos não fazem diferença). Nas colunas que ele compara com o e-SUS, célula com outra grafia não é alterada: sai pintada de rosa e listada no `CONFERIR`.

| Nº | Coluna | Valores que o programa entende | Exemplo, linha 2 | Exemplo, linha 3 |
|---|---|---|---|---|
| 1 | `Notificação` | Número da notificação no e-SUS. Linha do período acompanhado cujo número não está no e-SUS não é comparada e sai com o número em lilás. | 260000000001 | 260000000002 |
| 2 | `Municipio de Residência` | Nome de um dos 184 municípios do Ceará (lista do IBGE), sozinho ou com o código do IBGE. | Fortaleza | Sobral |
| 3 | `Classificação Final` | Um dos rótulos da lista abaixo. | Confirmado (Laboratorialmente) | Descartado |
| 4 | `Idade` | Anos inteiros, de 0 a 130. | 34 | 27 |
| 5 | `Data Sintomas` | Data (célula de data, ou texto `dd/mm/aaaa` ou `aaaa-mm-dd`). | 02/01/2026 | 08/02/2026 |
| 6 | `UF` | Sigla ou nome de uma das 27 unidades da federação. | CE | CE |
| 7 | `Sexo` | `Masculino`, `Feminino`, `Ignorado`, `Indefinido`, `Não informado`, `M`, `F`, `I` | Masculino | Feminino |
| 8 | `Febre` | `Checked` ou `Unchecked` | Checked | Checked |
| 9 | `Adenomegalia` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 10 | `Erupção cutânea` | `Checked` ou `Unchecked` | Checked | Checked |
| 11 | `Cefaleia` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 12 | `Dor nas costas` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 13 | `Astenia/fraqueza` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 14 | `Dor Muscular` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 15 | `Conjuntivite` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 16 | `Náusea/vômito` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 17 | `Fotosensibilidade` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 18 | `Suor/calafrios` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 19 | `Dor de garganta` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 20 | `Sinais hemorrágicos` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 21 | `Artralgia` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 22 | `Tosse` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 23 | `Linfadenopatia generalizada` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 24 | `Linfadenopatia localizada` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 25 | `Lesão em mucosa` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 26 | `Lesão genital/perianal` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 27 | `Lesão oral` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 28 | `Edema peniano` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 29 | `Proctite` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 30 | `Outros` | `Checked` ou `Unchecked` | Unchecked | Unchecked |
| 31 | `Orientação Sexual` | `Heterossexual`, `Ignorado`, `Homossexual`, `Bissexual`, `Outra`, `Não se aplica` | Ignorado | Ignorado |
| 32 | `HIV Positivo` | `Não`, `Ignorado`, `Sim` | Não | Ignorado |
| 33 | `Data de notificação` | Data (célula de data, ou texto `dd/mm/aaaa` ou `aaaa-mm-dd`). É ela que diz se a linha é do período acompanhado. | 05/01/2026 | 10/02/2026 |
| 34 | `IST` | Nome da IST ou Sim/Não/Ignorado (lista abaixo). |  |  |
| 35 | `IST 2` | Nome da IST ou Sim/Não/Ignorado (lista abaixo). |  |  |
| 36 | `IST 3` | Nome da IST ou Sim/Não/Ignorado (lista abaixo). |  |  |

Rótulos de `Classificação Final`: `Descartado`, `Confirmado (Laboratorialmente)`, `Perda de seguimento`, `EM-INVESTIGACAO`, `Exclusão`, `Provável`, `Caso provável`, `Suspeito`, `Confirmado`, `Confirmado (Clínico-epidemiológico)`, `Confirmado (Clínico epidemiológico)`, `Confirmado (Clinicamente)`, `Em investigação`, `Não classificável`, `Inconclusivo`, `Ignorado`.

Valores das colunas `IST`, `IST 2`, `IST 3`: `Sífilis`, `Clamídia`, `Gonorreia`, `Herpes genital`, `Herpes`, `Cancro mole`, `Donovanose`, `Linfogranuloma`, `Linfogranuloma venéreo`, `Mycoplasma genitalium`, `HPV`, `HTLV`, `Tricomoníase`, `Verruga genital`, `DIP`, `Outras`, `Outra`, `Outros`, `Hepatite B`, `Hepatite C`, `Não`, `Ignorado`, `Sim`.

### O que o programa faz com o exemplo

Com os três arquivos acima, uma rodada de 25/11/2026 deixa as duas linhas da planilha como estão e acrescenta uma, pintada de verde: notificação 260000000003, `Confirmado (Laboratorialmente)` (a ficha está sem classificação e o exame da mesma pessoa é `Detectável`), Fortaleza, CE, Masculino, 41 anos, HIV `Não`, sintomas em 17/11/2026 e notificação em 20/11/2026. A pessoa foi ligada pelo nome, pela data de nascimento e pelo sexo, porque o exemplo não traz CPF nem CNS.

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

1. Baixe o zip pronto (seção [Baixar o programa pronto](#baixar-o-programa-pronto-windows)). Quem preferir pode montar o
   mesmo pacote a partir do código (seção "Montar o pacote do Windows").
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
grava `dist/gerador_bi_mpox_v<versão>.zip`. Roda em Linux ou no WSL. O zip publicado em Releases é montado assim.

O pacote leva, além do programa (`app/`, o `.bat` e o `LEIA-ME.txt`), a pasta `python/` com programas de terceiros,
cada um sob a própria licença, sem alteração: o Python para Windows distribuído por python.org (licença em
`python/LICENSE.txt`) e as bibliotecas pandas, numpy e openpyxl com as bibliotecas de que elas dependem (et_xmlfile,
python-dateutil e tzdata), nas versões fixadas em `build_windows_zip.sh`; a licença de cada biblioteca está na pasta
`.dist-info` dela, em `python/Lib/site-packages/`. A licença MIT deste repositório vale para o programa, não para
esses componentes.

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
