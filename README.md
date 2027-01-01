# Tabela de fornecedor em PDF para planilha

Protótipo que recebe a tabela de preços de um fornecedor, por e-mail ou numa pasta, e deixa pronta uma planilha com produto, variação e preço. Uma pessoa só decide o que ficou em dúvida.

## Como funciona

```mermaid
flowchart LR
    A["<b>Chega</b><br>e-mail ou pasta"] --> B["<b>IA</b><br>diz o que é<br>cada documento"]
    B --> C["<b>Programa</b><br>junta o que é da<br>mesma tabela"]
    C --> D["<b>IA</b><br>lê os preços"]
    D --> E["<b>Programa</b><br>confere cada<br>preço no PDF"]
    E -->|sem dúvida| G["<b>Uma planilha só</b><br>pronta para importar"]
    E -->|com dúvida| F["<b>Pessoa</b><br>decide na aba<br>Conferir"]
    F --> G
    B -->|não é tabela| H["<b>Aviso</b><br>para uma pessoa,<br>com o motivo"]
    classDef ia fill:#C4622D,color:#fff,stroke:none
    classDef programa fill:#2E7D6B,color:#fff,stroke:none
    classDef pessoa fill:#8F620C,color:#fff,stroke:none
    class B,D ia
    class C,E programa
    class F,H pessoa
```

| Quem | O que faz |
|---|---|
| **IA** | Diz o que é cada documento que chegou e de que tabela ele faz parte. Lê as páginas, inclusive as escaneadas, e copia cada preço como está impresso. Não corrige e não calcula. |
| **Programa** | Junta o que é da mesma tabela. Reencontra cada preço no PDF, no código e na coluna certos. Aplica o que o próprio fornecedor corrigiu, compara com a tabela anterior e separa o que está estranho. |
| **Pessoa** | Decide só a dúvida, na aba Conferir, com o recorte do PDF ao lado. |

## Como rodar

```
pip install pymupdf openpyxl numpy rapidocr_onnxruntime

python ler_tabela.py tabela.pdf                      # um PDF: a IA lê e sai tabela.xlsx
python gatilho.py --pasta entrada --cada 60          # olha a pasta a cada 60 segundos
python gatilho.py --de vendas@fabrica.com --cada 300 # olha os e-mails desse fornecedor, no Gmail
python gatilho.py --fechar                           # uma planilha só, de todos os fornecedores, com o que já foi decidido

python cenarios.py entrada                           # cria documentos inventados para experimentar
python -m unittest                                   # testes, sem IA
```

A leitura usa o Claude Code (`claude -p`) já conectado na conta. A IA roda sem ferramentas: ela só devolve dados, mesmo que o PDF traga alguma ordem escondida.
Em produção, a mesma chamada vai para a API, com o mesmo pedido e o mesmo formato de resposta.

### No n8n

`fluxo_n8n.json` faz o mesmo por lá: a cada 5 minutos chama o programa, separa os avisos e manda cada um para a pessoa certa. Importe em *Workflows > Import from file*.

![Fluxo no n8n depois de uma execução real: 4 arquivos entraram e saíram 3 avisos](fluxo_n8n.png)

- O n8n precisa rodar na máquina onde está o programa, aberto dentro desta pasta. O nó *Execute Command* vem bloqueado na versão 2: libere com `NODES_EXCLUDE=[]`.
- Os dois nós de e-mail vêm desligados. Informe a conta da empresa e ligue.
- Testado no n8n 2.50 com um servidor de e-mail local: 4 arquivos entraram, as 2 partes da mesma tabela viraram 1 planilha e saíram 3 avisos.

## O que acontece quando chega

| Se chegar | O programa |
|---|---|
| Tabela dividida em vários PDFs ou e-mails | Junta num PDF só e numa planilha só, na ordem das páginas |
| Correção em outro PDF, ou escrita no e-mail | Aplica no item certo e mostra a frase do fornecedor |
| A mesma tabela de novo, corrigida | Troca a antiga e mostra o que mudou. As decisões já tomadas continuam |
| Só uma página corrigida | Fica com as duas e mostra os itens que têm dois preços |
| A tabela do mês seguinte | Compara com a anterior. Só vai para a pessoa quem mudou diferente dos outros. O preço de hoje vale até a nova começar |
| Um produto que existia e não veio | Pergunta se saiu de linha |
| O mesmo arquivo duas vezes | Conta uma |
| Vários fornecedores juntos | Uma planilha para cada tabela |
| Foto ou página escaneada | Lê, e uma pessoa confere |
| Boleto, link para baixar, PDF com senha, Excel, arquivo com dois fornecedores | Avisa uma pessoa e diz o motivo |
| IA ou internet fora do ar | Nada se perde: tenta de novo em 1, 10 e 100 minutos, depois uma vez por dia |

Cada tabela tem a sua pasta em `saida`, com o PDF junto, a planilha e as versões. `saida/avisos.txt` guarda tudo o que foi avisado.
No Gmail, ele lê só os remetentes informados, dos últimos 30 dias (até 500 e-mails).

## A planilha

- **Preços:** uma linha por preço, com situação, validade e página do PDF.
- **Conferir:** só o que precisa de uma pessoa, com o motivo, o recorte do PDF e a decisão: está certo, corrigir, perguntar ou tirar.
- **Resumo:** contagem, condições gerais da tabela, documentos que foram juntados e quem fez a leitura.
- **O que mudou:** preço antes e agora, quando já existe uma tabela anterior.

Preço bloqueado fica em branco. "Sob consulta" e "—" nunca viram zero.

`--fechar` gera `para_o_sistema.xlsx`, com três abas:

- **Preços:** o que foi aprovado ou decidido, de todos os fornecedores, com início e fim da validade.
- **Falta decidir:** cada item que ficou de fora e por quê. Se chegou um documento que ainda não foi lido, a tabela inteira espera.
- **Chegou e não entrou:** documentos que o programa não conseguiu usar.

## O que o programa confere

1. Cada preço lido existe no PDF, na linha do código certo e na coluna do acabamento certo.
2. Nenhum preço impresso ficou de fora, e nenhuma data impressa foi ignorada.
3. Preço muito fora das outras opções do mesmo item fica bloqueado. É assim que aparece um dígito a mais ou a menos.
4. Correção, promoção e item que sai de linha entram com a data e com a frase do fornecedor.
5. Preço que mudou diferente do resto da tabela vai para a pessoa. É assim que aparece 7.490 no lugar de 7.940.

## Resultado medido (31/12/2026)

**Leitura dos preços**

| PDF | Modelo | Leituras | Preços certos | Tempo | Custo por tabela* |
|---|---|---|---|---|---|
| Exemplo, 104 preços | Claude Opus 5.6 | 3 | 312 de 312 | 83 s | US$ 0,27 a 0,38 |
| Exemplo, 104 preços | Claude Sonnet 5.6 | 3 | 312 de 312 | 70 s | US$ 0,14 a 0,20 |
| Exemplo, 104 preços | Claude Haiku 5.5 | 3 | 312 de 312 | 61 s | US$ 0,01 |
| Exemplo dividido em 2 e-mails, com uma correção num 3º | Claude Opus 5.6 | 3 | 312 de 312 | 84 s | US$ 0,27 a 0,39 |
| Inventado, 480 preços em 12 páginas | Claude Opus 5.6 | 1 | 480 de 480 | 139 s | US$ 1,75 |
| Inventado, 480 preços em 12 páginas | Claude Haiku 5.5 | 1 | 480 de 480 | 74 s | US$ 0,05 |
| Dois formatos inventados, 27 preços | os três | 1 de cada | 79 de 81 | 13 s | até US$ 0,06 |

**Entender o que chegou:** 10 documentos inventados (partes, correção, reenvio, edição nova, boleto, link), com nomes neutros, 3 rodadas com o Haiku 5.5: 30 de 30. Para repetir: `python avaliar_chegada.py --vezes 3 claude-haiku-5-5`.

**E converter o PDF para markdown antes?** Testei com o pymupdf4llm 2.1 e os três modelos: 102 de 104 em todos. Na página escaneada, o traço "—" sumiu na conversão e o preço do couro ficou sem coluna. Tempo e custo ficaram quase iguais, porque o que pesa é a resposta, não a leitura.

Nos formatos inventados, os 2 erros foram do Haiku, que ignorou um aviso de "sai de linha". O programa avisou nos dois.
Nos testes, 11 erros plantados de propósito na leitura do exemplo (coluna trocada, linha esquecida, preço inventado) geraram aviso. `test_conferencia.py` repete a ideia com documentos inventados.

*Valor equivalente na API, informado pelo Claude Code.

## Para colocar no ar

| O que precisa | Para quê | Quem |
|---|---|---|
| Caixa de e-mail só para tabelas | Os fornecedores mandam para lá, e nenhum outro e-mail é lido | TI |
| Computador sempre ligado | Rodar o n8n e o programa | TI |
| Conta de IA da empresa, com limite de gasto | Ler os documentos. Hoje o protótipo usa a conta de quem o roda | TI |
| Lista de fornecedores | Só entra tabela de quem está autorizado | Compras |
| Uma pessoa para as dúvidas, e outra para cobrir | Decidir na aba Conferir | Compras |
| Modelo de planilha que o ERP importa | Ajustar a saída a ele | Financeiro e sistema |

## O que falta para uso real

- Gravar no sistema da empresa. Hoje sai a planilha pronta para importar.
- WhatsApp: hoje, encaminhar para o e-mail ou salvar na pasta. Direto, só pela API oficial.
- Uma caixa de e-mail só para tabelas. O programa lê apenas os remetentes informados e não vê os outros.
- Se o programa inteiro parar, ninguém é avisado. O plano é um resumo por dia: se ele não chegar, parou.
- Reajuste em porcentagem ("tudo sobe 4%") aparece para a pessoa, mas o programa não recalcula.
- Testar com tabelas reais. Até aqui, todos os dados são fictícios.
