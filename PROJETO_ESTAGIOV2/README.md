# Extrator de Dados Newparts — Análise Operacional de Estoque

Projeto em Python para consultar dados de estoque e vendas em ambientes SQL Server Analysis Services (SSAS), consolidar indicadores operacionais e gerar um arquivo JavaScript utilizado por um dashboard HTML de acompanhamento da marca **Newparts**.

> **Importante:** este projeto trabalha com dados corporativos. O arquivo de configuração local e os dados extraídos não devem ser enviados ao repositório. O repositório deve permanecer privado e seu compartilhamento deve respeitar as regras da empresa.

## Objetivo

Automatizar a extração e a preparação de indicadores de estoque e vendas para apoiar a análise operacional da equipe selecionada no script. A configuração atual do projeto considera a marca `Newparts` e a equipe/filial `Menil.Cotia`.

## O que o script prepara

Conforme as consultas e configurações do extrator, o processo pode reunir informações como:

- **Posição de estoque:** utiliza exatamente a data D-1 (dia anterior à execução). Se não houver registros nessa data, o script encerra com erro claro e não recua silenciosamente para um snapshot anterior.
- **Resumo geral:** quantidade total em estoque, valor financeiro de estoque e indicador de dias de estoque, conforme as medidas disponíveis no modelo SSAS.
- **Resumo de produtos:** contagem de produtos distintos e separação dos itens com saldo positivo, zero ou negativo.
- **Atributos por produto:** código, descrição, preço bruto e outros atributos retornados pelas consultas.
- **Indicadores de estoque:** custo, curva do produto, bloqueio de compra e demais medidas disponíveis no modelo.
- **Histórico mensal de vendas:** consolida `MovimentoVendaMESATUAL` usando o snapshot mais recente de cada mês dentro do intervalo consultado; isso evita rotular campos do ano anterior como vendas do ano atual.
- **Conferência da planilha:** soma `MovimentoVendaJAN` até `MovimentoVendaDEZ` e `MovimentoVendaMESATUAL` em um único snapshot D-1, aplicando os filtros de marca `Newparts` e loja `Menil.Cotia`.
- **Comparação anual:** compara `MovimentoVendaMESATUAL` com o campo JAN–DEZ correspondente ao mesmo mês do ano anterior, calculando diferença absoluta e variação percentual.

Os campos efetivamente disponíveis dependem das medidas e dimensões acessíveis no ambiente SSAS e da versão do script.

## Fluxo do projeto

```text
SSAS / modelos de dados corporativos
                |
                v
script_extrator_newparts_v3.py
                |
                v
dados_newparts.js (arquivo gerado localmente)
                |
                v
Dashboard HTML de acompanhamento operacional
```

O extrator prepara os dados; o dashboard HTML é a camada de visualização. O arquivo `dados_newparts.js` é gerado localmente e está no `.gitignore` porque pode conter informações operacionais reais da empresa.

## Estrutura dos arquivos

```text
PROJETO_ESTAGIOV2/
├── .gitignore
├── README.md
├── script_extrator_newparts_v3.py
├── config_local.py          # configuração local; não versionar
└── dados_newparts.js        # saída gerada; não versionar
```

O dashboard HTML pode ficar na mesma pasta ou em outro local, conforme a organização do projeto. A estrutura acima destaca os arquivos principais do extrator e os arquivos locais ignorados pelo Git.

## Requisitos

- Python instalado no computador.
- Biblioteca `pyadomd` e dependências necessárias para conexão com SSAS.
- Cliente/assembly compatível do **Microsoft ADOMD.NET**, conforme a configuração do ambiente.
- Acesso de rede e permissão de leitura aos modelos SSAS utilizados pelo script.
- Arquivo local `config_local.py` com as configurações esperadas pelo extrator.

A instalação exata das dependências do ADOMD.NET pode variar conforme a versão do Python, do cliente e a configuração da máquina. Utilize a configuração homologada no ambiente em que o projeto será executado.

## Configuração local

O script importa as configurações do arquivo `config_local.py`. Esse arquivo deve existir localmente, mas **não deve ser adicionado ao Git**.

Exemplo ilustrativo — substitua os valores de exemplo pelas configurações autorizadas do seu ambiente:

```python
# config_local.py
CONN_ESTOQUE = "<string_de_conexao_do_modelo_de_estoque>"
CONN_VENDA = "<string_de_conexao_do_modelo_de_vendas>"
```

Não coloque senhas, tokens, nomes de servidores internos ou outras informações confidenciais diretamente no script principal, no README ou em arquivos de exemplo versionados.

## Como executar

1. Confirme que o arquivo `config_local.py` existe e contém as configurações corretas para seu ambiente.
2. Abra o PowerShell na pasta do projeto.
3. Execute:

   ```powershell
   python .\script_extrator_newparts_v3.py
   ```

4. Confira as mensagens exibidas no terminal para validar a conexão, a data D-1 exata, o histórico mensal móvel e a conferência dos campos mensais no snapshot D-1.
5. O resumo mensal móvel usa o escopo atual configurado no script (marca `Newparts` e loja `Menil.Cotia`). A série usa `MovimentoVendaMESATUAL` em cada snapshot mensal; a seção de conferência usa uma única data D-1 para somar os campos JAN–DEZ e comparar o mês atual com o mesmo mês do ano anterior.
6. Para consultar um produto pelo campo `DIM_PRODUTOS[CD_PRODUTO]`, execute, por exemplo:

   ```powershell
   python .\script_extrator_newparts_v3.py --item AP100001
   ```

   A consulta individual exibe descrição, vendas mensais, curva contábil, valor financeiro pela medida `_R$ Estoque Disp` e quantidade em estoque (`EstoqueQuantItem`). Valores de venda `null` indicam que não houve dado retornado para aquele produto/mês e não são tratados como zero confirmado. Se o produto existir na dimensão, mas não houver registro de estoque no snapshot/escopo atual, os indicadores de estoque serão apresentados como indisponíveis, sem assumir que o saldo é zero.
7. Verifique se o arquivo `dados_newparts.js` foi gerado/atualizado no local esperado pelo dashboard.
8. Abra o dashboard HTML localmente, conforme a configuração do projeto, para visualizar os dados.

Se ocorrer uma falha de conexão, verifique o acesso à rede corporativa, as permissões do usuário, o cliente ADOMD.NET e os parâmetros definidos em `config_local.py`.

## Proteção de arquivos locais

O `.gitignore` deve manter fora do repositório, no mínimo:

- `config_local.py` e arquivos de ambiente;
- `dados_newparts.js` e outras extrações reais;
- planilhas, bancos de dados locais, logs, caches e ambientes virtuais.

Para verificar se os principais arquivos continuam ignorados, execute:

```powershell
 git check-ignore -v config_local.py
 git check-ignore -v dados_newparts.js
```

Se um arquivo sensível já tiver sido rastreado pelo Git, apenas adicioná-lo ao `.gitignore` não o remove do histórico. Antes de compartilhar o repositório, confirme o conteúdo dos commits e solicite orientação adequada se alguma credencial ou informação confidencial tiver sido registrada.

## GitHub privado

O repositório remoto deve ser criado com a visibilidade **Private**. Dê acesso somente às pessoas autorizadas. Um repositório privado ainda pode ser visto por seus colaboradores e não substitui a autorização da empresa para armazenar código ou dados em um serviço externo.

## Possíveis evoluções

- Separar claramente configuração, consultas, transformação e exportação dos dados.
- Adicionar validações de qualidade e mensagens de erro mais específicas.
- Registrar os parâmetros de execução sem incluir informações confidenciais nos logs.
- Documentar a estrutura do arquivo gerado e os indicadores exibidos pelo dashboard.
- Criar testes para validar contagens, totais e consistência dos dados extraídos.

## Status

Versão de trabalho do extrator operacional Newparts. O resultado depende do acesso ao ambiente SSAS e das configurações locais autorizadas.


## Vendas mensais e comparação com o ano anterior

O script diferencia duas saídas para não misturar períodos:

- **Série móvel dos últimos 12 meses:** usa `MovimentoVendaMESATUAL` no snapshot mais recente de cada mês, mantendo o rótulo `YYYY-MM` correspondente ao mês observado.
- **Totais da planilha em D-1:** consulta uma única data de referência (`hoje - 1 dia`) e soma os campos `MovimentoVendaJAN` a `MovimentoVendaDEZ` e `MovimentoVendaMESATUAL`, sempre com os filtros da marca e loja configuradas.
- **Comparação:** para o mês de referência, compara `MovimentoVendaMESATUAL` com o campo do mesmo mês do ano anterior (por exemplo, em outubro, `MovimentoVendaOUT`). Se os dados não existirem, ou se o total do ano anterior for zero, a variação percentual é apresentada como indisponível.

A consulta de validação não combina snapshots de datas diferentes. Se não houver registros para D-1, o programa informa a ausência de dados e não usa uma data anterior como fallback. A conexão real ao SSAS precisa estar disponível para validar os totais corporativos; testes locais simulados validam a lógica, não substituem a conferência no banco.

## Testes locais da lógica de vendas

Os testes de unidade usam respostas simuladas e não precisam se conectar ao SSAS:

```powershell
python -m unittest discover -s tests -v
```

Eles verificam a agregação de referência no D-1, o mapeamento do mês atual para o campo correspondente do ano anterior, o cálculo percentual, a seleção estrita da data e o uso de `MovimentoVendaMESATUAL` na série histórica. Os testes simulados não comprovam a disponibilidade nem os totais do SSAS corporativo.
