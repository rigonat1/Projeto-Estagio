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
- **Histórico mensal de vendas:** consulta os três últimos meses completos separadamente e o mês parcial do snapshot. O SSAS consolida o último snapshot disponível por produto no próprio servidor, retornando uma linha por produto/mês em vez de transferir todas as linhas diárias.
- **Conferência da planilha:** consulta no snapshot D-1 somente os campos mensais correspondentes aos três últimos meses completos e ao mês parcial atual, além de `MovimentoVendaMESATUAL`.
- **Comparação anual:** compara `MovimentoVendaMESATUAL` com o campo JAN–DEZ correspondente ao mesmo mês do ano anterior, calculando diferença absoluta e variação percentual.

Os campos efetivamente disponíveis dependem das medidas e dimensões acessíveis no ambiente SSAS e da versão do script.

## Fluxo do projeto

```text
SSAS / modelos de dados corporativos
                |
                v
src/extrator_newparts.py
                |
                v
dados/dados_newparts.js (arquivo gerado localmente)
                |
                v
dashboard/Dashboard_Giro_NewParts.html
```

O extrator prepara os dados; o dashboard HTML é a camada de visualização. O arquivo `dados/dados_newparts.js` é gerado localmente e está no `.gitignore` porque pode conter informações operacionais reais da empresa.

## Estrutura dos arquivos

```text
PROJETO_ESTAGIOV2/
├── .gitignore
├── README.md
├── requirements.txt
├── config_local.example.py   # modelo de configuração local
├── config_local.py           # configuração real; não versionar
├── src/
│   ├── extrator_newparts.py  # extrator SSAS -> dados_newparts.js
│   └── cache_local.py        # cache SQLite local
├── dashboard/
│   └── Dashboard_Giro_NewParts.html
├── dados/                    # planilhas, saída e auditorias; não versionar
├── cache/                    # banco SQLite gerado automaticamente; não versionar
├── docs/
│   ├── LEIA-ME.txt
│   ├── ALTERACOES_IDENTIDADE_VISUAL_FORTBRAS.txt
│   └── relatorios/
└── tests/
```

Os arquivos de dados e de configuração local ficam fora do controle de versão. A pasta `dados/` reúne a planilha de referência (`Base de preços - Menil.xlsx`), a saída `dados_newparts.js` e as auditorias em CSV. A pasta `docs/` concentra os guias e relatórios históricos; o código-fonte fica em `src/`.

## Requisitos

- Python instalado no computador.
- Dependências Python do projeto: instale com `pip install -r requirements.txt` (`pyadomd`, `pythonnet` e `openpyxl`).
- Cliente/assembly compatível do **Microsoft ADOMD.NET**, conforme a configuração do ambiente.
- Acesso de rede e permissão de leitura aos modelos SSAS utilizados pelo script.
- Arquivo local `config_local.py` com as configurações esperadas pelo extrator.

A instalação exata das dependências do ADOMD.NET pode variar conforme a versão do Python, do cliente e a configuração da máquina. Utilize a configuração homologada no ambiente em que o projeto será executado.

## Configuração local

O script importa as configurações do arquivo `config_local.py`. O estoque usa `CONN_ESTOQUE`; as consultas de vendas tentam primeiro `CONN_VENDA`. Se o cubo de vendas não aceitar os nomes de dimensões/medidas usados pelo extrator, o script registra o aviso e usa `CONN_ESTOQUE` como fallback. Esse arquivo deve existir localmente, mas **não deve ser adicionado ao Git**.

Copie o modelo `config_local.example.py` para `config_local.py` e preencha com as configurações autorizadas do seu ambiente:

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
   python .\src\extrator_newparts.py
   ```

4. Confira as mensagens exibidas no terminal para validar a conexão, a data D-1 exata, o histórico mensal móvel e a conferência dos campos mensais no snapshot D-1.
5. O resumo mensal móvel usa o escopo atual configurado no script (marca `Newparts` e loja `Menil.Cotia`). A série usa `MovimentoVendaMESATUAL` em cada snapshot mensal; a seção de conferência usa uma única data D-1 para somar os campos JAN–DEZ e comparar o mês atual com o mesmo mês do ano anterior.
6. Para consultar um produto pelo campo `DIM_PRODUTOS[CD_PRODUTO]`, execute, por exemplo:

   ```powershell
   python .\src\extrator_newparts.py --item AP100001
   ```

   A consulta individual exibe descrição, vendas mensais, curva contábil, valor financeiro pela medida `_R$ Estoque Disp` e quantidade em estoque (`EstoqueQuantItem`). Valores de venda `null` indicam que não houve dado retornado para aquele produto/mês e não são tratados como zero confirmado. Se o produto existir na dimensão, mas não houver registro de estoque no snapshot/escopo atual, os indicadores de estoque serão apresentados como indisponíveis, sem assumir que o saldo é zero.
7. Verifique se o arquivo `dados/dados_newparts.js` foi gerado/atualizado no local esperado pelo dashboard.
8. Abra `dashboard/Dashboard_Giro_NewParts.html` localmente para visualizar os dados.

### Cache local (SQLite)

O extrator utiliza `cache_local.py`, baseado em SQLite (biblioteca padrão do Python), para guardar **todas as consultas feitas ao SSAS**. O arquivo é criado automaticamente em `cache/newparts_cache.sqlite3`, ao lado dos scripts. Não é necessário instalar ou configurar outro servidor.

Como o cache funciona:

- **Consultas de estoque e posição:** snapshot D-1, posição da marca, resumo da filial, contagens de itens, itens por curva, descrição dos produtos, preço de fallback, totais de venda do snapshot e detalhes de item são gravados no SQLite.
- **Chave por consulta:** a chave do cache é derivada do próprio DAX, que já contém a data do snapshot. Por isso, uma nova posição D-1 gera automaticamente uma nova consulta; repetir a execução no mesmo snapshot lê o resultado local, sem tocar o banco de produção.
- **Validade:** as consultas gerais valem por 1 dia (`CACHE_VALIDADE_CONSULTAS_DIAS`), os meses fechados por 7 dias (`CACHE_VALIDADE_DIAS`), as categorias por 30 dias (`CACHE_VALIDADE_CATEGORIAS_DIAS`) e o comparativo das outras lojas por 1 dia (`CACHE_VALIDADE_LOJAS_DIAS`).
- **Mês parcial do snapshot:** também é gravado no cache, usando a data final do período na chave. O mês fechado continua usando o cache consolidado por mês.
- **Retenção:** entradas com mais de 90 dias (`CACHE_RETENCAO_DIAS`) são removidas no início da execução para o arquivo SQLite não crescer indefinidamente.
- **Falha no cache:** se o SQLite não puder ser lido ou gravado, a execução continua normalmente consultando o SSAS.
- **Versão:** ao alterar a regra de uma consulta, incremente a constante de versão correspondente (`CACHE_VERSAO`, `CACHE_VERSAO_CONSULTAS`, `CACHE_VERSAO_CATEGORIAS`, `CACHE_VERSAO_LOJAS`) para invalidar os resultados anteriores.

Opções de execução:

```powershell
# Execução normal: usa o cache válido e grava apenas o que faltar/vencer
python .\src\extrator_newparts.py

# Força nova consulta ao SSAS e substitui o cache (todas as chaves)
python .\src\extrator_newparts.py --atualizar-cache

# Não lê nem grava o cache nesta execução
python .\src\extrator_newparts.py --sem-cache

# Pode combinar a consulta individual de produto com a atualização do cache
python .\src\extrator_newparts.py --item AP100001 --atualizar-cache
```

Use `--atualizar-cache` quando o SSAS reprocessar a posição D-1 depois de uma execução já feita no mesmo dia; caso contrário, a segunda execução reutiliza o resultado gravado.

O cache contém dados operacionais extraídos do SSAS; mantenha a pasta `cache/` local e fora de repositórios compartilhados.

### Categoria do item (filtro do dashboard)

O dashboard possui um filtro **Categoria**, separado do seletor **Agrupador em foco** (que usa `DIM_PRODUTOS[DS_AGRUPADOR]`). A categoria de cada item vem de `DIM_GESTOR_COMPRAS[DS_CATEGORIA]`, ligada pelo `ID_GESTOR_COMPRAS` do produto:

- A consulta usa apenas os IDs Fortbras já retornados pela busca de estoque (portanto, já filtrados por `MARCA` e `LOJA`), sem varrer a fato novamente.
- Quando o gestor de compras não possui categoria válida (`N/A`, `-1`, vazio), o extrator usa `DIM_PRODUTOS[DS_CATEGORIA]` como contingência; se ambas falharem, o item aparece como `Sem categoria`.
- O de-para é salvo no mesmo SQLite em uma chave própria, com validade de 30 dias (`CACHE_VALIDADE_CATEGORIAS_DIAS`). Assim, a categoria não aumenta o custo das consultas de vendas e só é reconsultada quando expira ou quando `--atualizar-cache` é informado.
- Itens sem categoria permanecem no dashboard e podem ser isolados escolhendo `Sem categoria` no filtro.

Se ocorrer uma falha de conexão, verifique o acesso à rede corporativa, as permissões do usuário, o cliente ADOMD.NET e os parâmetros definidos em `config_local.py`.

## Proteção de arquivos locais

O `.gitignore` deve manter fora do repositório, no mínimo:

- `config_local.py` e arquivos de ambiente;
- `dados/dados_newparts.js` e outras extrações reais;
- planilhas, bancos de dados locais, logs, caches e ambientes virtuais.

Para verificar se os principais arquivos continuam ignorados, execute:

```powershell
 git check-ignore -v config_local.py
 git check-ignore -v dados/dados_newparts.js
 git check-ignore -v "dados/Base de preços - Menil.xlsx"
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

- **Série móvel:** usa `MovimentoVendaMESATUAL` no snapshot mais recente de cada mês, mantendo o rótulo `YYYY-MM`. O loop consulta os três últimos meses completos e, separadamente, o mês parcial do snapshot. O SSAS retorna apenas o último registro por produto em cada período.
- **Totais da planilha em D-1:** consulta uma única data de referência (`hoje - 1 dia`) e soma apenas os campos JAN–DEZ correspondentes à janela móvel dos três meses completos e ao mês parcial atual, além de `MovimentoVendaMESATUAL`.
- **Comparação:** para o mês de referência, compara `MovimentoVendaMESATUAL` com o campo do mesmo mês do ano anterior (por exemplo, em outubro, `MovimentoVendaOUT`). Se os dados não existirem, ou se o total do ano anterior for zero, a variação percentual é apresentada como indisponível.

A consulta de validação não combina snapshots de datas diferentes. Se não houver registros para D-1, o programa informa a ausência de dados e não usa uma data anterior como fallback. A conexão real ao SSAS precisa estar disponível para validar os totais corporativos; testes locais simulados validam a lógica, não substituem a conferência no banco.

## Testes locais da lógica de vendas

Os testes de unidade usam respostas simuladas e não precisam se conectar ao SSAS:

```powershell
python -m unittest discover -s tests -v
```

Eles verificam a agregação de referência no D-1, o mapeamento do mês atual para o campo correspondente do ano anterior, o cálculo percentual, a seleção estrita da data e o uso de `MovimentoVendaMESATUAL` na série histórica. Os testes simulados não comprovam a disponibilidade nem os totais do SSAS corporativo.

> **Observação:** parte dos testes de `tests/` referencia funções de versões anteriores do extrator (cache configurável, categorias e comparativo entre lojas) que ainda não estão em `src/extrator_newparts.py`. Esses casos aparecem como erro até a reconciliação entre código e testes; os testes de pricing, cache básico e vendas seguem válidos.


## Validação de preços pela referência de Cotia

O extrator usa `dados/NEW PARTS ESTAGIO - Margem.csv` (incluído na pasta de dados do projeto) como fonte oficial para os campos de preço. A comparação é feita entre o código `CD_PRODUTO` do SSAS e a coluna C da referência, preservando o código como texto e seus zeros à esquerda.

- Coluna M: preço de compra/custo unitário.
- Coluna N: preço cheio utilizado no dashboard.
- Coluna O: preço líquido com 20% de desconto.
- Coluna P: margem da referência.

Quando o código não tiver uma correspondência única e válida, o extrator não estima nem reaproveita o preço do banco: preço cheio, preço líquido e margem ficam indisponíveis, e o dashboard bloqueia sugestões de alteração para aquele item. A execução do extrator gera `dados/auditoria_precos_cotia.csv`, com o preço disponível no banco, os valores de referência e a diferença entre eles.

## Referência de preços e cálculo das margens

A referência é relacionada item a item pelo código do produto do SSAS (`CD_PRODUTO`) com a coluna C da planilha. O código é tratado como texto para preservar zeros à esquerda. O CSV `dados/NEW PARTS ESTAGIO - Margem.csv` incluído no projeto é utilizado por padrão. Se houver uma versão `NEW PARTS ESTAGIO - Margem.xlsx` ou `.xlsm` na pasta `dados/`, ela terá prioridade. Para leitura de `.xlsx`/`.xlsm`, instale `openpyxl` (`pip install openpyxl`).

Mapeamento e regra:

- **B:** filial/empresa (a linha precisa identificar Cotia).
- **C:** código do produto.
- **M:** custo de compra.
- **N:** preço cheio.
- **O:** preço líquido, recalculado como `N × 0,80` e arredondado para centavos.
- **P:** margem, recalculada como `(O − M) ÷ O` e arredondada ao percentual inteiro para reproduzir a apresentação da planilha.

A auditoria registra os valores originais de O/P ao lado dos valores recalculados. Códigos ausentes, duplicados ou com custo/preço inválido não recebem preço/margem estimados, e o dashboard mantém as sugestões de alteração bloqueadas para esses itens.

**Conferência realizada nesta versão:** o arquivo `dados/NEW PARTS ESTAGIO - Margem.csv` contém 3.993 registros de Cotia, 3.991 códigos com valores válidos e nenhum código duplicado. Na base `dados/dados_newparts.js` incluída no pacote, foram encontradas 907 correspondências e 240 itens sem correspondência na coluna C. A relação completa está em `dados/itens_sem_correspondencia_newparts.csv`; a auditoria item a item está em `dados/auditoria_margens_newparts.csv`. O extrator preserva a consulta ao SSAS e atualiza preço cheio, custo e margem a partir da referência sempre que houver correspondência única e válida.

## Atualização do dashboard e comparativo entre lojas Menil

A versão atual do dashboard calcula o **preço cheio mínimo** para Menil.Cotia a partir do custo unitário, da margem mínima configurada e do fator de preço líquido de 80%:

```text
Preço cheio mínimo = Custo unitário ÷ (1 − margem mínima) ÷ 0,80
```

O extrator também consulta, no mesmo snapshot D-1, estoque, CMV, curva contábil e o histórico de vendas das demais lojas cujo nome contém `Menil`. A consulta é complementar: se essa consulta falhar, a extração de Cotia continua e o dashboard informa que o comparativo ainda não está disponível. Nenhum dado de loja é simulado.

O histórico usa os campos `MovimentoVendaJAN` a `MovimentoVendaDEZ` de `FAT_ESTOQUE_RUPTURA`, que representam uma janela móvel de 12 meses completos: em um snapshot de dezembro/2026, `MovimentoVendaJAN` a `MovimentoVendaNOV` trazem 2026 e `MovimentoVendaDEZ` traz 2025. O mês do snapshot é parcial e vem de `MovimentoVendaMESATUAL`.

O dashboard apresenta, para cada outra loja própria, **estoque, vendas dos últimos 3 meses, vendas de 12 meses, última venda, cobertura em dias, curva e ação sugerida**. A transferência só é recomendada quando o destino tem venda recente e recorrente e espaço real de estoque (cobertura abaixo de 75% da meta), e quando Cotia mantém saldo após a reserva mínima. Sem essa combinação, o dashboard avalia o ajuste de preço: reduz no máximo `CFG.limiteReducao` (5%), nunca abaixo do piso de margem de 22%, e bloqueia a redução quando o estoque de Cotia está em nível de segurança ou quando as vendas estão acelerando. O registro no dashboard é apenas um plano de análise; não movimenta estoque no ERP.

O arquivo `dados/dados_newparts.js` gerado nesta versão contém a posição de Menil.Cotia no snapshot D-1 e o comparativo das outras lojas Menil, incluindo o histórico mensal de vendas por SKU. O comparativo é armazenado em cache SQLite com validade de 1 dia e pode ser forçado com `--atualizar-cache`.

A planilha complementar `dados/Analise_Pricing_Newparts_Menil_Cotia.xlsx` contém resumo, SKUs, premissas editáveis e uma aba preparada para receber o comparativo real das lojas. Os valores de VMD/cobertura posteriores no acompanhamento do dashboard são estimativas registradas para acompanhamento, não dados de retorno automático do BI.



## Pricing em duas fontes (Base de preços - Menil + SSAS)

O extrator segue uma regra de prioridade para impedir que preços antigos ou divergentes sejam usados sem validação:

1. **Fonte principal:** `dados/Base de preços - Menil.xlsx`, localizada na pasta de dados do projeto. A chave de junção é o `ID_FORTBRAS` do item contra a coluna `BU` da planilha (`ID_FORTBRAS`). A coluna `C` (`CÓD`) é apenas o código ERP exibido no dashboard.
2. **Validação da correspondência:** o identificador precisa aparecer uma única vez e ter custo (`AW`/`PRE.CUS`), preço cheio (`BG`/`PREVE4`) e preço líquido (`BH`/`pvd com 20%`) válidos. A margem é calculada sobre o preço líquido: `(BH - AW) / BH`.
3. **Fallback:** somente os identificadores ausentes, duplicados ou com valores obrigatórios inválidos são consultados no SSAS. A consulta é filtrada por `CD_IDFORTBRAS` e busca `DIM_PRODUTOS[VL_PRECO_BRUTO]`; o custo unitário é calculado pela posição de estoque (`Vlr_Estoque / EstoqueQuantItem`).
4. **Ambiguidade:** se o SSAS retornar mais de um preço diferente para o mesmo identificador, o extrator não escolhe arbitrariamente. O preço fica sem fonte suficiente e aparece na auditoria para conferência.
5. **Saída:** `dados/dados_newparts.js` recebe os campos e a origem de cada preço/custo. O HTML apenas apresenta o resultado; ele não abre arquivo Excel nem conecta diretamente ao banco.

### Fluxo da busca

```text
ID_FORTBRAS do item
   |
   v
dados/Base de preços - Menil.xlsx (coluna BU)
   |
   +-- correspondência única e válida --> usar AW/BG/BH (margem = (BH - AW) / BH)
   |
   +-- ausente / duplicada / inválida --> consultar SSAS pelo ID Fortbras
                                            |
                                            +-- um preço consistente + custo --> usar fallback SSAS
                                            +-- dados ausentes/ambíguos --> sinalizar sem fonte suficiente
   |
   v
dados/dados_newparts.js --> Dashboard HTML
```

O SSAS utilizado pelo extrator é um modelo analítico consultado por DAX/ADOMD.NET. Portanto, a regra de fallback do projeto não é um `JOIN` SQL direto entre bancos relacionais. Para tabelas relacionais em dois bancos SQL Server na mesma instância, o padrão é `Banco.Schema.Tabela`; entre servidores diferentes, é necessário configurar um Linked Server ou outro mecanismo de acesso autorizado.

**Importante:** depois de atualizar `dados/Base de preços - Menil.xlsx`, execute o extrator no ambiente corporativo para consultar os identificadores que não tenham correspondência válida na planilha e renovar a posição D-1. Sem essa execução, os itens pendentes ficam identificados como `AGUARDANDO_FALLBACK_SSAS`.
