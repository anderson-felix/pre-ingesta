# Pré-ingestão local para Databricks

Execute o fluxo pelo **index.ipynb** e edite os parâmetros no **config.xlsx**. O fluxo prepara arquivos localmente antes da ingestão no Databricks. Os quatro notebooks originais permanecem intactos em `etl_pre_ingesta/`, exclusivamente como referência.

## Instalação e execução

Requer Python **3.10 ou superior** (validado aqui com Python 3.12.14 em Windows). No PowerShell, na raiz que contém este README:

```powershell
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-notebook.txt
.\.venv\Scripts\python.exe -m ipykernel install --user --name pre-ingesta --display-name "Pré-ingestão"
.\.venv\Scripts\python.exe -m jupyterlab index.ipynb
```

Selecione o kernel **Pré-ingestão** e execute as duas células Python. Inicie o Jupyter na raiz do projeto ou numa subpasta. O notebook procura o `config.xlsx` mais próximo entre o diretório atual e seus ancestrais. Caminhos relativos partem da **pasta da planilha**, independentemente do diretório de execução. Se o launcher `py` não estiver instalado, use o caminho de um Python instalado.

A planilha operacional aponta para um compartilhamento de rede. Revise as origens, os destinos e a competência antes de executar. Para testar com dados locais, use a planilha **config.example.xlsx** e os comandos abaixo.

```powershell
.\.venv\Scripts\python.exe examples/generate_demo.py
.\.venv\Scripts\python.exe -m pre_ingesta config.example.xlsx
```

O exemplo usa apenas `examples/inbox` e `examples/output`. `generate_demo.py` cria CSV Windows-1252, dois XLSX e um TXT **sintéticos**, sem executar o fluxo. MDB fica vazio no exemplo para não exigir um driver Access no primeiro uso. Os testes copiam essa configuração para um diretório temporário e não executam a configuração de rede.

Para execução agendada por terminal, a mesma implementação está disponível sem Jupyter:

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m pre_ingesta config.xlsx
```

Sem argumento, `python -m pre_ingesta` usa `config.xlsx` do diretório atual. Para executar outra planilha, passe seu caminho, por exemplo `python -m pre_ingesta parcial.xlsx`. Chamadas antigas com um caminho `.json` explícito continuam funcionando. O notebook e o terminal sem argumento leem apenas o Excel.

O terminal retorna código 1 se o resumo contiver falhas; erros globais também propagam exceção. O notebook exibe o resumo completo e levanta erro quando há falhas. Avisos, inclusive ausência de entradas, produzem `status=warning`, nunca sucesso integral sem explicação. Não há instalação de pacotes nem alteração de parâmetros dentro do notebook.

## Organização

| Arquivo | Responsabilidade |
|---|---|
| `index.ipynb` | Localizar configuração e chamar `run` |
| `pre_ingesta/excel_config.py` | Leitura das abas, seleção de linhas ativas e conversão dos valores do Excel |
| `pre_ingesta/config.py` | Validação de tipos, caminhos e opções |
| `pre_ingesta/discovery.py` | Descoberta determinística e exclusões |
| `pre_ingesta/history.py` | Último sucesso, última tentativa, assinaturas e intenção de publicação |
| `pre_ingesta/common.py` | Cabeçalhos, CSV, competência, fingerprints, escrita segura e locks |
| `pre_ingesta/converters.py` | Conversores CSV, Excel, MDB e TXT |
| `pre_ingesta/extract_mdb.ps1` | Extração OLEDB e exportação de cada tabela com Windows PowerShell |
| `pre_ingesta/metadata.py` | Leitura completa em streaming, inferência e contrato de metadados |
| `pre_ingesta/orchestrator.py` | Preflight global, execução, publicação, logs e resumo |
| `tests/` | Testes sintéticos, contrato PowerShell e integração MDB optativa |

## Configuração

### Como processar um ou dois arquivos

1. Abra `config.xlsx`. Em `settings`, confira `mes_ref` na coluna `valor` se for processar arquivos mensais.
2. Mantenha apenas as linhas desejadas ou marque `Não` na coluna `ativo` das demais. **Filtrar ou ocultar linhas no Excel não as desativa.** Uma linha preenchida com `ativo` em branco ou sem essa coluna fica ativa.
3. Se quiser preservar os catálogos atuais, desative também as linhas de `metadata-builder` ou omita essa aba. Um catálogo ativo é regenerado e exclui as saídas de conversões retiradas da seleção. Os arquivos já publicados permanecem no disco.
4. Salve a planilha e execute as duas células do notebook. Confira `found`, `skipped` e `failures` no resumo.

Não há quantidade mínima de arquivos por tipo. O leitor ignora linhas em branco e aceita abas ausentes, vazias ou só com cabeçalho. Uma única aba de conversão com uma linha válida é suficiente. Para selecionar exatamente um arquivo, informe seu caminho em vez de uma pasta ou um padrão com curingas.

### Como preencher a planilha

Use a primeira linha preenchida para os cabeçalhos. Pode reordenar abas e colunas. Em `settings`, cada linha contém `parametro` e `valor`. A coluna `descricao` serve de orientação. Nas outras abas principais, cada linha representa uma tarefa (job) com um `id` estável e único entre as linhas ativas. A validação ocorre antes de criar saídas, histórico ou logs.

| Aba | Campos principais |
|---|---|
| `settings` | Opções globais. Se omitir a aba, os caminhos padrão são `./state/processing_history.json` e `./logs`, sem filtro de mês global. |
| `csv-encoding-conversor` | `id`, `source_path`, `final_path`, `encoding`, `delimiter`, `have_mes_ref` |
| `mdb-to-csv` | `id`, `source_path`, `final_path`, `tabs`, `have_mes_ref` |
| `xlsx-to-csv` | `id`, `source_path`, `final_path`, `tabs`, `have_mes_ref` |
| `txt-tunnel` | `id`, `source_path`, `final_path`. A opção `have_mes_ref` é facultativa. |
| `metadata-builder` | `id`, `source_path` ou `source_paths`, `final_path` e `output_filename` |

Use valores diretos nas células de configuração. O leitor rejeita fórmulas e erros do Excel. Para campos lógicos, escolha **Sim** ou **Não**. Também são aceitos os valores lógicos do Excel, `true`/`false` e `1`/`0`. Para listas (`tabs`, `source_paths`, `extensions`, `mdb_providers` e `fields`), separe os itens por **Alt+Enter** ou por ponto e vírgula na mesma célula. Uma célula opcional vazia usa o padrão do campo.

Exemplo de uma planilha com apenas a aba `csv-encoding-conversor` e um arquivo sem competência no nome.

| ativo | id | source_path | final_path | encoding | delimiter | have_mes_ref |
|---|---|---|---|---|---|---|
| Sim | clientes | ./entrada/clientes.csv | ./saida | windows-1252 | ; | Não |

A planilha de exemplo também mostra as abas opcionais `txt_formats` e `overrides`. Cada regra aponta para um `id` de `metadata-builder` pela coluna `job_id`. Regras de catálogos ausentes ou inativos ficam fora da execução.

### Parâmetros gerais

`settings` define os parâmetros globais. Os CSVs de dados usam **UTF-8 sem BOM e vírgula**. Todos os campos dos CSVs de dados, inclusive cabeçalhos e valores vazios, ficam entre **aspas duplas**. Aspas dentro de um valor são duplicadas, conforme o formato CSV: `"texto, com ""aspas"""`. Os CSVs de metadados usam vírgula e são gravados sem aspas duplas. Se um valor do catálogo contiver vírgula, aspas duplas ou quebra de linha, o gerador informa o erro e preserva o catálogo anterior. O arquivo de metadados pode usar UTF-8 com BOM por meio de `output_encoding` na aba `metadata-builder`. Os nomes de colunas reservadas devem estar normalizados e ser distintos. A opção `continue_on_error=Sim` permite continuar após falhas e publicar o catálogo parcial. O valor `Não` interrompe o fluxo após o primeiro erro.

Ao atualizar o código, reinicie o kernel do notebook e execute as duas células. O histórico permite reprocessar os TXT e as saídas cujo nome mudou. Os catálogos são gerados a cada execução válida.

Cada job de conversão exige `id`, `source_path` e `final_path`. CSV, XLSX e MDB exigem também `have_mes_ref`. Para CSV, `encoding` e `delimiter` descrevem a **entrada**, não a saída. `source_path` aceita arquivo, glob (`*`, `?`, classes e `**` recursivo) ou pasta (busca recursiva filtrada por extensão). Um glob que corresponda somente a diretórios deve usar `/**/*` para selecionar seus arquivos. Ordenação e deduplicação são feitas pelo caminho completo normalizado.

No Windows, digite os caminhos como aparecem no Explorador de Arquivos, por exemplo `C:\Dados\Entrada\*.csv`, `\\servidor\share\Entrada\*.csv` ou `//servidor/share/Entrada/*.csv`. Compartilhamentos precisam estar acessíveis à conta que executa o processo; agendadores podem não enxergar unidades mapeadas interativamente. Em outro sistema, configure os caminhos montados desse ambiente; caminhos Windows não são reinterpretados como relativos. Nenhuma autenticação de rede é feita pela aplicação.

Uma única barra inicial (`\servidor\share`) não é UNC: é um caminho enraizado sem unidade. Esse formato, assim como `C:pasta`, é rejeitado para evitar resolução no lugar errado. O prefixo longo Windows `\\?\C:\...` ou `\\?\UNC\servidor\share\...` é aceito; o `?` desse prefixo não conta como glob. Um curinga real no destino continua proibido e a mensagem de erro identifica seção, ID e caminho.

Na configuração operacional, o MDB `FIP_BRA_202608_30092026.mdb` usa a regex `^FIP_BRA_(?P<mes_ref>[0-9]{6})_[0-9]{8}$` para obter **202608**. O fluxo cataloga os arquivos finais de `Mensal` e `Mappings` por extensão. Em `Self_Ingesta`, `txt_file_metadata.csv` descreve os arquivos TXT e `csv_file_metadata.csv` descreve os arquivos CSV, incluindo os gerados a partir de Excel e MDB.

Origem e destino equivalentes são rejeitados. A própria planilha de configuração, arquivos temporários do Excel (`~$`), diretórios/arquivos `.preingesta-*`, arquivos `.tmp`, `.lock`, `.partial`, `.staging`, logs, histórico, metadados atuais e anteriormente registrados e todas as pastas de saída dos conversores são excluídos da descoberta de fontes. Pastas de logs e histórico devem ficar fora dos destinos de dados. Mantenha diretórios de entrada separados dos finais.

Padrões sobrepostos para a mesma origem, nomes derivados em colisão, destinos pertencentes a outro job e arquivos de destino preexistentes sem dono no histórico produzem erro antes da publicação. Conflitos de destino ou de padrões bloqueiam a publicação da extensão afetada na pasta. Para uma migração inicial, mova os arquivos sem histórico para uma quarentena **fora dos escopos ativos**.

### Seleção e nomes

Excel e MDB geram um CSV por aba ou tabela. O nome começa com o `prefix` opcional seguido do nome da aba ou tabela. Com `have_mes_ref=Sim`, o fluxo acrescenta a competência antes de `.csv` usando `mes_ref_separator` (padrão `_`). Por exemplo, a aba `PREMIOS` com `prefix` igual a `BRA_` gera `BRA_PREMIOS_202608.csv` e aparece no catálogo como `BRA_PREMIOS.csv`. Com `have_mes_ref=Não`, gera `BRA_PREMIOS.csv`. A coluna `nome_arquivo` identifica a origem completa, como `Base_RVNE_202608.xlsx`.

Antes de gravar os arquivos, o fluxo limpa o nome-base completo, incluindo o prefixo opcional. Remove acentos e pontuação, troca cada sequência de espaços por `_` e conserva letras, números e sublinhados. O ponto separa o nome da extensão. Por exemplo, `Fluxo Mov. PSL e PDR Congênere 202608.csv` com prefixo `BRA_` gera `BRA_Fluxo_Mov_PSL_e_PDR_Congenere_202608.csv`. A seleção das origens continua usando os nomes originais. Se dois arquivos resultarem no mesmo destino, o fluxo aponta a colisão antes da publicação.

Para prefixar o próprio catálogo, preencha `prefix` no job `metadata-builder`. Ao trocar o prefixo ou migrar da convenção `arquivo__aba.csv` ou de um nome anterior à limpeza, o fluxo preserva os arquivos anteriores no destino. Depois de confirmar a nova publicação, o catálogo usa os novos nomes.

Em `tabs`, digite o nome de uma aba ou tabela, uma lista como `BASE_PREMIOS; BASE_SINISTROS` ou `*` para selecionar todas. Não se pode combinar `*` com nomes explícitos ou repetir nomes. A seleção de abas Excel exige a capitalização original. No MDB, a seleção aceita diferenças de maiúsculas e minúsculas e usa o nome da tabela do Access na saída. Um nome inexistente mostra a lista disponível. Para MDB, `*` seleciona somente tabelas do tipo `TABLE`, excluindo nomes de sistema `MSys`, `USys` e `~`.

| Fonte | Saída |
|---|---|
| `balancete_202601.csv` | `balancete_202601.csv` |
| `RVNE_IBNR_202602.xlsx`, aba `BASE_PREMIOS` | `BASE_PREMIOS_202602.csv` |
| `FIP_SUSEP_202603.mdb`, tabela `GRUPO_RAMOS` | `GRUPO_RAMOS_202603.csv` |
| `Memoria_calculo_emitidas_202601.txt` | Mesmo nome original |

Caracteres inválidos em nomes Windows de abas/tabelas são substituídos por `_` e espaços/pontos finais são removidos. Se duas origens produzirem o mesmo nome na mesma pasta, o preflight registra a colisão antes da publicação. Prefixos distintos permitem publicar abas ou tabelas homônimas.

### Cabeçalhos e colunas de controle

CSV, Excel e MDB usam **uma única normalização**: remover acentos, trocar sequências não alfanuméricas por `_`, remover `_` das extremidades e preservar capitalização. Nomes vazios recebem `coluna_<posição>`. Duplicatas, inclusive diferenças apenas de capitalização, recebem sufixos numéricos determinísticos, evitando colisões com outros nomes originais (`A, A, A_2` vira `A, A_3, A_2`). O mapeamento posicional é salvo no histórico e no evento de publicação do log. Um cabeçalho totalmente vazio/inutilizável é erro; não se tenta adivinhar outra linha de cabeçalho.

Cada linha convertida recebe, ao final, `nome_arquivo` (nome original completo, com extensão e sem caminho) e, quando habilitado, `mes_ref`. As colunas de controle aceitam variações de capitalização, usam a grafia configurada na saída e têm seus valores validados em todas as linhas. Duas colunas correspondentes ao mesmo controle ou um valor conflitante geram erro. Com `have_mes_ref=Não`, uma coluna como `MES_REF` pertence aos dados de negócio e conserva a grafia normalizada e os valores da origem.

O CSV é processado em streaming com `csv.reader` e `strict=True`. O leitor preserva aspas, campos multilinha, acentos, `NA`, `NULL`, zeros à esquerda e precisão textual. Campos ausentes ou excedentes, linhas vazias estruturais e aspas inválidas detectadas pelo parser interrompem a conversão antes da publicação.

Nos dois CSVs de sinistros da BRE, `encoding` com o valor `auto` usa a marca de codificação (BOM) quando presente. Sem BOM, tenta UTF-8 e, se a decodificação falhar, relê o arquivo desde o início em Windows-1252. A codificação usada aparece em `source_encoding` no log de publicação. Na leitura legada, cada byte sem caractere atribuído, como `0x81`, é preservado como o código Unicode correspondente (`U+0081`). O resumo registra um aviso com a quantidade por byte. Um encoding explícito continua exigindo decodificação estrita.

### Competência

Na aba `settings`, preencha o `valor` de `mes_ref` com seis dígitos no formato `AAAAMM`, por exemplo `202608`. O mês deve estar entre `01` e `12`. Nos jobs com `have_mes_ref=Sim`, informe o nome-base em `source_path`. O fluxo acrescenta `_AAAAMM` antes da extensão no momento da busca.

Nos quatro conversores (CSV, XLSX, MDB e TXT), `mes_ref_separator` define o texto entre o nome-base e a competência. Em branco, o padrão é `_`. Use `<vazio>` para juntar o nome e o mês, ou `<espaço>` para separá-los por um espaço. Assim, `Fluxo Mov. PSL e PDR Congênere.csv` corresponde a `Fluxo Mov. PSL e PDR Congênere 202608.csv` quando você usa `<espaço>`. A mesma regra seleciona o modelo de cabeçalho quando o arquivo do mês falta. Em um padrão explícito com `{mes_ref}`, escreva o separador no próprio padrão. Quando presente, `mes_ref_regex` define como extrair a competência do nome encontrado.

| Nome em `source_path` | Arquivo procurado para `202608` |
|---|---|
| `LA_BRA_BALANCETE_MOV_RAMO_RC.csv` | `LA_BRA_BALANCETE_MOV_RAMO_RC_202608.csv` |
| `Base_RVNE.xlsx` | `Base_RVNE_202608.xlsx` |
| `FIP_BRA_{mes_ref}_????????.mdb` | `FIP_BRA_202608_` seguido da data de oito dígitos e de `.mdb` |

Para o próximo fechamento, altere apenas `settings.mes_ref` nos fluxos que usam a competência global. Caminhos antigos com sufixo `_YYYYMM` também são aceitos e esse sufixo é substituído na busca. Em pastas ou globs, somente arquivos da competência selecionada são processados. Cada CSV convertido registra a competência do arquivo na coluna de controle configurada.

Se a competência estiver no meio do nome, use `{mes_ref}` nessa posição e configure `mes_ref_regex` para extrair o mês do nome real. No FIP, a expressão `^FIP_BRA_(?P<mes_ref>[0-9]{6})_[0-9]{8}$` permite que a data final varie entre fechamentos.

Jobs com `have_mes_ref=Não` usam a busca original. Para TXT, a opção mensal é facultativa. Configurações anteriores que omitem `settings.mes_ref` continuam extraindo a competência dos nomes encontrados, pelo sufixo ou pela regex do job.

Quando falta a origem de um job com `have_mes_ref=Sim`, o fluxo procura na pasta de origem outro arquivo compatível com o padrão do job. A busca começa no mês anterior mais recente e, se necessário, segue pelos meses posteriores em ordem crescente. O primeiro arquivo com cabeçalho utilizável fornece as colunas. Por exemplo, se a competência for `202608` e só existir `Balancete_202607.csv`, o fluxo publica `Balancete_202608.csv` com o cabeçalho e zero registros. O prefixo configurado também se aplica. O log registra o caminho do modelo em `header_template` e a contagem em `record_count`.

Para Excel e Access, a saída só com cabeçalho tem o mesmo nome que o CSV da competência solicitada. Por exemplo, duas remessas `FIP_BRA_{mes_ref}_????????.mdb` com datas finais distintas geram o mesmo nome para uma dada tabela e competência. Quando chega a remessa real, a próxima execução substitui o cabeçalho pelos dados. Uma publicação real já confirmada para a competência é preservada se sua origem for posteriormente removida.

O catálogo inclui as saídas vazias. Para TXT mensal declarado como `has_header=Não` em `txt_formats`, o cabeçalho vem de `fields`. Se a pasta não tiver nenhum arquivo de outra competência compatível, o job registra um aviso e não gera uma saída sem colunas conhecidas.

### Excel

O conversor usa `pandas.ExcelFile` com o motor openpyxl para carregar cada aba selecionada do XLSX. A largura inclui as colunas com dados em qualquer linha. Quando falta um título na primeira linha, a coluna recebe o nome posicional do fluxo, como `coluna_3`. Para processar um arquivo `.xls`, salve-o primeiro como `.xlsx`.

Cada job define como tratar fórmulas e erros em `formula_policy`.

- `reject` (padrão) rejeita fórmulas e células com erro.
- `cached` usa o resultado salvo no XLSX e interrompe a conversão se faltar o resultado ou se houver erro em uma célula.
- `"cached_or_blank"` usa o resultado salvo quando disponível. Nas linhas de dados, erros do Excel como `#N/A` e `#DIV/0!` e fórmulas sem resultado salvo viram campos vazios. A publicação segue com um aviso por aba afetada. O resumo e o histórico registram em `excel_issues` a contagem por motivo e até cinco endereços por motivo, como `CAT_LOSSES!I521`.

Todas as opções rejeitam fórmulas e erros no cabeçalho. O conversor não recalcula fórmulas nem verifica se o resultado salvo está atualizado. Para preencher valores ausentes, corrija ou recalcule a planilha no Excel, salve e execute o fluxo novamente.

Texto permanece texto, inclusive códigos com zeros à esquerda e os literais `NA` e `NULL`. Células vazias viram campos vazios, booleanos viram `true`/`false` e datas/horas nativas usam ISO. Números usam a representação entregue pela biblioteca. **Precisão ou zeros já perdidos em células numéricas não podem ser recuperados**. Formatação visual monetária não é aplicada automaticamente.

Para identificadores numéricos de largura conhecida, preencha `column_formats` com `Codigo=000000`. Use uma regra por linha na mesma célula ou separe as regras por ponto e vírgula. Chaves são cabeçalhos **originais**, a regra se aplica a cada aba selecionada e exige que a coluna exista em cada uma delas; use jobs separados quando as estruturas diferirem. A máscara só preenche inteiros não negativos com zeros à esquerda; não trunca valores nem recupera dígitos perdidos. Valores textuais são preservados. Outros formatos são rejeitados. Para valores monetários exatos, prefira células textuais na origem e override `String` nos metadados.

Uma aba apenas com cabeçalho gera CSV válido com zero registros. Uma aba sem cabeçalho utilizável falha. Linhas totalmente vazias após a conversão são ignoradas.

### MDB em Windows

Exemplo de preenchimento de uma linha de `mdb-to-csv`.

| id | source_path | final_path | tabs | have_mes_ref | mdb_architecture |
|---|---|---|---|---|---|
| fip_susep | ./examples/inbox/FIP_SUSEP_*.mdb | ./examples/output/FILES/MENSAL | GRUPO_RAMOS; MOV_RAMOS | Sim | x86 |

Por padrão, o processo usa Windows PowerShell x86 e tenta `Microsoft.Jet.OLEDB.4.0`, `Microsoft.ACE.OLEDB.12.0` e `Microsoft.ACE.OLEDB.16.0`, nessa ordem. Para ACE 64 bits, selecione `x64` em `mdb_architecture` e informe em `mdb_providers` os provedores ACE instalados. O Python pode ser x64 enquanto o subprocesso PowerShell é x86.

O backend localiza o Windows PowerShell em SysWOW64/System32 (ou Sysnative quando necessário), verifica sua existência e confirma `[IntPtr]::Size` no processo filho. Antes de extrair, tenta abrir a conexão **somente para leitura** com os provedores configurados nessa arquitetura. A indisponibilidade mostra arquitetura/provedores e erro de conexão, orientando instalar o Jet/ACE compatível ou ajustar a configuração. Não instala drivers nem altera políticas persistentes do sistema. A chamada usa `-ExecutionPolicy Bypass` apenas no processo filho para permitir o script local fornecido.

O Python repassa os caminhos e as seleções da planilha ao PowerShell por um JSON temporário. O extrator verifica cada tabela no schema do Access, lê uma tabela por vez com `OleDbDataAdapter.Fill` e grava o CSV intermediário com `Export-Csv`. Decimais usam ponto, datas usam ISO e tabelas vazias produzem apenas o cabeçalho. Como no notebook original, o PowerShell representa campos binários preenchidos pelo texto `System.Byte[]`. O conteúdo dos bytes fica no MDB. O escritor Python aplica os nomes de colunas e a competência configurados antes da publicação. Uma falha em qualquer tabela selecionada interrompe a publicação daquela origem.

O fluxo foi validado em Windows PowerShell x86 com um MDB sintético e o provedor Jet 4.0. A validação cobriu seleção por nome, campo binário, tabela vazia, colunas de controle e repetição incremental.

### TXT

O `txt-tunnel` grava os TXT com pipe (`|`), inclusive os cabeçalhos gerados para meses sem origem. O campo `delimiter` de `txt_formats` descreve a entrada. Sem configuração, o fluxo identifica pipe, tabulação, ponto e vírgula ou vírgula no cabeçalho. O catálogo lê a saída publicada com pipe.

O fluxo remove delimitadores excedentes no fim dos registros. Por exemplo, `ID|Nome|` e `1|Maria|` passam a `ID|Nome` e `1|Maria`. Campos vazios intermediários são preservados. Se a última coluna prevista pelo cabeçalho ou por `fields` estiver vazia, o fluxo escreve `1|""`. Campos com pipe literal usam aspas. Arquivos que já usam pipe conservam a grafia dos demais campos e as quebras de linha.

## Histórico e reprocessamento

O histórico em JSON versionado (`version=1`) mantém entradas por hash de processador, ID do job e caminho completo normalizado da origem. A identidade efetiva inclui também a assinatura da configuração e a seleção registrada. Há `last_success`, `last_attempt` e, durante publicação, `pending_publication`. São registrados run ID, processador/versão, origem/nome, `st_mtime_ns` sem arredondamento, bytes, configuração efetiva/assinatura, UTC, status, erro, saídas, aba/tabela, mapeamentos de cabeçalho e contagem de linhas quando disponível (TXT usa `null`).

Para UNC, a comparação de caminhos é lexical: normaliza caminho absoluto/capitalização sem consultar `Path.resolve()` no servidor. Isso evita que a resolução física de saídas ainda inexistentes provoque WinError 59 no preflight. `\\servidor\share\...` e `\\?\UNC\servidor\share\...` têm a mesma identidade, mas o prefixo de I/O é preservado. Entradas antigas são reindexadas pela origem/processador/ID registrados, mantendo o último sucesso; identidades duplicadas conflitantes exigem conciliação explícita. Use o mesmo nome de servidor/share em todas as configurações: aliases, DFS e links internos de UNC não são resolvidos pela comparação. Links locais continuam sendo resolvidos. Leituras, atributos e publicação reais ainda podem falhar por problemas de rede; esses erros não são ignorados.

A assinatura abrange o job completo (incluindo destino, encoding, delimitador, tabs, regex, políticas de Excel/MDB) e o contrato de saída. A versão de cada conversor fica em `PROCESSOR_VERSIONS` no arquivo `common.py`. Uma mudança de versão reprocessa as origens daquele conversor. Os metadados são regenerados sobre o escopo completo em toda execução válida.

Uma fonte é ignorada somente quando modificação em nanossegundos, tamanho, assinatura, seleção efetiva e presença/fingerprint das saídas correspondem ao último sucesso. Origem nova, modificação diferente, configuração/versão diferente, saída ausente/modificada ou publicação pendente causam processamento. Falhas não apagam o último sucesso. Uma versão sem sucesso válido é tentada novamente. Para `*`, as abas/tabelas são enumeradas novamente e sua lista efetiva é registrada. Não se calcula hash integral dos arquivos; a precisão real do timestamp depende do filesystem.

Ao trocar apenas `settings.mes_ref`, as saídas concluídas de outros meses do mesmo job continuam participando do catálogo completo. Ao remover um job, trocar a origem ou o destino, mudar o prefixo ou retirar abas e tabelas, o fluxo registra a mudança no log em `[config]`. Os arquivos que saíram da seleção permanecem no disco e ficam fora dos metadados, inclusive nas execuções seguintes. Os arquivos externos continuam elegíveis para o catálogo completo.

Ao mover uma origem, mantenha o ID do job. O fluxo pode reutilizar o mesmo destino para o mesmo processador, competência e aba ou tabela se o tamanho e a data de modificação da saída corresponderem ao último sucesso. A mesma verificação permite reativar uma aba que saiu da seleção. Uma publicação pendente ainda exige recuperação. Se uma origem desaparecer sem mudança na configuração, continuam valendo as verificações de disponibilidade e as regras de competência mensal.

## Publicação, concorrência e recuperação

1. Validar configuração, obter locks e carregar o histórico (corrupção é erro; nunca é substituída por histórico vazio).
2. Descobrir fontes, validar competências/seletores e detectar destinos em conflito antes de publicar dados.
3. Preparar todas as saídas de **uma fonte** em `.preingesta-stage-*` no filesystem do destino. Só publicar após concluir todas e comparar modificação/tamanho da origem antes/depois da leitura. Uma falha nessa fase preserva os destinos anteriores.
4. Persistir a intenção no histórico e o `recovery.json`, substituir cada arquivo com `os.replace`, registrar o conjunto publicado e confirmar o sucesso no histórico. Sucessos são persistidos fonte a fonte, com JSON temporário, flush/fsync e substituição.
5. Gerar o catálogo após os conversores. Quando há falhas no escopo e `continue_on_error=Sim`, publicar metadados parciais dos arquivos confirmados. Mudanças no conjunto ou nos atributos dos arquivos durante a leitura bloqueiam a atualização.

**Substituições de vários arquivos não são uma transação atômica.** Em filesystem que suporte substituição atômica, cada arquivo individual é substituído atomicamente. O comportamento e a durabilidade em compartilhamentos de rede dependem do servidor/filesystem. O consumidor deve executar **após** um resumo sem falhas/metadados publicados; não deve ingerir enquanto a preparação está em andamento. Em falha durante publicação, alguns destinos podem conter a nova versão e outros a anterior: não use esse conjunto até recuperar.

Se a publicação ou confirmação falhar, não há sucesso daquela tentativa. O staging é preservado com manifesto dos destinos e substituições concluídas, e o histórico mantém a intenção pendente. Corrija a causa (permissão, espaço, arquivo aberto), interrompa o consumidor e execute novamente a **mesma configuração** para reconstruir/publicar o conjunto completo. Uma publicação pendente força nova tentativa. Depois do sucesso, estágios antigos preservados podem ser arquivados/removidos manualmente; são ignorados pelo fluxo e pelos metadados. Não mova apenas parte do conjunto para a área ativa nem edite manualmente `last_success`.

Há lock exclusivo do host, do histórico, de cada destino e das pastas existentes dos escopos de metadados. Os locks compartilhados usam criação exclusiva de arquivo; todos os executores devem usar este fluxo e, entre máquinas, o mesmo histórico/configuração e os mesmos caminhos compartilhados. Alterações externas e consumidores não participam dos locks; a verificação de atributos detecta alterações observáveis durante a leitura, sem pretender eliminar a possibilidade de alguém modificar um arquivo depois dela. Não crie concorrência com configurações divergentes de escopos hierárquicos nem altere a topologia dos diretórios durante uma execução.

Uma queda abrupta pode deixar `.preingesta-run.lock`, `<history_path>.lock` e, no diretório temporário do sistema, `.preingesta-host.lock`. O erro mostra o caminho; o conteúdo tem PID, run ID e UTC. **Confirme que a execução acabou em todas as máquinas antes de remover um lock residual**. Um histórico corrompido deve ser recuperado a partir de backup/inspeção; apagar o arquivo perde a propriedade dos destinos e não é estratégia de recuperação. Nenhuma fonte é apagada ou modificada pelo fluxo.

## Metadados e contrato da self-ingesta

Cada job grava um catálogo em `final_path/output_filename`. Para ler várias pastas, preencha `source_paths` com uma lista como `./Mensal; ./Mappings`. Para uma única pasta, pode usar `source_path`. Preencha apenas uma dessas colunas. Os caminhos relativos partem da pasta da planilha. Todas as pastas seguem as opções `recursive` (padrão `Sim`) e `extensions` (padrão CSV e TXT). Se as pastas se sobrepõem, cada arquivo entra uma vez e a raiz mais específica define seu caminho no catálogo.

Os dois jobs usam `allow_empty=Sim` para gerar o catálogo só com o cabeçalho quando a leitura completa das pastas encontra zero arquivos da extensão selecionada. O padrão para outros jobs é `Não`.

O gerador usa `chardet` nos primeiros `sample_bytes` bytes (50.000 por padrão) e `csv.Sniffer` para detectar vírgula, ponto e vírgula, tabulação ou barra vertical. O notebook usa vírgula como fallback. Arquivos temporários, metadados e diretórios de staging ficam fora do catálogo.

As falhas afetam o catálogo de acordo com as pastas e extensões selecionadas. Com `continue_on_error=Sim`, por exemplo, uma falha ao gerar um CSV permite gerar normalmente o catálogo exclusivo de TXT na mesma pasta. Se houver falhas no escopo, o catálogo parcial inclui exclusivamente as saídas das fontes publicadas com sucesso ou revalidadas como atualizadas nesta execução. Tabelas de uma publicação MDB interrompida ficam fora do conjunto, mesmo quando um CSV já chegou ao destino. O resumo indica `metadata[].status = "partial"`. Quando nenhum arquivo confirmado é legível, o gerador preserva o catálogo anterior e registra a falha. Com `continue_on_error=Não`, uma falha interrompe o fluxo antes dos metadados.

As **seis colunas e sua ordem** permanecem:

```text
TableSchemaOrPath,TableOrFileName,ColumnName,DataType,OrdinalPosition,IsNullable
```

Com uma única raiz e sem `schema_name`, o schema é o caminho relativo da pasta, com `.` para a raiz. Com várias raízes, o caminho começa no nome da pasta de origem, como `Mensal`, `Mappings` ou `Mappings/SUSEP`. Esse nome também participa de `file_pattern` em `txt_formats` e `overrides`, por exemplo `Mappings/*.txt`. Um `schema_name` explícito se aplica ao catálogo inteiro. `OrdinalPosition` começa em 1. Ao omitir `output_encoding` no job, vale `settings.output_encoding`.

Para arquivos mensais, `TableOrFileName` contém o nome-base tratado com o prefixo e a extensão, omitindo a competência. Por exemplo, `BRA_SINISTROS_ATUARIAL_202608.csv` aparece como `BRA_SINISTROS_ATUARIAL.csv` e `Memoria_202608.txt` como `Memoria.txt`. Arquivos de jobs com `have_mes_ref=Não` usam o nome completo. Para arquivos externos sem histórico do job, o catálogo reconhece um sufixo `YYYYMM` válido precedido de sublinhado ou espaço. Os padrões em `txt_formats` e `overrides` se aplicam ao caminho físico.

O gerador remove acentos e caracteres especiais dos cabeçalhos e troca espaços e hífens por underscores. `txt_formats` é opcional. Uma declaração correspondente tem precedência sobre a detecção automática. Duas declarações para o mesmo arquivo geram erro. O padrão é comparado ao caminho relativo com `/` usando `fnmatchcase`.

Exemplo da aba opcional `txt_formats` para o catálogo de ID `metadata_self_ingesta_txt`.

| job_id | file_pattern | encoding | delimiter | has_header | fields |
|---|---|---|---|---|---|
| metadata_self_ingesta_txt | MENSAL/*.txt | windows-1252 | ; | Sim | |
| metadata_self_ingesta_txt | MAPPINGS/dados_sem_header.txt | utf-8 | \| | Não | Codigo; Descricao |

Com `has_header=Sim`, `fields` é opcional e, se declarado, deve corresponder ao cabeçalho. Com `Não`, `fields` é obrigatório e a primeira linha contém dados. Na detecção automática, a primeira linha fornece os títulos.

### Tipos e nulabilidade

O pandas lê cada arquivo em blocos e verifica todas as linhas. A inferência segue a ordem do notebook. Palavras booleanas e valores `0/1` podem formar uma coluna `Boolean`. Em seguida o gerador tenta `Integer`, `Float` (inclusive com vírgula decimal) e `DateTime`. Os demais valores ficam como `String`. Uma coluna com apenas códigos numéricos pode receber um tipo numérico mesmo com zeros iniciais. Um override `String` permite explicitar seu uso como identificador.

`IsNullable` vale 1 se houver campo vazio ou nulo em alguma linha. Uma tabela com apenas cabeçalho recebe `String` e `IsNullable=0`. Os literais `NA` e `NULL` permanecem texto. O fluxo mantém como `String` as colunas de controle que ele acrescentou.

Na aba opcional `overrides`, preencha uma linha por coluna. Use os nomes **finais exatos** das colunas e o mesmo padrão relativo de `file_pattern`.

| job_id | file_pattern | column | type | nullable | date_format |
|---|---|---|---|---|---|
| metadata_self_ingesta_csv | MENSAL/arquivo_*.csv | Conta | String | Não | |
| metadata_self_ingesta_csv | MENSAL/arquivo_*.csv | Valor | String | | |
| metadata_self_ingesta_csv | MENSAL/arquivo_*.csv | Data | DateTime | Sim | %d/%m/%Y |

Tipos declarados são validados contra todos os valores preenchidos. A opção `nullable=Não` rejeita vazios. Coluna inexistente, regras sobrepostas e override numérico de uma coluna de controle produzem erro. Cada job de metadados informa seu próprio resultado no resumo.

## Logs e resumo

`logs/<run_id>.jsonl` contém UTC, execução, job, origem, etapa, mensagem e detalhes (saídas, mapeamentos, contagens e falhas). `logs/<run_id>.summary.json` e o notebook mostram encontrados, primeiros processamentos, reprocessamentos e motivos, ignorados, falhas, saídas, situação de cada job de metadados e caminhos do histórico/logs. Configuração/lock/histórico inválido falham imediatamente com exceção clara; não tentam continuar com um estado desconhecido.

Falhas incluem `operation`, `exception_type`, `winerror` e `error_path`. No preflight, `inspect_sheets_or_tables` identifica a inspeção do conteúdo, `validate_output_paths` identifica a verificação de destinos e `history_and_output_attributes` identifica a consulta de saídas existentes. Um catálogo parcial preserva no resumo as falhas de conversão e de publicação que o motivaram.

Se o log do CSV mostrar todo o cabeçalho com vírgulas como uma única coluna, confirme se `delimiter` contém uma vírgula na configuração usada pela execução. Mantenha o **mesmo ID** do último sucesso: a mudança de delimitador invalida a assinatura e reprocessa a origem sem apagar o histórico. Renomear o ID (`balancete` para `balancete_BRA`, por exemplo) não transfere automaticamente a propriedade da saída. Jobs BRA/BRE com o mesmo nome-base e a mesma pasta final colidem; configure nomes de origem corretos ou destinos distintos. Não remova arquivos/histórico para contornar essas verificações.

## Diagnóstico confirmado dos notebooks originais

| Notebook | Evidências no código e correção |
|---|---|
| `csv-encoding-conversor` | `limpar_cabecalho` usa `split`; `converter_encoding_csv` grava diretamente no destino e copia as demais linhas, mantendo delimitador; não cria origem/competência. Agora usa parser real, normalização única, colunas de controle e staging. |
| `mdb-to-csv` | `mes_ano` só aparece na mensagem; `TABELAS_ALVO` fixa BRA/BRE; ternário assume BRE; nomes são `tabela_unidade`; caminho SysWOW64 fixo; mensagem final de sucesso é incondicional; faltas de tabela não falham. Agora há seleção configurável, nomes com origem, verificação de arquitetura/provedor, manifesto completo e falhas propagadas. |
| `xlsx-to-csv` | O fluxo reutiliza `ExcelFile` e `read_excel` do notebook, aplica as opções do job às abas e publica os dados com as colunas de controle. |
| `metadata-builder` | O estágio final reutiliza detecção de encoding e separador, limpeza de nomes, tipos e nulabilidade do notebook. As pastas, o schema, as extensões, o tamanho da amostra e o arquivo de saída vêm da planilha. |

## Testes executados e limites verificados

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

A suíte cobre planilhas com apenas um ou dois arquivos, linhas inativas, abas opcionais, histórico após uma seleção parcial, regras de metadados e exclusão da própria configuração na busca de XLSX. A regressão simula WinError 59 na resolução de saídas UNC inexistentes, planeja um XLSX sintético e um MDB mockado e verifica que erros reais ao consultar atributos continuam sendo falhas. Também cobre migração da identidade UNC, reprocessamento do CSV anteriormente lido com delimitador errado e rejeição de troca de ID sobre uma saída já registrada. Todos os dados de teste ficam em diretórios temporários; nenhum fluxo foi executado contra pastas produtivas. A configuração operacional passou por validação estática, sem acessar a rede; isso não comprova existência/permissão dos caminhos, encoding/estrutura reais ou disponibilidade de Jet/ACE. O teste de entrega executou sequencialmente o código das duas células do notebook, com demo/configuração de exemplo copiados para diretório temporário, e confirmou a primeira execução e a repetição incremental. Não foi validada a interface gráfica do Jupyter nem uma instalação limpa dos requirements.

Cobertura: Windows-1252/ponto e vírgula para UTF-8/vírgula sem BOM; acentos/aspas/multiline; zeros/textos/precisão; colunas reservadas; competências e regex legado; seleção `*`/nomes ausentes; abas vazias/fórmulas; normalização/colisões; histórico incremental/versão/configuração/saída removida; falha parcial; alteração de origem; TXT com pipe e sem delimitador final; metadados recursivos/imutáveis/overrides/nulabilidade/mudança durante leitura; preservação de versões anteriores; publicação interrompida e nova tentativa; lock; histórico corrompido; padrões vazios e isolamento de escopos.

Para habilitar **somente com fixture MDB sintética própria**:

```powershell
$env:PREINGESTA_TEST_MDB = 'C:\Fixtures\teste_sintetico.mdb'
$env:PREINGESTA_TEST_MDB_ARCH = 'x86'
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

A fixture deve conter ao menos uma tabela de usuário; o teste só lê o MDB e exporta para diretório temporário. Não use arquivo produtivo. A execução no compartilhamento de produção e a aceitação pelo sistema consumidor de self-ingesta precisam ser validadas nesse ambiente.
