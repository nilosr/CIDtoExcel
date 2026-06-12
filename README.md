# DESENVOLVIDO POR NILO SOUZA ROMERO (e Claude)

# CID para Excel — SIPROTEC 5 / IEC 61850

Ferramenta para extração e consulta de dados de arquivos CID de relés SIPROTEC 5,
gerando planilhas Excel estruturadas com busca interativa de endereços IEC 61850.

---

## GUIA DO USUÁRIO

### O que você vai precisar

| Arquivo | Descrição |
|---|---|
| `cid_para_excel.exe` | Conversor do arquivo CID para Excel |
| `Relatorio.xlsm` | Planilha principal com macros de consulta e importação |
| Arquivo `.cid` | Arquivo de configuração exportado do DIGSI 5 |

---

### Passo 1 — Converter o arquivo CID

1. Localize o arquivo `.cid` no Windows Explorer
2. **Arraste o arquivo `.cid`** para cima do `cid_para_excel.exe`
3. Uma janela preta abrirá mostrando o progresso:

```
[INFO] Lendo P_FB_04T4.cid (1048 KB)...
[INFO] Extraindo dados...
       5102 registros  |  4 IEDs  |  65 LDs
[INFO] Gerando planilha auxiliar...
[OK]  P_FB_04T4_auxiliar.xlsx  (227 KB)
```

4. O arquivo `_auxiliar.xlsx` será gerado **na mesma pasta do `.cid`**

> **Nota:** Na primeira execução, o Windows pode exibir um aviso de segurança.
> Clique em **"Mais informações"** → **"Executar assim mesmo"** para prosseguir.

---

### Passo 2 — Importar os dados para a planilha principal

1. Abra o arquivo `Relatorio.xlsm`
2. Clique em **Habilitar Conteúdo** na barra amarela
3. Vá para a aba **"Consulta de Path"**
4. Na célula **L3**, cole o caminho completo do `_auxiliar.xlsx` gerado:

```
C:\Projetos\P_FB_04T4_auxiliar.xlsx
```

5. Execute a macro **`ImportarAuxiliar`**:
   - Desenvolvedor → Macros → `ImportarAuxiliar` → Executar
   - Ou clique no botão de importação, se configurado na planilha
6. Confirme a importação na caixa de diálogo
7. Aguarde a mensagem **"Importação concluída!"**

---

### Passo 3 — Consultar endereços (Path IEC 61850)

Na aba **"Consulta de Path"**, use os três dropdowns encadeados:

| Célula | Campo | Descrição |
|---|---|---|
| C4 | **Logical Device** | Selecione o LD desejado |
| D4 | **Logical Node** | Lista filtrada para o LD selecionado |
| E4 | **Data Object** | Lista filtrada para o LN selecionado |
| F4 | **Path** | Endereço IEC 61850 gerado automaticamente |

> Os dropdowns são encadeados: selecionar o LD filtra automaticamente os LNs
> disponíveis, e selecionar o LN filtra os DOs disponíveis.

---

### Passo 4 — Adicionar pontos à lista

1. Selecione LD, LN e DO nos dropdowns
2. Clique no botão **">> Adicionar à Lista"** ou execute a macro `AdicionarNaLista`
3. O ponto é adicionado na tabela abaixo com: LD, LN, DO, Data Attribute, FC, Valor e Path
4. Preencha manualmente as colunas **ID SAGE** (col. A) e **Descrição** (col. B)

---

### Estrutura de arquivos recomendada

```
📁 Projeto\
    ├── cid_para_excel.exe        ← conversor
    ├── Relatorio.xlsm            ← planilha principal
    ├── P_FB_04T4.cid             ← arquivo CID original
    └── P_FB_04T4_auxiliar.xlsx   ← gerado pelo conversor
```

---

### Requisitos

- Windows 7 / 10 / 11 (64 bits)
- Microsoft Excel 2016 ou superior
- Macros habilitadas no Excel

Não é necessário instalar Python ou qualquer outra dependência —
o `cid_para_excel.exe` já inclui tudo que precisa.

---

---

## FUNCIONAMENTO INTERNO

### Visão geral da arquitetura

```
┌─────────────────┐     ┌──────────────────────┐     ┌─────────────────────┐
│  arquivo.cid    │────▶│  cid_para_excel.exe  │────▶│  _auxiliar.xlsx     │
│  (XML/IEC61850) │     │  (Python embutido)   │     │  (_Dados, _Listas,  │
└─────────────────┘     └──────────────────────┘     │   Resumo)           │
                                                      └──────────┬──────────┘
                                                                 │ macro VBA
                                                                 ▼
                                                      ┌─────────────────────┐
                                                      │   Relatorio.xlsm    │
                                                      │  (Named Ranges      │
                                                      │   recriados,        │
                                                      │   dropdowns ativos) │
                                                      └─────────────────────┘
```

---

### Script Python — `cid_to_excel_final.py`

#### Formato do arquivo CID

O arquivo `.cid` (Configured IED Description) é um XML estruturado segundo
a norma **IEC 61850**, com o seguinte modelo de dados:

```
SCL
└── IED (relé)
    └── AccessPoint
        └── Server
            └── LDevice (Logical Device)
                └── LN / LN0 (Logical Node)
                    └── DOI (Data Object Instance)
                        └── DAI (Data Attribute Instance)
                            └── Val (valor configurado)
```

Os tipos de dados (FC, estrutura dos DOs) estão no `DataTypeTemplates`,
separado dos dados de instância. O parser cruza as duas seções para montar
o Path completo e o Functional Constraint de cada atributo.

#### Etapas do processamento

**1. `build_type_maps(root)`**
Lê o `DataTypeTemplates` e constrói dois dicionários de lookup:
- `ln_types`: `LNodeType ID → {DO name → DOType ID}`
- `do_types`: `DOType ID → {DA name → FC}`

Esses mapas são usados para enriquecer cada DAI com seu FC correto
sem precisar percorrer o template repetidamente.

**2. `parse_data(root)`**
Percorre todos os IEDs → LDevices → LNs → DOIs → DAIs e monta duas estruturas:

- `flat_rows`: lista plana com uma linha por DA, contendo:
  `[LD, LN, DO, FC, Valor, Path, Chave (LD|LN|DO), DA]`

- `structure`: dicionário aninhado `structure[LD][LN][DO]` usado para
  construir os dropdowns encadeados

**3. `parse_summary(root)`**
Extrai metadados de cada IED: nome, fabricante, tipo, versão,
endereços IP, lista de LDs, classes LN únicas, DataSets e GOOSEs.

**4. `write_dados(wb, flat_rows)`**
Grava a aba `_Dados` com cabeçalho na linha 1 e uma linha por DA.
Esta aba é a fonte de dados para as fórmulas `INDEX+MATCH` da planilha principal.

**5. `write_listas(wb, structure)`**
Grava a aba `_Listas` onde:
- Coluna A: lista mestre de LDs (cabeçalho `__LDs__`)
- Colunas seguintes: para cada LD, uma coluna com seus LNs
- Depois: para cada par LD+LN, uma coluna com seus DOs

O cabeçalho da linha 1 de cada coluna é o nome do Named Range correspondente,
seguindo o padrão `sanitize(LD)` e `sanitize(LD)__sanitize(LN)`.

A função `sanitize()` converte nomes para identificadores válidos no Excel:
substitui caracteres especiais por `_` e prefixa com `LD_` se começar por dígito.

**6. `fix_inline_str(xlsx_path)`**
Pós-processamento obrigatório: o openpyxl salva strings usando o formato
`inlineStr` (`t="inlineStr"`) no XML interno, incompatível com as funções
`MATCH`/`INDEX` do Excel. Esta função reescreve o ZIP do `.xlsx` convertendo
todos os `inlineStr` para `shared strings` (`t="s"`), que é o formato nativo
do Excel para lookups.

---

### Planilha principal — `Relatorio.xlsm`

#### Abas e funções

| Aba | Visível | Função |
|---|---|---|
| Consulta de Path | ✓ | Dropdowns, busca de Path, lista de pontos |
| Tabela de Dados | ✓ | Tabela plana com todos os DAs do CID |
| Resumo dos IEDs | ✓ | Metadados dos IEDs |
| Legenda FC | ✓ | Referência dos Functional Constraints |
| _Dados | oculta | Fonte de dados para INDEX+MATCH |
| _Listas | oculta | Fonte de dados para os dropdowns |

#### Fórmula de busca do Path

```excel
=IFERROR(
    INDEX(_Dados!$F:$F,
          MATCH(C4&"|"&D4&"|"&E4, _Dados!$G:$G, 0)),
    "-- selecione LD, LN e DO --"
)
```

A coluna G da `_Dados` contém a chave concatenada `LD|LN|DO`,
que é comparada com a seleção dos três dropdowns para retornar
o Path correspondente.

#### Dropdowns encadeados

Os dropdowns usam **Validação de Dados com INDIRECT**:

```excel
' Dropdown de LD (C4):
=__LDs__

' Dropdown de LN (D4) - filtrado pelo LD selecionado:
=INDIRECT(IF(ISNUMBER(VALUE(LEFT(C4,1))),"LD_","") & SUBSTITUTE(C4,"-","_"))

' Dropdown de DO (E4) - filtrado pelo LD+LN selecionados:
=INDIRECT(IF(ISNUMBER(VALUE(LEFT(C4,1))),"LD_","") & SUBSTITUTE(C4,"-","_")
          & "__" & SUBSTITUTE(D4,"-","_"))
```

O `INDIRECT` resolve o nome do Named Range em tempo de execução,
usando o valor selecionado no dropdown anterior para construir
o nome do range. O `IF(ISNUMBER(VALUE(LEFT(...))))` trata o caso
de LDs que começam com dígito (que recebem o prefixo `LD_`).

#### Macro `ImportarAuxiliar`

Executada após gerar o `_auxiliar.xlsx`, a macro:

1. Lê o caminho do auxiliar da célula **L3**
2. Abre o auxiliar em modo somente leitura
3. Para cada aba (`_Dados`, `_Listas`, `Resumo`):
   - Limpa o conteúdo da aba destino
   - Copia os dados via `PasteSpecial xlPasteValues` (sem formatação,
     evita erro em células mescladas)
4. Fecha o auxiliar
5. **Recria os Named Ranges** lendo a linha 1 da `_Listas` importada:
   - Remove todos os Named Ranges antigos ligados à `_Listas`
   - Para cada coluna, lê o cabeçalho (nome do range) e detecta
     a última linha com dado via `End(xlUp)`
   - Recria o Named Range com o intervalo exato

A recriação dos Named Ranges é a etapa crítica: sem ela, os dropdowns
continuariam apontando para os intervalos do CID anterior,
resultando em listas incompletas ou vazias.

#### Macro `AdicionarNaLista`

1. Lê LD (C4), LN (D4), DO (E4) e Path (F4) da área de consulta
2. Busca na `_Dados` a chave `LD|LN|DO` para obter DA, FC e Valor
3. Insere uma nova linha na lista de pontos (a partir da linha 8)
4. Aplica formatação zebra (cinza/branco alternado)
5. Posiciona o cursor na coluna A da linha inserida para
   preenchimento manual de ID SAGE e Descrição

---

### Dependências

| Componente | Versão | Uso |
|---|---|---|
| Python | 3.8+ | runtime (embutido no .exe) |
| openpyxl | 3.x | leitura/escrita de .xlsx |
| xml.etree.ElementTree | stdlib | parse do XML do .cid |
| zipfile | stdlib | pós-processamento do .xlsx |
| re | stdlib | sanitização de nomes |
| collections.defaultdict | stdlib | estrutura de dados aninhada |

O executável `cid_para_excel.exe` é gerado com **PyInstaller `--onefile`**,
que empacota o interpretador Python e todas as dependências em um único
arquivo binário (~35 MB). Nenhuma instalação adicional é necessária
nas máquinas dos colaboradores.

---

### Limitações conhecidas

- O `.exe` foi compilado para **Windows x64**. Não funciona em Linux/macOS.
- Arquivos CID muito grandes (>5 MB) podem demorar mais de 30 segundos.
- A planilha auxiliar não contém formatação — é intencional para
  evitar conflitos com células mescladas durante a importação.
- Os Named Ranges suportam até 128 entradas por setor no mini FAT do Excel;
  CIDs com mais de ~500 LDs distintos podem exigir ajuste no script.
