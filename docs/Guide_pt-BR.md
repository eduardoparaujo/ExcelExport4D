# ExcelExport4D — Guia prático (pt-BR)

**Versão:** 1.0.0 — 2026-05-03

Este guia mostra como usar o **ExcelExport4D** em aplicações Delphi para exportar dados de `TDataSet` para Excel, usando o backend **COM** ou o backend **OpenXML**.

O foco deste documento é uso prático: escolher o backend correto, configurar regras, excluir campos, controlar se valores serão armazenados como texto ou número, gerar múltiplas abas e evitar armadilhas comuns.

Para uma visão geral do projeto, veja o [README.md](../README.md).  
Para detalhes internos de arquitetura, veja [Architecture.md](Architecture.md).

---

## 1. O que o ExcelExport4D resolve

Em aplicações Delphi, é comum precisar entregar dados ao usuário em formato Excel. Muitas vezes isso acaba sendo feito com:

- automação COM escrita diretamente no formulário;
- escrita célula por célula;
- código de formatação duplicado;
- campos técnicos exportados por engano, como chaves internas, campos de auditoria, `RowVersion`, payloads de integração ou dados binários;
- valores como códigos de cliente, códigos de produto, números de série ou identificadores externos sendo convertidos automaticamente pelo Excel;
- dependência do Excel instalado mesmo quando a aplicação só precisa gerar um arquivo.

O **ExcelExport4D** organiza esse cenário em um mecanismo pequeno e explícito:

- recebe um `TDataSet`;
- aplica exclusões;
- resolve regras de formatação;
- decide como cada valor deve ser armazenado;
- entrega a renderização para um backend concreto: COM ou OpenXML.

O objetivo não é substituir o Excel nem criar uma biblioteca completa de manipulação de planilhas. O objetivo é exportar dados tabulares de forma previsível.

---

## 2. O que são COM e OpenXML

O ExcelExport4D oferece dois backends. Antes de escolher entre eles, vale entender brevemente o que cada um representa.

### COM

**COM** (*Component Object Model*) é uma tecnologia do Windows que permite a uma aplicação controlar outra aplicação instalada na máquina.

No caso do Excel, isso significa que sua aplicação Delphi cria uma instância real do Microsoft Excel e envia comandos para ela: criar workbook, preencher planilhas, aplicar formatação, salvar arquivo ou mostrar a janela ao usuário. O ExcelExport4D organiza esse processo por meio de uma API fluente; o Excel instalado executa a automação final.

Consequências práticas:

- o Excel precisa estar instalado;
- o backend só faz sentido em Windows;
- o Excel instalado cria, formata e salva o workbook; o ExcelExport4D coordena o envio dos dados, regras e opções de exportação;
- recursos como AutoFit são executados pelo Excel;
- é adequado para fluxos desktop interativos.

### OpenXML

**OpenXML** é o formato usado pelos arquivos `.xlsx`. Um arquivo `.xlsx` é, na prática, um pacote ZIP com arquivos XML internos descrevendo workbook, planilhas, células, estilos e relacionamentos.

Gerar um `.xlsx` por OpenXML significa montar esse pacote diretamente, sem abrir nem automatizar o Excel.

Consequências práticas:

- não exige Excel instalado;
- pode ser usado em cenários não interativos;
- é adequado para salvar, anexar, arquivar ou retornar arquivos;
- AutoFit precisa ser estimado pela própria biblioteca;
- o arquivo é gerado diretamente pela aplicação.

Com esses dois conceitos em mente, a escolha entre os backends fica mais clara.

---

## 3. Escolhendo o backend

Os dois backends compartilham a mesma API fluente, mas resolvem problemas diferentes.

### Use COM quando

- a aplicação roda em Windows;
- Microsoft Excel está instalado;
- o usuário quer ver a planilha aberta ao final;
- o Excel faz parte natural do fluxo de trabalho;
- o usuário vai revisar, ajustar, imprimir ou continuar trabalhando no workbook.

Classe:

```delphi
TExcelExport.New
```

### Use OpenXML quando

- a aplicação só precisa gerar um arquivo `.xlsx`;
- Excel pode não estar instalado;
- o arquivo será salvo, anexado, enviado ou arquivado;
- o processo é não interativo;
- a exportação roda em serviço, rotina agendada, API ou processo em lote.

Classe:

```delphi
TExcelExportXlsx.New
```

Regra prática:

> Se você só precisa de um arquivo `.xlsx`, comece pelo OpenXML. Use COM quando a interação com o Excel instalado fizer parte do fluxo.

---

## 4. Instalação

Adicione a pasta `src` ao **Search Path** do projeto.

Para COM:

```delphi
uses
  ExcelExport4D;
```

Para OpenXML:

```delphi
uses
  ExcelExport4D,
  ExcelExport4D.Xlsx;
```

No Windows, `ExcelExport4D` expõe `TExcelExport` como alias do backend COM.

Em plataformas não-Windows, a facade continua expondo os tipos e interfaces do core sem puxar COM/OLE. Para gerar `.xlsx`, use `ExcelExport4D.Xlsx` e `TExcelExportXlsx.New`.

---

## 5. Primeiros exemplos

Os dois exemplos a seguir mostram o uso mínimo de cada backend.

### Abrir no Excel via COM

```delphi
TExcelExport.New
  .FromDataSet(FDMemTable1)
  .WithTitle('Customers')
  .Execute;
```

Esse exemplo:

- usa o backend COM;
- cria uma planilha a partir do dataset;
- entrega o workbook ao Excel conforme o comportamento padrão do backend.

### Gerar arquivo `.xlsx` via OpenXML

```delphi
TExcelExportXlsx.New
  .FromDataSet(FDMemTable1)
  .WithTitle('Customers')
  .SaveAs('customers.xlsx')
  .Execute;
```

Esse exemplo:

- não exige Excel instalado;
- gera um arquivo `.xlsx` no caminho indicado;
- não abre nenhuma janela do Excel.

A diferença essencial entre os dois é que o OpenXML sempre precisa de `SaveAs(...)`, pois ele não controla uma instância visível do Excel.

---

## 6. Exportação com regras básicas

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .WithTitle('Orders')
  .SaveAs('orders.xlsx')
  .HeaderBold(True)
  .HeaderAlignment(xhaCenter)
  .BorderBlock(True)
  .GlobalAutoFit(True)
  .Execute;
```

Essas opções configuram a aparência geral:

- `HeaderBold(True)` deixa o cabeçalho em negrito;
- `HeaderAlignment(xhaCenter)` centraliza os títulos;
- `BorderBlock(True)` aplica bordas ao bloco exportado;
- `GlobalAutoFit(True)` tenta ajustar colunas automaticamente.

Diferença importante:

- no COM, o AutoFit é feito pelo próprio Excel;
- no OpenXML, o AutoFit é heurístico.

---

## 7. Regras por tipo de campo

Use regras por tipo quando vários campos do mesmo tipo devem seguir o mesmo padrão.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldType(ftCurrency)
    .Alignment(xhaRight)
    .NumberFormat('#,##0.00')
    .AutoFit(True)
    .Done

  .RuleByFieldType(ftMemo)
    .Alignment(xhaLeft)
    .WrapText(True)
    .Width(45)
    .Done

  .Execute;
```

Neste exemplo:

- campos `ftCurrency` ficam alinhados à direita e formatados com duas casas decimais;
- campos `ftMemo` ficam com quebra de linha e largura explícita.

---

## 8. Regras por nome de campo

Use regras por nome quando uma coluna específica precisa de comportamento próprio.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldName('CreatedAt')
    .Alignment(xhaCenter)
    .NumberFormat('yyyy-mm-dd hh:mm:ss')
    .AutoFit(True)
    .Done

  .Execute;
```

Regras por nome são mais específicas que regras por tipo.

A ordem de resolução é:

1. regras por `FieldType`;
2. regras por `FieldName`.

A regra por nome sobrescreve apenas os atributos que ela define explicitamente. Ela não apaga automaticamente os demais atributos herdados de uma regra por tipo.

---

## 9. Títulos das colunas

No modo de exportação de dados, o cabeçalho de cada coluna no Excel usa o `DisplayLabel` do respectivo `TField`.

Exemplo:

```delphi
FDMemTable1.FieldByName('CustomerName').DisplayLabel := 'Customer';
FDMemTable1.FieldByName('CreatedAt').DisplayLabel := 'Created At';
```

Nesse caso, o campo continua se chamando `CustomerName` no dataset, mas a coluna exportada para o Excel aparece como `Customer`.

Se `DisplayLabel` não for configurado, o comportamento usual do `TField` é usar o próprio nome do campo como rótulo visual.

Atenção: regras e exclusões continuam usando o nome real do campo, não o título visual.

```delphi
.RuleByFieldName('CustomerName')
.ExcludeFieldName('InternalCode')
```

Ou seja:

- `DisplayLabel` controla o texto exibido no cabeçalho da planilha;
- `FieldName` controla regras, exclusões e identificação técnica do campo.

---

## 10. Excluindo campos

As exclusões são cumulativas.

### Excluir por `Tag`

```delphi
.SkipTagged(-2)
```

Útil quando o próprio campo já carrega a marca de que não deve ser exportado.

Exemplo:

```delphi
FDMemTable1.FieldByName('InternalCode').Tag := -2;
```

Depois:

```delphi
TExcelExportXlsx.New
  .FromDataSet(FDMemTable1)
  .SkipTagged(-2)
  .SaveAs('export.xlsx')
  .Execute;
```

### Excluir por nome

```delphi
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
```

Use quando os campos técnicos são conhecidos pelo nome.

### Excluir por tipo

```delphi
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

Use para excluir tipos que normalmente não fazem sentido em uma planilha tabular.

Um exemplo realista combina os três:

```delphi
.SkipTagged(-2)
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

---

## 11. Semântica de armazenamento

Esta é uma das partes mais importantes do ExcelExport4D.

Imagine um campo `CustomerCode` com o valor `00123`. Se esse valor for enviado ao Excel sem cuidado, o Excel pode converter automaticamente para o número `123`, removendo os zeros à esquerda.

Esse é o ponto central: no Excel, **aparência visual** e **tipo de armazenamento** não são a mesma coisa.

Um valor pode parecer texto, mas ter sido armazenado como número.  
Um número pode parecer formatado, mas ter sido armazenado como string.  
Códigos com zero à esquerda podem ser alterados automaticamente pelo Excel.

Por isso, o ExcelExport4D separa três conceitos:

- `NumberFormat(...)` — define como o valor é exibido;
- `StoreAsText(True)` — força o valor a ser armazenado como texto;
- `StoreAsNumber(True)` — tenta converter e armazenar o valor como número.

---

## 12. `NumberFormat(...)`

`NumberFormat` define como o Excel deve apresentar o valor.

Exemplos comuns:

```delphi
.NumberFormat('#,##0.00')             // número com separador de milhar e duas casas
.NumberFormat('0.00%')                // percentual com duas casas
.NumberFormat('yyyy-mm-dd')           // data ISO
.NumberFormat('dd/mm/yyyy')           // data brasileira
.NumberFormat('hh:mm:ss')             // hora
.NumberFormat('yyyy-mm-dd hh:mm:ss')  // data e hora ISO
```

`NumberFormat` é uma regra de formatação. Ele controla a apresentação visual da célula, não a decisão de armazenamento. Para controlar o armazenamento, use `StoreAsText` ou `StoreAsNumber`.

Evite formatos com símbolos monetários específicos em exemplos genéricos, a menos que o contexto exija isso. Para documentação e demos internacionais, formatos neutros como `#,##0.00` reduzem dependência de locale e fonte.

---

## 13. `StoreAsText(True)`

Use `StoreAsText(True)` quando o valor deve permanecer texto, independentemente da aparência.

Exemplos típicos:

- códigos de cliente;
- códigos de produto;
- códigos com zeros à esquerda;
- código postal;
- telefone;
- número de apartamento;
- números de série;
- identificadores externos;
- valores numéricos longos, como códigos de barras;
- strings compactas de data/hora que não devem virar número.

Exemplo:

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryCustomers)
  .SaveAs('customers.xlsx')

  .RuleByFieldName('CustomerCode')
    .StoreAsText(True)
    .AutoFit(True)
    .Done

  .Execute;
```

Se `StoreAsText(True)` for usado sem `NumberFormat(...)`, o ExcelExport4D força o formato textual `@`.

No backend COM, colunas marcadas como `StoreAsText` são pré-formatadas como texto antes da escrita em lote, reduzindo o risco de conversão automática pelo Excel.

---

## 14. `StoreAsNumber(True)`

Use `StoreAsNumber(True)` quando o dataset armazena um número como texto e você quer que a planilha receba um número real quando a conversão for possível.

Exemplo:

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')

  .RuleByFieldName('AmountAsText')
    .NumberFormat('#,##0.00')
    .StoreAsNumber(True)
    .AutoFit(True)
    .Done

  .Execute;
```

Isso é útil para:

- soma;
- ordenação numérica;
- fórmulas;
- gráficos;
- totais manuais no Excel.

A conversão tenta nesta ordem: `Int64`, número em formato invariante e, por fim, número conforme a configuração regional atual.

---

## 15. Precedência entre `StoreAsText` e `StoreAsNumber`

Se os dois forem configurados para a mesma coluna, `StoreAsText(True)` vence.

Essa decisão é proposital: preservar texto é mais seguro do que converter um identificador acidentalmente em número.

Exemplo:

```delphi
.RuleByFieldName('CustomerCode')
  .StoreAsNumber(True)
  .StoreAsText(True)
  .Done
```

Resultado: o valor será exportado como texto.

---

## 16. Tipos de campo

A regra geral é simples: tipos numéricos viram número, tipos textuais viram texto, tipos temporais viram data/hora. As exceções e detalhes estão na tabela abaixo.

### Tratamento nativo

| Tipo | Tratamento |
|---|---|
| `ftBoolean` | Exportado como texto configurável. Padrão: `Yes` / `No`. |
| `ftDate` | Exportado como data do Excel, formato padrão `yyyy-mm-dd`. |
| `ftTime` | Exportado como hora do Excel, formato padrão `hh:mm:ss`. |
| `ftDateTime` | Exportado como data/hora do Excel, formato padrão `yyyy-mm-dd hh:mm:ss`. |
| `ftTimeStamp` | Exportado como data/hora do Excel, formato padrão `yyyy-mm-dd hh:mm:ss`. |
| `ftSmallint`, `ftInteger`, `ftWord`, `ftLargeint`, `ftAutoInc`, `ftByte`, `ftShortint`, `ftLongWord` | Exportados como números. |
| `ftFloat`, `ftBCD`, `ftFMTBcd` | Exportados como números. |
| `ftCurrency` | Exportado como número. |
| `ftString`, `ftWideString` | Exportados como texto, salvo quando `StoreAsNumber(True)` for usado. |
| `ftMemo`, `ftWideMemo` | Exportados como texto. Comum usar `WrapText(True)` e largura explícita. |

### Tipos recomendados para exclusão

| Tipo | Recomendação |
|---|---|
| `ftBlob` | Excluir com `ExcludeFieldTypes`. |
| `ftGraphic` | Excluir com `ExcludeFieldTypes`. |
| `ftStream` | Excluir com `ExcludeFieldTypes`. |

Exemplo:

```delphi
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

### Outros tipos

Outros tipos são exportados usando representação textual quando o `TField` oferece uma.

Para campos especiais, como GUID, JSON, XML, bytes ou tipos específicos de algum driver, valide o resultado no seu projeto e aplique regras por nome quando necessário.

---

## 17. Multi-sheet

É possível criar um workbook com múltiplas abas.

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryPending)
  .WithTitle('Orders')
  .AddSheet('Closed', qryClosed)
  .AddSheet('Cancelled', qryCancelled)
  .SaveAs('orders.xlsx')
  .Execute;
```

`FromDataSet` define o dataset da primeira aba. Cada chamada a `AddSheet` adiciona uma aba extra ao workbook.

Os nomes das abas são normalizados:

- limite de 31 caracteres;
- caracteres inválidos são substituídos;
- nomes duplicados recebem sufixo automático.

---

## 18. Fields mode

Além da exportação de registros, o ExcelExport4D pode exportar a estrutura básica dos campos.

### Apenas nomes dos campos

```delphi
TExcelExport.New
  .FromDataSet(qryOrders)
  .WithTitle('Order Fields')
  .ModeFields(False)
  .Execute;
```

### Nomes dos campos com metadados básicos

```delphi
TExcelExport.New
  .FromDataSet(qryOrders)
  .WithTitle('Order Fields')
  .ModeFields(True)
  .Execute;
```

Com `ModeFields(True)`, a planilha inclui:

- `FieldName`;
- `FieldType`;
- `FieldSize`;
- `DisplayName`.

Esse modo é uma visão compacta dos campos, não uma análise completa de schema.

---

## 19. Callback de progresso

```delphi
TExcelExportXlsx.New
  .FromDataSet(qryOrders)
  .SaveAs('orders.xlsx')
  .OnProgress(
    procedure(ACurrent, ATotal: Integer)
    begin
      ProgressBar.Max := ATotal;
      ProgressBar.Value := ACurrent;
    end)
  .Execute;
```

O callback recebe:

- `ACurrent`: registros processados;
- `ATotal`: total previsto de registros.

Ele serve para UI, log ou diagnóstico. Ele não é mecanismo de cancelamento.

### Sobre threads

O callback é executado na mesma thread em que `Execute` foi chamado.

Se a exportação roda na UI thread, atualizar `ProgressBar` diretamente como no exemplo funciona.

Se a exportação roda em uma thread separada, use `TThread.Synchronize` ou `TThread.Queue` dentro do callback antes de tocar em controles de UI.

---

## 20. Salvando arquivos

`SaveAs(...)` exige extensão `.xlsx`.

```delphi
.SaveAs('orders.xlsx')
```

A biblioteca rejeita outras extensões para evitar gerar um workbook OpenXML com extensão inconsistente com o conteúdo.

No backend OpenXML, o pacote é escrito primeiro em arquivo temporário e depois movido para o destino final em caso de sucesso.

---

## 21. Desempenho e volume

Os dois backends têm perfis de desempenho diferentes.

### COM

COM tem um custo fixo significativo:

- iniciar uma instância do Excel;
- estabelecer comunicação OLE;
- controlar workbook e worksheets;
- finalizar ou entregar o Excel ao usuário.

A escrita em lote com `VarArray` reduz bastante o custo em relação à escrita célula por célula, mas ainda existe a fronteira COM entre a aplicação Delphi e o Excel.

COM continua sendo a melhor escolha quando o usuário precisa interagir com o Excel imediatamente após a exportação, ou quando o comportamento visual do próprio Excel faz parte do fluxo.

### OpenXML

OpenXML não inicia Excel. Ele gera XML e empacota o arquivo `.xlsx` diretamente.

Quando o objetivo é apenas gerar um arquivo, OpenXML tende a ser mais adequado e frequentemente mais eficiente, especialmente porque evita a inicialização do Excel e a comunicação COM.

Ainda assim, o backend OpenXML atual monta partes do workbook em memória antes de gravar o arquivo final. Ele não é um writer streaming de memória constante.

Como diretrizes práticas:

- prefira OpenXML quando a aplicação só precisa gerar um arquivo `.xlsx`;
- prefira OpenXML em cenários de servidor, agendamento, geração em lote, API ou containers;
- prefira COM quando o usuário precisa abrir e trabalhar no Excel imediatamente;
- prefira COM quando você quer que recursos como AutoFit sejam executados pelo próprio Excel.

Essas diretrizes são práticas, não promessas de performance. Meça no seu cenário antes de tomar decisões finais de arquitetura.

---

## 22. Exemplo completo recomendado

```delphi
procedure ExportOrders(const ADataSet: TDataSet; const AFileName: string);
begin
  TExcelExportXlsx.New
    .FromDataSet(ADataSet)
    .WithTitle('Orders')
    .SaveAs(AFileName)

    .SkipTagged(-2)
    .ExcludeFieldNames(['DebugInfo', 'RowVersion'])
    .ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])

    .BooleanText('Yes', 'No')
    .HeaderBold(True)
    .HeaderAlignment(xhaCenter)
    .BorderBlock(True)
    .GlobalAutoFit(True)

    .RuleByFieldType(ftCurrency)
      .Alignment(xhaRight)
      .NumberFormat('#,##0.00')
      .AutoFit(True)
      .Done

    .RuleByFieldType(ftMemo)
      .Alignment(xhaLeft)
      .WrapText(True)
      .Width(45)
      .Done

    .RuleByFieldName('CreatedAt')
      .Alignment(xhaCenter)
      .NumberFormat('yyyy-mm-dd hh:mm:ss')
      .AutoFit(True)
      .Done

    .RuleByFieldName('CustomerCode')
      .StoreAsText(True)
      .AutoFit(True)
      .Done

    .RuleByFieldName('AmountAsText')
      .NumberFormat('#,##0.00')
      .StoreAsNumber(True)
      .AutoFit(True)
      .Done

    .Execute;
end;
```

---

## 23. Erros comuns

### Usar COM quando só precisa gerar arquivo

Se a aplicação só precisa de um `.xlsx`, prefira `TExcelExportXlsx`.

COM exige Excel instalado e depende do ambiente local do usuário.

### Usar `NumberFormat('@')` achando que isso sempre força texto

`NumberFormat` é formatação. Para garantir armazenamento textual, use:

```delphi
.StoreAsText(True)
```

### Esquecer `SaveAs` no OpenXML

O backend OpenXML sempre precisa de arquivo de destino.

```delphi
.SaveAs('export.xlsx')
```

### Exportar campos técnicos por engano

Neste guia, "campos técnicos" significa campos que ajudam a aplicação a funcionar, mas que normalmente não devem aparecer em uma planilha entregue ao usuário, como chaves internas, campos de auditoria, `RowVersion`, payloads de integração, blobs, streams ou códigos usados apenas pelo sistema.

Use exclusões:

```delphi
.SkipTagged(-2)
.ExcludeFieldNames(['DebugInfo', 'RowVersion'])
.ExcludeFieldTypes([ftBlob, ftGraphic, ftStream])
```

### Esperar recursos fora do escopo

ExcelExport4D não é uma biblioteca completa de manipulação de Excel. Ele não lê workbooks existentes, não trabalha com templates, não gera gráficos e não calcula fórmulas.

---

## 24. Limitações

Esta versão é focada em exportação tabular.

Ela não tenta:

- ler ou editar arquivos `.xlsx` existentes;
- fazer append em workbook existente;
- usar templates;
- gerar gráficos;
- gerar tabelas dinâmicas;
- calcular fórmulas;
- criar fórmulas automaticamente;
- aplicar formatação condicional;
- mesclar células;
- manipular imagens;
- criar relatórios complexos com múltiplos blocos por aba;
- funcionar como writer streaming para datasets extremamente grandes.

Essas fronteiras são intencionais. ExcelExport4D existe para exportar datasets para planilhas de forma previsível, não para ser uma biblioteca completa de manipulação de Excel.

---

## 25. Próximos passos

Depois de dominar o uso básico, veja também:

- [README.md](../README.md) para visão geral;
- [Architecture.md](Architecture.md) para detalhes internos;
- [examples/BasicDemo](../examples/BasicDemo) para validação manual e exemplos visuais.

---

## 26. Resumo prático

Use **COM** quando o usuário precisa trabalhar no Excel imediatamente.

Use **OpenXML** quando a aplicação precisa apenas gerar um arquivo `.xlsx`.

Use regras por tipo para comportamento geral.

Use regras por nome para exceções específicas.

Use `StoreAsText(True)` quando preservar o valor textual é mais importante que permitir cálculo.

Use `StoreAsNumber(True)` quando um texto representa um número e precisa se comportar como número no Excel.

Use exclusões para impedir que campos técnicos, internos ou binários entrem na planilha.

Esse é o núcleo do ExcelExport4D.
