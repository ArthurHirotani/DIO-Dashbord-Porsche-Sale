# Porsche Sales Sanitizer e Dashboard de Vendas

Este projeto foi desenvolvido para limpar, padronizar e analisar uma base de vendas de veículos Porsche em Excel. O processo foi dividido em duas partes principais: a sanitização dos dados e a criação de um dashboard interativo.

## 1. Análise da base original

A base `Dirtybasedata_Porsche.xlsx` possuía 100 registros e apresentava diferentes inconsistências, como datas inválidas, preços em formatos variados, quilometragem em milhas e quilômetros, estados escritos por extenso ou em siglas e métodos de pagamento com diferentes padrões de escrita.

O primeiro passo foi analisar esses problemas e definir regras para que todas as informações seguissem um padrão único.

## 2. Criação das regras de sanitização

As regras foram organizadas no arquivo `schema.md`. Esse documento definiu como cada coluna deveria ser tratada, quais formatos seriam aceitos e em quais situações um valor deveria ser marcado como `INVALID`.

Esse planejamento foi importante para evitar correções baseadas somente em suposições e manter o processo consistente.

## 3. Desenvolvimento do sanitizador

O arquivo `porsche_sanitizer.py` foi desenvolvido em Python utilizando a biblioteca `openpyxl`.

O programa lê a planilha original, preserva todas as colunas existentes e adiciona uma versão sanitizada logo após cada coluna de origem. Dessa forma, é possível comparar o valor original com o resultado normalizado.

As principais normalizações realizadas foram:

* Datas convertidas para `YYYY-MM-DD`;
* Modelos Porsche padronizados;
* Anos convertidos para quatro dígitos;
* Preços transformados em valores numéricos em dólar;
* Quilometragem convertida para milhas;
* Métodos de pagamento organizados em categorias;
* Cidades formatadas corretamente;
* Estados convertidos para siglas;
* Status de entrega padronizados.

## 4. Tratamento de valores inválidos

Quando um valor não podia ser corrigido com segurança, ele era marcado como `INVALID`.

Ao final do processo, foram encontrados 24 valores inválidos, todos relacionados a datas de calendário inexistentes. As outras colunas foram completamente normalizadas.

A planilha final também recebeu melhorias visuais, como cores diferentes para colunas originais e sanitizadas, destaque em vermelho para valores inválidos, autofiltro e congelamento do cabeçalho.

## 5. Validação dos resultados

Foram realizados 77 testes unitários para verificar as regras de normalização e 10 verificações de qualidade sobre o arquivo final.

Esses testes garantiram que nenhuma coluna original fosse removida, que os valores sanitizados não ficassem em branco e que os resultados respeitassem os padrões definidos.

## 6. Criação do dashboard

Depois da sanitização, foi desenvolvido um dashboard interativo em HTML utilizando os dados do arquivo `Porche_Database_Sanetizado.xlsx`.

O dashboard permite filtrar as vendas por:

* Modelo Porsche;
* Ano do modelo;
* Estado;
* Método de pagamento;
* Período da venda.

Também foram criados indicadores para mostrar:

* Quantidade total de vendas;
* Receita total;
* Ticket médio;
* Ano com mais vendas;
* Modelo mais vendido.

Os gráficos foram renderizados com HTML Canvas e apresentam informações sobre vendas por ano, modelos mais vendidos, métodos de pagamento e receita por estado.

Também foi adicionada uma análise dos modelos mais populares em cada cidade, permitindo identificar quais veículos possuem maior procura em cada região.

## 7. Interface e experiência visual

O visual do dashboard foi inspirado no site oficial da Porsche, utilizando uma combinação de preto, branco, cinza e vermelho.

A proposta foi criar uma interface elegante, moderna e fácil de utilizar. Uma imagem de um Porsche também foi adicionada à tela inicial como elemento decorativo, utilizando um degradê para preservar a leitura dos textos.

O dashboard funciona em computadores, tablets e celulares e permite exportar os dados filtrados em CSV.

## Arquivos do projeto

### `Dirtybasedata_Porsche.xlsx`

É a base original do projeto. Contém os 100 registros de vendas antes da limpeza, com datas, preços, quilometragens, estados e outras informações em formatos inconsistentes.

### `schema.md`

Contém as regras utilizadas na sanitização. Funciona como uma documentação técnica que define os formatos aceitos, os padrões de saída e quando um valor deve ser considerado `INVALID`.

### `porsche_sanitizer.py`

É o programa principal em Python. Ele lê a base original, aplica as regras definidas no schema e gera uma nova planilha com as colunas sanitizadas.

### `Porche_Database_Sanetizado.xlsx`

É a planilha final gerada pelo sanitizador. Mantém os dados originais e adiciona as colunas padronizadas, permitindo comparar os valores antes e depois do tratamento.

### `Index.csv`

É uma versão mais simples e leve da base sanitizada, contendo apenas as colunas utilizadas nas análises. Pode ser aberta em diferentes ferramentas de dados e facilita consultas, testes e futuras visualizações.

### `porsche_sales_dashboard.html`

É o dashboard interativo do projeto. Apresenta os indicadores, gráficos, filtros e análises comerciais. O arquivo pode ser aberto diretamente no navegador e não precisa de instalação para funcionar.

## Principais aprendizados

Durante o desenvolvimento, foi possível entender que a limpeza de dados exige regras claras, principalmente quando existem valores que podem ter mais de uma interpretação.

Também ficou evidente a importância de preservar os dados originais, permitindo conferir todas as alterações realizadas.

Outro aprendizado importante foi a integração entre tratamento de dados e visualização. Uma base bem organizada permite criar gráficos, indicadores e insights mais confiáveis.

O projeto também ajudou no desenvolvimento de conhecimentos em Python, Excel, testes, validação de dados, HTML, CSS, JavaScript, Canvas e criação de dashboards voltados para decisões de negócio.

## Resultado final

O projeto resultou em uma base de dados sanitizada e validada, acompanhada de um dashboard interativo para análise das vendas.

Foram processadas 100 linhas, com 24 datas inválidas corretamente identificadas e todas as demais informações normalizadas. O resultado facilita a consulta dos dados e a identificação de padrões de vendas por modelo, ano, estado e cidade.
