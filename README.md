# Processador de Planilhas de Projetos

Script automatizado para processar, limpar e formatar planilhas Excel com dados de projetos, gerando relatórios de resultados e margens de lucro.

## 📋 Funcionalidades

- ✅ **Limpeza automática** de caracteres especiais em células Excel
- ✅ **Processamento inteligente** de valores monetários brasileiros
- ✅ **Cálculo automático** de:
  - Total de despesas do projeto
  - Resultado líquido após despesas
  - Margem de lucro (%)
- ✅ **Formatação profissional** do relatório de saída
- ✅ **Instalação automática** de dependências na primeira execução
- ✅ **Criação automática** de pastas necessárias

## 🚀 Como Usar

### Primeira Execução

```powershell
python processamento.py
```

Na primeira execução, o script irá:
1. 📦 Instalar automaticamente as dependências (`pandas` e `openpyxl`)
2. 📁 Criar a estrutura de pastas necessárias
3. 🔄 Processar os dados (se houver arquivo Excel disponível)

### Execuções Posteriores

```powershell
python processamento.py
```

Nas execuções posteriores, o script irá:
- ⏭️ Pular a instalação de dependências
- ⏭️ Pular a criação de pastas
- ✅ Apenas processar os dados

## 📁 Estrutura de Pastas

Após a primeira execução, será criada a seguinte estrutura:

```
01 - APRESENTAÇÃO SEMANAL/
├── INFORMAÇÕES/          (coloque aqui o arquivo Excel original)
│   └── seu_arquivo.xlsx
└── RESULTADOS/           (aqui será salvo o relatório processado)
    └── relatorio_resultados.xlsx
```

## 📊 Arquivo de Entrada

O arquivo Excel deve estar em:
```
01 - APRESENTAÇÃO SEMANAL/INFORMAÇÕES/
```

**Colunas esperadas:**
- `CLIENTE` - Nome do cliente/projeto
- `HONORARIOS` - Valor de honorários
- `HONORARIOS FATURADO` - Honorários faturados
- `HONORARIOS A FATURAR` - Honorários a faturar
- `HONORARIOS RECEBIDOS LIQUIDO` - Valor recebido líquido
- `VLR. DE DESP. A RECEBER DO CLIENTE` - Despesas a receber
- `VLR. DE DESP. PAGAS A FORN.` - Despesas pagas a fornecedores
- `VLR. DE TRANSF. ENVIADAS` - Transferências enviadas
- `VLR DE DEVOLUCAO DE ADTO` - Devoluções de adiantamento
- `VALOR VENDIDO` - Valor vendido
- `VALOR DAS HORAS TRAB.` - Valor das horas trabalhadas

## 📈 Arquivo de Saída

O relatório processado será salvo em:
```
01 - APRESENTAÇÃO SEMANAL/RESULTADOS/relatorio_resultados.xlsx
```

**Colunas do relatório:**
- `Cliente` - Nome do cliente
- `Honorários` - Total de honorários
- `Honorários a Faturar` - Valor a ser faturado
- `Total despesa do projeto` - Soma de despesas pagas + horas trabalhadas
- `Resultado liquido após despesas` - Lucro líquido do projeto
- `Margem projeto (%)` - Percentual de margem de lucro

## ⚙️ Requisitos

- **Python 3.6+**
- As dependências são instaladas automaticamente na primeira execução:
  - `pandas` - Processamento de dados
  - `openpyxl` - Manipulação de arquivos Excel

## 🔧 O que o Script Faz

### Etapa 1: Limpeza do Arquivo
- Remove caracteres especiais (`=` e `"`) das células
- Preserva vírgulas e pontos (mantém formatação de números)
- Salva arquivo temporário limpo

### Etapa 2: Processamento de Dados
- Converte valores monetários brasileiros para números
- Calcula despesas totais do projeto
- Calcula resultado líquido
- Calcula margem de lucro (%)
- Gera linha de totais

### Etapa 3: Formatação
- Aplica estilos profissionais (cabeçalhos, cores, bordas)
- Formata valores monetários (R$)
- Formata percentuais
- Define largura automática das colunas

### Etapa 4: Limpeza
- Remove arquivo temporário criado durante o processamento

## 📝 Exemplos de Conversão de Valores

O script converte automaticamente:
- `"2.027.384,40"` → `2027384.40`
- `"1993594,66"` → `1993594.66`
- `"2571,36"` → `2571.36`
- Valores vazios → `0.0`

## 🐛 Resolução de Problemas

### Erro: "ModuleNotFoundError: No module named 'pandas'"
Execute o script novamente. Na primeira execução, ele instalará as dependências automaticamente.

### Erro: "Nenhum arquivo Excel encontrado"
Coloque um arquivo `.xlsx` na pasta:
```
01 - APRESENTAÇÃO SEMANAL/INFORMAÇÕES/
```

### O relatório não é gerado
Verifique se o arquivo Excel possui as colunas esperadas mencionadas acima.

## 📄 Licença

Este script foi desenvolvido para processamento interno de planilhas de projetos.

## 👤 Autor

Script desenvolvido para otimização de processos de análise de projetos.

---

**Última atualização:** Fevereiro de 2026
