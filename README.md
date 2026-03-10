# Comparação IOF

## Objetivo da automação
Automatizar a conciliação diária de IOF entre o relatório contábil (razão) e o relatório operacional (consulta detalhada), gerando uma planilha única com totais por data e diferença apurada.

## Problema operacional resolvido
Antes da automação, a comparação era feita manualmente em planilhas, com risco de erro de digitação, inconsistência de filtros e alto tempo de execução. Este projeto padroniza o cálculo, reduz retrabalho e acelera a identificação de divergências entre as fontes.

## Tecnologias usadas
- Python 3.10+
- pandas
- openpyxl
- JSON para parametrização de entrada, saída e regras de negócio

## Como executar
1. Crie e ative um ambiente virtual (opcional).
2. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   ```
3. Copie o arquivo de exemplo de configuração:
   ```bash
   cp config.example.json config.json
   ```
   No Windows PowerShell:
   ```powershell
   Copy-Item config.example.json config.json
   ```
4. Ajuste o `config.json` com os caminhos reais dos seus arquivos.
5. Execute a automação:
   ```bash
   python main.py --config config.json
   ```

Para testar com os dados sintéticos do repositório:
```bash
python main.py --config config.example.json
```

## Estrutura do projeto
```text
.
├── main.py
├── config.example.json
├── requirements.txt
├── .gitignore
├── README.md
└── dados_exemplo/
    ├── razao_exemplo.xlsx
    └── consulta_detalhada_exemplo.csv
```

## Regras principais de negócio
- A comparação é feita por data (`Data`) após agregação dos valores em cada fonte.
- No Razão, apenas lançamentos cuja descrição esteja em `descricoes_validas_razao` são considerados.
- No relatório de consulta, o valor de IOF é lido da coluna configurada em `coluna_valor_consulta`.
- Valores monetários são normalizados para formato numérico antes da soma.
- A divergência final é calculada como:
  `Diferenca = Total Razao - Total Consulta Detalhada`.