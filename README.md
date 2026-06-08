# Leitor de Faturas

Aplicação local em Python com interface web para ler PDFs de faturamento, extrair quantidades de impressão por órgão/mês e gerar uma planilha Excel a partir de um modelo sanitizado.

## Como Rodar

Execute:

```bat
iniciar.bat
```

Depois acesse:

```text
http://127.0.0.1:8765
```

## Gerar Executável

Execute:

```bat
build_exe.bat
```

O executável será criado em `dist/LeitorDeFaturas.exe`.

## Observação

Arquivos sensíveis como PDFs, planilhas geradas, logs, builds e saídas de teste ficam fora do Git pelo `.gitignore`.
