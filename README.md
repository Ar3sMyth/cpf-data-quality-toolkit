# CPF Data Quality Toolkit

Ferramenta desktop em Python para validar, normalizar, comparar e exportar bases tabulares contendo CPFs. O projeto foi adaptado para portfólio a partir de uma necessidade comum em operações orientadas por dados: reduzir inconsistências antes que uma base seja usada em análises, campanhas, integrações ou processos internos.

> Todos os exemplos são sintéticos. Nenhuma base real acompanha este repositório.

## Funcionalidades

- Leitura de arquivos CSV e XLSX.
- Detecção automática de coluna de CPF.
- Limpeza de pontuação e caracteres inválidos.
- Preenchimento de zeros à esquerda quando possível.
- Validação matemática dos dígitos verificadores do CPF.
- Comparação entre uma base principal e uma base de referência.
- Filtros dinâmicos por texto, número e data.
- Exportação de resultados em CSV ou Excel.
- Geração de arquivos de exemplo para teste local.

## Stack

- Python
- Pandas
- Tkinter
- OpenPyXL

## Como Executar

```bash
pip install -r requirements.txt
python cpf_data_quality_toolkit.py
```

## Fluxo de Uso

1. Carregue a base principal.
2. Carregue a base de referência.
3. Confirme a coluna de CPF detectada ou selecione manualmente.
4. Execute a normalização e comparação.
5. Aplique filtros, se necessário.
6. Exporte os resultados.

## Por Que Este Projeto Existe

Bases operacionais frequentemente chegam com documentos formatados de maneiras diferentes, números incompletos, campos vazios e registros duplicados. Este projeto mostra uma abordagem prática para aumentar a confiabilidade desses dados antes do uso.

## Cuidados de Privacidade

Este repositório não inclui planilhas reais, resultados de produção, dados pessoais, credenciais ou arquivos internos. Qualquer dado gerado pelo próprio aplicativo tem finalidade demonstrativa.

## Próximas Melhorias

- Separar a lógica de negócio da interface em módulos independentes.
- Adicionar testes automatizados para validação de CPF e filtros.
- Criar versão CLI para processamento em lote.
- Adicionar screenshots da interface.
