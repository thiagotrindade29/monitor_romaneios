# Monitor de Romaneios — MVP

## Requisitos
- Python 3.10 ou superior

## Windows / VS Code
1. Abra esta pasta no VS Code.
2. No terminal, crie o ambiente:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
3. Instale:
   ```powershell
   pip install -r requirements.txt
   ```
4. Execute:
   ```powershell
   streamlit run app.py
   ```

## Docker no Windows
Com Docker Desktop instalado e aberto, na primeira vez execute na pasta do projeto:
```powershell
docker compose up -d --build
```

Depois, acesse http://localhost:8501. O container reinicia automaticamente quando o Docker voltar a iniciar. Para isso acontecer após ligar o Windows, ative **Start Docker Desktop when you sign in** nas configurações do Docker Desktop. O endereço fica restrito ao próprio computador.

Para parar a aplicação:
```powershell
docker compose down
```

## Uso no dia a dia
O monitor tem dois cenários, cada um na sua aba:

| Aba | Arquivo do ERP | Pergunta que responde |
|---|---|---|
| **Separação — não confirmados** | Lista de separação (pedidos em andamento) | Por que o romaneio está parado? |
| **Confirmados com NF — aguardando expedição** | Lista de separação filtrada pelos confirmados com NF | Por que ainda não foi expedido? |

1. Baixe os relatórios do ERP (`.xls` ou `.xlsx`, sem converter).
2. Abra o app, confira a **Data de referência** e carregue cada arquivo na sua aba (pode ser só um). O formato é detectado automaticamente.
3. Ajuste na barra lateral os prazos de **ATENÇÃO** e **CRÍTICO** de cada cenário (padrão: 2 e 3 dias desde o faturamento).
4. Use os filtros de cada aba (criticidade, transportadora, cliente, período).
5. Clique em **Exportar Excel**. Sai um arquivo só, com resumo geral e, por cenário, a visão filtrada, todos os pendentes e o resumo por transportadora — cabeçalho fixo com filtro, datas reais, valores em R$ e criticidade colorida.

Linhas sem romaneio e a linha "Total geral" do ERP são ignoradas. Arquivos `.xls` que na verdade são páginas HTML ainda não são suportados; o app avisa quando isso acontece.

## Regras iniciais (confirmar antes do uso oficial)
- Linhas sem romaneio e linhas de total são ignoradas.
- Registros agrupados por número de romaneio.
- Um romaneio é pendente se nenhuma linha daquele romaneio tiver indicador `Expedido` preenchido.
- A data de referência inicial é `Faturamento` (usar data de liberação financeira real quando disponível).
- Prazos padrão (ajustáveis por cenário na tela): 3 dias corridos ou mais CRÍTICO; 2 dias ATENÇÃO; 0–1 dia NORMAL.
- Quantidade e valor são somados por romaneio.

Este protótipo não altera sistemas corporativos; processa o arquivo que o usuário seleciona.
