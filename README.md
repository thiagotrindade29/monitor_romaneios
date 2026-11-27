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

## Regras iniciais (confirmar antes do uso oficial)
- Linhas sem romaneio e linhas de total são ignoradas.
- Registros agrupados por número de romaneio.
- Um romaneio é pendente se nenhuma linha daquele romaneio tiver indicador `Expedido` preenchido.
- A data de referência inicial é `Faturamento` (usar data de liberação financeira real quando disponível).
- Mais de 2 dias corridos: CRÍTICO; 2 dias: ATENÇÃO; 0–1 dia: NORMAL.
- Quantidade e valor são somados por romaneio.

Este protótipo não altera sistemas corporativos; processa o arquivo que o usuário seleciona.
