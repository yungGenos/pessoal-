# Integração Django para Análises IMDb

Adicionei um scaffold Django mínimo que expõe a função de análise em um endpoint HTTP.

Como usar (PowerShell):

```powershell
python -m pip install -r requirements.txt
python manage.py migrate
python manage.py runserver
```

Abra no navegador:

http://127.0.0.1:8000/run-analysis/?n=1000

Isso executa a análise sintética com `n` registros e gera arquivos `resultados_analise_web_{n}.xlsx` e `.txt` na raiz do projeto.
