name: Sincronizar Drive a Supabase
on:
  schedule:
    - cron: '*/5 * * * *' # Se ejecuta cada 5 minutos automáticamente
  workflow_dispatch:      # Permite ejecutarlo manualmente con 1 clic

jobs:
  sync:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/setup-python@v5
        with:
          python-version: '3.11'
      - name: Instalar dependencias
        run: pip install -r requirements.txt
      - name: Crear archivo de credenciales Google
        run: echo '${{ secrets.GOOGLE_CREDENTIALS_JSON }}' > credenciales_google.json
      - name: Ejecutar sincronización
        env:
          SUPABASE_URL: ${{ secrets.SUPABASE_URL }}
          SUPABASE_SERVICE_ROLE_KEY: ${{ secrets.SUPABASE_SERVICE_ROLE_KEY }}
        run: python sync_drive.py
