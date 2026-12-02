"""Adaptador de planilha. Acrescenta linhas atômicas, sem importar/executar app.py."""
class SheetsStore:
    def __init__(self, spreadsheet):
        self.book = spreadsheet
        self.cadastro = spreadsheet.worksheet('👥 Clientes')
        self.vis = spreadsheet.worksheet('🔬 Visitas')
        if self.vis.col_count < 26:
            raise ValueError('Esquema de Visitas incompatível: esperado A:Z; nenhuma coluna foi criada.')

    def clientes(self):
        return self.cadastro.get('A:P')

    def visitas(self):
        return self.vis.get('A:Z')

    def append(self, row):
        # appendCells usa a última linha com dados, sem sobrescrever células existentes.
        # stringValue impede execução de fórmulas vindas de áudio/texto.
        self.book.batch_update({'requests': [{'appendCells': {
            'sheetId': self.vis.id,
            'rows': [{'values': [{'userEnteredValue': {'stringValue': str(v)}} for v in row]}],
            'fields': 'userEnteredValue'}}]})


def store_from_env():
    import json
    import os
    import gspread
    from google.oauth2.service_account import Credentials
    sid = os.environ['ACQUA_SHEETS_ID']
    # Credencial dedicada fornecida como secret no host; nunca ler secrets do Streamlit.
    scopes = ['https://www.googleapis.com/auth/spreadsheets']
    if os.environ.get('ACQUA_GOOGLE_CREDENTIALS_JSON'):
        credentials = Credentials.from_service_account_info(json.loads(os.environ['ACQUA_GOOGLE_CREDENTIALS_JSON']), scopes=scopes)
    else:
        credentials = Credentials.from_service_account_file(os.environ['GOOGLE_APPLICATION_CREDENTIALS'], scopes=scopes)
    return SheetsStore(gspread.authorize(credentials).open_by_key(sid))


class LazyStore:
    """Só abre a planilha depois de uma ferramenta autenticada solicitar dados.

    Permite verificar health/OAuth durante configuração, sem credencial Google.
    Falhas não são transformadas em lista vazia nem guardadas como sucesso.
    """
    def __init__(self, factory=store_from_env):
        import threading
        self.factory = factory
        self._store = None
        self._lock = threading.RLock()

    def _get(self):
        with self._lock:
            if self._store is None:
                self._store = self.factory()
            return self._store

    def clientes(self):
        return self._get().clientes()

    def visitas(self):
        return self._get().visitas()

    def append(self, row):
        return self._get().append(row)
