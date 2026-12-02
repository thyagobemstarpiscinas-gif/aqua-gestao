"""Adaptador de planilha. Acrescenta linhas atômicas, sem importar/executar app.py."""
import logging

logger = logging.getLogger(__name__)


def _log_connection_failure(exc):
    # Mensagens/corpos de erro e credenciais nunca entram no log. Só códigos
    # conhecidos do Google ajudam a distinguir API desativada de falta de acesso.
    allowed = {'SERVICE_DISABLED', 'ACCESS_TOKEN_SCOPE_INSUFFICIENT',
               'PERMISSION_DENIED', 'UNAUTHENTICATED', 'NOT_FOUND'}
    status, reason = None, 'unknown'
    current = exc
    for _ in range(4):
        response = getattr(current, 'response', None)
        code = getattr(response, 'status_code', None)
        if isinstance(code, int):
            status = code
        error = getattr(current, 'error', None)
        if isinstance(error, dict):
            if error.get('status') in allowed:
                reason = error['status']
            for detail in error.get('details', []):
                if isinstance(detail, dict) and detail.get('reason') in allowed:
                    reason = detail['reason']
        current = getattr(current, '__cause__', None) or getattr(current, '__context__', None)
        if current is None:
            break
    logger.warning('Sheets connection failed: kind=%s http_status=%s reason=%s',
                   type(exc).__name__, status, reason)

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


def _store_from_env():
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


def store_from_env():
    try:
        return _store_from_env()
    except Exception as exc:
        _log_connection_failure(exc)
        raise RuntimeError('Acesso ao Google Sheets indisponível.') from None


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
