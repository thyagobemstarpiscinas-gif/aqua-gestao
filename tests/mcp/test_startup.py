import pytest
from integrations.acqua_mcp.sheets import LazyStore
from integrations.acqua_mcp.server import resource_from_env


def test_lazy_store_nao_abre_google_no_startup_e_reusa_conexao():
    chamadas = []
    class Store:
        def clientes(self): return ['ficticio']
        def visitas(self): return []
    def factory():
        chamadas.append(1)
        return Store()
    store = LazyStore(factory)
    assert chamadas == []
    assert store.clientes() == ['ficticio']
    assert store.visitas() == []
    assert chamadas == [1]


def test_falha_google_nao_vira_vazio_nem_fica_em_cache():
    chamadas = []
    def factory():
        chamadas.append(1)
        raise ValueError('sem configuração')
    store = LazyStore(factory)
    for _ in range(2):
        with pytest.raises(ValueError, match='sem configuração'):
            store.clientes()
    assert chamadas == [1,1]


def test_resource_render_url_e_explicito(monkeypatch):
    monkeypatch.delenv('ACQUA_MCP_RESOURCE', raising=False)
    monkeypatch.setenv('RENDER_EXTERNAL_URL', 'https://acqua-ficticio.onrender.com')
    assert resource_from_env() == 'https://acqua-ficticio.onrender.com/mcp'
    monkeypatch.setenv('ACQUA_MCP_RESOURCE', 'https://outro.example.com/mcp')
    assert resource_from_env() == 'https://outro.example.com/mcp'
    monkeypatch.setenv('ACQUA_MCP_RESOURCE', 'http://inseguro.example.com/mcp')
    with pytest.raises(ValueError): resource_from_env()


def test_resource_nao_inventa_endereco(monkeypatch):
    monkeypatch.delenv('ACQUA_MCP_RESOURCE', raising=False)
    monkeypatch.delenv('RENDER_EXTERNAL_URL', raising=False)
    with pytest.raises(ValueError): resource_from_env()


def test_erro_google_diagnostica_codigo_sem_dados_privados(monkeypatch, caplog):
    from integrations.acqua_mcp import sheets
    class UpstreamError(Exception):
        response = type('Response', (), {'status_code': 403})()
        error = {'status': 'PERMISSION_DENIED', 'message': 'chave-privada-ficticia',
                 'details': [{'reason': 'SERVICE_DISABLED', 'metadata': {'secret': 'nao-registrar'}}]}
    def fail():
        try:
            raise UpstreamError('conteudo-confidencial')
        except UpstreamError as cause:
            raise PermissionError() from cause
    monkeypatch.setattr(sheets, '_store_from_env', fail)
    with pytest.raises(RuntimeError, match='Google Sheets indisponível'):
        sheets.store_from_env()
    assert 'http_status=403 reason=SERVICE_DISABLED' in caplog.text
    assert 'chave-privada' not in caplog.text
    assert 'conteudo-confidencial' not in caplog.text
    assert 'nao-registrar' not in caplog.text
