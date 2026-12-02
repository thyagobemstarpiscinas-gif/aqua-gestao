import asyncio
import copy
import json
from datetime import date
from uuid import uuid4

import pytest
from starlette.testclient import TestClient
from mcp.server.auth.provider import AccessToken, TokenVerifier

from integrations.acqua_mcp.models import Medicao
from integrations.acqua_mcp.service import AcquaService, RegistroIndisponivel
from integrations.acqua_mcp.sheets import SheetsStore
from integrations.acqua_mcp.server import create_server


class MemoryStore:
    def __init__(self):
        self.rows = []
        self.fail_after_append = False
        self.fail_before_append = False
        self.fail_read = False
        self.clients = [['', 'C001', 'Alfa Fictício', '120', '', '', 'Endereço fictício', '', 'Ativo',
                         '100', '20', '', 'Aqua Gestão', '', '', ''],
                        ['', 'C002', 'Beta Fictício', '100', '', '', '', '', 'Ativo', '100', '', '', 'Bem Star Piscinas']]

    def clientes(self):
        return copy.deepcopy(self.clients)

    def visitas(self):
        if self.fail_read:
            raise OSError('indisponível')
        return copy.deepcopy(self.rows)

    def append(self, row):
        if self.fail_before_append:
            raise OSError('timeout')
        self.rows.append(copy.deepcopy(row))
        if self.fail_after_append:
            raise OSError('timeout depois de gravar')


@pytest.fixture
def setup():
    store = MemoryStore()
    service = AcquaService(store, responsavel='RT Fictício', escrita=True, hoje=lambda: date(2026, 12, 2))
    data = dict(operacao_id=str(uuid4()), cliente_id='C001', data_coleta='2026-12-02', origem='RT',
                fonte_tipo='audio', fonte_referencia='mensagem-ficticia-1', transcricao='Adulto: pH 7,4; cloro livre zero.',
                piscinas=[dict(nome='Piscina Adulto', ph='7,4', cloro_livre=0, cloro_total='0,20', turbidez=0)])
    return store, service, data


def test_quarta_multiplas_piscinas_roundtrip_exportacao(setup):
    store, service, data = setup
    data['piscinas'].append(dict(nome='Piscina Infantil', ph=7.5, cloro_livre=1.8))
    assert service.previa(data)['status'] == 'validado_sem_gravar'
    assert store.rows == []
    r = service.registrar(data)
    assert r['status'] == 'salvo_e_conferido'
    row = store.rows[0]
    assert len(row) == 26
    assert row[2] == '02/12/2026' and row[6] == '0.0' and row[25] == '12/2026'
    p = json.loads(row[22])
    assert p['visita_rt_semanal'] is True and p['tipo_visita'] == 'RT semanal'
    assert p['piscinas'][0]['turbidez'] == '0.0' and p['piscinas'][0]['orp'] == ''
    result = service.exportar_mes('C001', '2026-12')
    assert len(result['dados_relatorio']['analises']) == 2
    assert result['dados_relatorio']['analises'][0]['data'] == '02/12/2026'
    assert 'art_status' not in result['dados_relatorio']
    assert service.exportar_mes('C001', '2026-11')['dados_relatorio']['analises'] == []


def test_reenvio_idempotente_e_conteudo_diferente_bloqueado(setup):
    store, service, data = setup
    original = service.registrar(data)
    assert service.registrar(data) == original
    assert service.consultar(data['operacao_id']) == original
    assert len(store.rows) == 1
    data['piscinas'][0]['ph'] = 8
    with pytest.raises(RegistroIndisponivel):
        service.registrar(data)
    assert len(store.rows) == 1


def test_mesmo_dia_outro_id_nao_duplica(setup):
    store, service, data = setup
    service.registrar(data)
    data['operacao_id'] = str(uuid4())
    with pytest.raises(RegistroIndisponivel, match='Já há medição'):
        service.registrar(data)
    assert len(store.rows) == 1


def test_timeout_apos_append_reconcilia_sem_segunda_escrita(setup):
    store, service, data = setup
    store.fail_after_append = True
    assert service.registrar(data)['status'] == 'salvo_e_conferido'
    assert service.registrar(data)['status'] == 'salvo_e_conferido'
    assert len(store.rows) == 1


def test_falha_antes_append_nao_anuncia_salvo(setup):
    store, service, data = setup
    store.fail_before_append = True
    with pytest.raises(RegistroIndisponivel, match='não confirmada'):
        service.registrar(data)
    assert store.rows == []


@pytest.mark.parametrize('field,value', [('cliente_id', 'C002'), ('data_coleta', '2026-12-03'),
                                         ('origem', 'Operador'), ('data_coleta', '2026-02-30')])
def test_identidade_data_origem_invalida(setup, field, value):
    store, service, data = setup
    data[field] = value
    with pytest.raises(ValueError):
        service.registrar(data)
    assert store.rows == []


@pytest.mark.parametrize('field,value', [('ph', 15), ('ph', True), ('ph', float('nan')),
                                         ('cloro_livre', -1), ('turbidez', '0,48 NTU')])
def test_valores_invalidos_nao_gravam(setup, field, value):
    store, service, data = setup
    data['piscinas'][0][field] = value
    with pytest.raises(ValueError):
        service.registrar(data)
    assert store.rows == []


def test_piscina_desconhecida_e_parametro_extra_nao_gravam(setup):
    store, service, data = setup
    data['piscinas'][0]['nome'] = 'Infantil'
    with pytest.raises(ValueError):
        service.registrar(data)
    data['piscinas'][0]['nome'] = 'Piscina Adulto'
    data['is_admin'] = True
    with pytest.raises(ValueError):
        service.registrar(data)
    assert store.rows == []


def test_zero_total_menor_preservado_com_aviso(setup):
    store, service, data = setup
    data['piscinas'][0].update(cloro_livre=2, cloro_total=1)
    assert service.previa(data)['avisos']
    service.registrar(data)
    assert json.loads(store.rows[0][22])['piscinas'][0]['cloraminas'] == ''


def test_escrita_desabilitada(setup):
    store, service, data = setup
    service.escrita = False
    with pytest.raises(PermissionError):
        service.registrar(data)
    assert store.rows == []


def test_nome_duplicado_no_cadastro_bloqueia(setup):
    store, service, data = setup
    store.clients.append(copy.deepcopy(store.clients[0]))
    with pytest.raises(RegistroIndisponivel):
        service.registrar(data)
    assert store.rows == []


def test_escrita_sheets_append_atomic_stringvalues():
    class Book:
        def worksheet(self, name):
            return type('Sheet', (), dict(col_count=28, id=123))()
        def batch_update(self, request):
            self.request = request
    book = Book()
    SheetsStore(book).append(['=IMPORTXML("example")', '0'])
    r = book.request['requests'][0]['appendCells']
    assert r['sheetId'] == 123
    assert r['rows'][0]['values'][0] == {'userEnteredValue': {'stringValue': '=IMPORTXML("example")'}}
    assert 'range' not in r


class FakeVerifier(TokenVerifier):
    async def verify_token(self, token):
        if token == 'ficticio':
            return AccessToken(token=token, client_id='teste', scopes=['acqua:read'], resource='https://mcp.example.com/mcp')
        return None


def test_http_real_rejeita_anonimo_e_publica_metadata(setup):
    _, service, _ = setup
    mcp = create_server(service, issuer='https://auth.example.com/', resource='https://mcp.example.com/mcp', verifier=FakeVerifier())
    with TestClient(mcp.streamable_http_app(), base_url='https://mcp.example.com') as client:
        r = client.post('/mcp', json={'jsonrpc': '2.0', 'id': 1, 'method': 'initialize', 'params': {}})
        assert r.status_code == 401
        assert 'resource_metadata=' in r.headers['www-authenticate']
        metadata = client.get('/.well-known/oauth-protected-resource/mcp')
        assert metadata.status_code == 200
        assert metadata.json()['resource'] == 'https://mcp.example.com/mcp'
        assert client.get('/health').json()['status'] == 'ok'


def test_protocolo_mcp_initialize_e_list_tools_e_write_scope(setup):
    store, service, data = setup
    mcp = create_server(service, issuer='https://auth.example.com/', resource='https://mcp.example.com/mcp', verifier=FakeVerifier())
    headers = {'Authorization': 'Bearer ficticio', 'Accept': 'application/json, text/event-stream'}
    with TestClient(mcp.streamable_http_app(), base_url='https://mcp.example.com', headers=headers) as client:
        init = client.post('/mcp', json={'jsonrpc':'2.0','id':1,'method':'initialize','params':{
            'protocolVersion':'2025-11-25', 'capabilities':{}, 'clientInfo':{'name':'teste','version':'1'}}})
        assert init.status_code == 200, init.text
        assert 'result' in init.json()
        result = client.post('/mcp', json={'jsonrpc':'2.0','id':2,'method':'tools/list','params':{}})
        assert result.status_code == 200
        tools = {t['name']: t for t in result.json()['result']['tools']}
        assert set(tools) == {'listar_condominios','preparar_medicao','registrar_medicao','consultar_operacao','exportar_medicoes_mes'}
        assert tools['registrar_medicao']['annotations']['readOnlyHint'] is False
        denied = client.post('/mcp', json={'jsonrpc':'2.0','id':3,'method':'tools/call',
                             'params':{'name':'registrar_medicao','arguments':{'dados':data}}})
        assert denied.json()['result']['isError'] is True
        assert store.rows == []


def test_releitura_detecta_payload_alterado(setup):
    store, service, data = setup
    service.registrar(data)
    p = json.loads(store.rows[0][22])
    p['piscinas'][0]['ph'] = '8.5'
    store.rows[0][22] = json.dumps(p)
    with pytest.raises(RegistroIndisponivel):
        service.consultar(data['operacao_id'])
    with pytest.raises(RegistroIndisponivel):
        service.registrar(data)


def test_selecao_semanal_por_piscina_data_real():
    from utils.rt_selecao_semanal import selecionar_visitas_rt_semanais
    a = dict(data='02/12/2026', piscinas=[dict(nome='Piscina Adulto', ph='7.4')])
    b = dict(data='02/12/2026', piscinas=[dict(nome='Piscina Infantil', ph='7.5')])
    repetida = dict(data='03/12/2026', piscinas=[dict(nome='Piscina Adulto', ph='8')])
    proxima = dict(data='09/12/2026', piscinas=[dict(nome='Piscina Adulto', ph='7.3')])
    assert selecionar_visitas_rt_semanais([a,b,repetida,proxima]) == [a,b,proxima]
    assert a['data'] == '02/12/2026'


def test_app_importa_sem_filtro_de_terca():
    import ast
    from pathlib import Path
    tree = ast.parse(Path('app.py').read_text())
    calls = [n for n in ast.walk(tree) if isinstance(n, ast.Call) and isinstance(n.func, ast.Name)
             and n.func.id == '_limitar_lancamentos_rt_um_por_semana']
    assert calls
    assert all(isinstance(c.args[0], ast.Name) for c in calls)


def test_http_write_authorizado_roundtrip(setup):
    class Writer(TokenVerifier):
        async def verify_token(self, token):
            return AccessToken(token=token, client_id='teste', scopes=['acqua:read', 'acqua:write'],
                               resource='https://mcp.example.com/mcp')
    store, service, data = setup
    mcp = create_server(service, issuer='https://auth.example.com/', resource='https://mcp.example.com/mcp', verifier=Writer())
    headers = {'Authorization':'Bearer token-ficticio', 'Accept':'application/json, text/event-stream', 'MCP-Protocol-Version':'2025-11-25'}
    with TestClient(mcp.streamable_http_app(), base_url='https://mcp.example.com', headers=headers) as client:
        r = client.post('/mcp', json={'jsonrpc':'2.0','id':1,'method':'tools/call',
                    'params':{'name':'registrar_medicao','arguments':{'dados':data}}})
        result = r.json()['result']
        assert not result.get('isError'), result
        assert json.loads(result['content'][0]['text'])['status'] == 'salvo_e_conferido'
        assert len(store.rows) == 1


def test_piscinas_enviadas_separadamente_nao_somem_no_mensal(setup):
    from utils.bem_star_mensal import deduplicar_lancamentos
    from utils.rt_selecao_semanal import selecionar_visitas_rt_semanais
    from rt_monthly_report import exclude_operator_records
    store, service, data = setup
    service.registrar(data)
    segunda = copy.deepcopy(data)
    segunda['operacao_id'] = str(uuid4())
    segunda['piscinas'] = [dict(nome='Piscina Infantil', ph=7.5)]
    service.registrar(segunda)
    visitas = [json.loads(row[22]) for row in store.rows]
    resultado = selecionar_visitas_rt_semanais(exclude_operator_records(deduplicar_lancamentos(visitas + visitas)))
    assert [p['nome'] for v in resultado for p in v['piscinas']] == ['Piscina Adulto', 'Piscina Infantil']
