"""Serviço sem Streamlit: valida, acrescenta visita RT e confirma por releitura."""
import hashlib
import json
import threading
import re
from contextlib import nullcontext
from datetime import date, datetime
from zoneinfo import ZoneInfo

from integrations.acqua_mcp.models import Medicao, PARAMETROS
from utils.cadastro_piscinas import ler_metadados
from utils.rt_relatorio import piscinas_do_cliente

_LOCK = threading.RLock()  # implantação: somente um processo/réplica de escrita.


class RegistroIndisponivel(ValueError):
    pass


class AcquaService:
    def __init__(self, store, *, responsavel, escrita=False, hoje=None, lock=None):
        self.store, self.responsavel, self.escrita = store, responsavel, escrita
        self.lock = lock
        self.hoje = hoje or (lambda: datetime.now(ZoneInfo('America/Sao_Paulo')).date())

    def clientes(self):
        clientes = []
        for row in self.store.clientes():
            r = list(row) + [''] * max(0, 16-len(row))
            if not re.fullmatch(r'C[0-9]+', str(r[1])):
                continue
            if str(r[8]).strip().casefold() != 'ativo':
                continue
            if str(r[12]).strip().casefold() not in ('aqua gestão', 'acqua gestão', 'aqua gestao', 'acqua gestao', 'ambas'):
                continue
            def vol(v):
                return float(str(v).replace(',', '.')) if str(v).strip() else 0
            cliente = dict(id=r[1], nome=r[2], endereco=r[6],
                           vol_total=vol(r[3]), vol_adulto=vol(r[9]),
                           vol_infantil=vol(r[10]), vol_family=vol(r[11]),
                           cadastro_piscinas=ler_metadados(r[15]))
            cliente['piscinas'] = piscinas_do_cliente(cliente)['piscinas']
            clientes.append(cliente)
        ids = [c['id'] for c in clientes]
        nomes = [c['nome'].strip().casefold() for c in clientes]
        if len(ids) != len(set(ids)) or len(nomes) != len(set(nomes)):
            raise RegistroIndisponivel('Cadastro com ID ou nome duplicado; conferir antes de gravar.')
        return clientes

    def cliente(self, cliente_id):
        encontrados = [c for c in self.clientes() if c['id'] == cliente_id]
        if len(encontrados) != 1:
            raise RegistroIndisponivel('Cliente não localizado como ativo e vinculado à ACQUA.')
        return encontrados[0]

    def preparar(self, dados):
        m = Medicao.model_validate(dados)
        if m.data_coleta > self.hoje():
            raise ValueError('Coleta no futuro; confirme a data real.')
        c = self.cliente(m.cliente_id)
        permitidas = {p['nome'] for p in c['piscinas']}
        if not permitidas:
            raise ValueError('Identificação das piscinas ausente no cadastro. Conferir cadastro primeiro.')
        if any(p.nome not in permitidas for p in m.piscinas):
            raise ValueError('Use o nome exato da piscina retornado por listar_condominios.')
        h = hashlib.sha256(json.dumps(m.model_dump(mode='json'), sort_keys=True,
                                     ensure_ascii=False).encode()).hexdigest()
        return m, c, h

    def previa(self, dados):
        m, c, h = self.preparar(dados)
        avisos = [f'{p.nome}: cloro total inferior ao livre; conferir medições.' for p in m.piscinas
                  if p.cloro_total is not None and p.cloro_livre is not None and p.cloro_total < p.cloro_livre]
        return dict(status='validado_sem_gravar', condominio=c['nome'], dados=m.model_dump(mode='json'),
                    hash=h, avisos=avisos, unidades=dict(ph='sem unidade', cloros='mg/L',
                    alcalinidade_dureza='mg/L CaCO3', cianurico='mg/L', turbidez='NTU', orp='mV', tds='mg/L', temperatura='°C'))

    def _localizar(self, id_visita):
        linhas = [r for r in self.store.visitas() if len(r) > 1 and r[1] == id_visita]
        if len(linhas) > 1:
            raise RegistroIndisponivel('Operação duplicada na origem. Nada foi sobrescrito.')
        return linhas[0] if linhas else None

    def _confirmar(self, row, id_visita, cliente, hash_dados):
        try:
            p = json.loads(row[22])
            entrada = Medicao.model_validate(p['mcp']['entrada'])
            hash_real = hashlib.sha256(json.dumps(entrada.model_dump(mode='json'), sort_keys=True, ensure_ascii=False).encode()).hexdigest()
            ok = (hash_real == hash_dados and p['piscinas'] == [q.payload() for q in entrada.piscinas]
                  and p['data'] == entrada.data_coleta.strftime('%d/%m/%Y') and row[2] == p['data']
                  and p['observacao'] == entrada.observacao and p['visita_rt_semanal'] is True
                  and p['tipo_visita'] == 'RT semanal' and p['empresa'] == 'aqua_gestao'
                  and entrada.cliente_id == cliente['id'] and 'V-MCP-' + str(entrada.operacao_id) == id_visita
                  and row[5:11] == [p['piscinas'][0][k] for k in PARAMETROS[:6]]
                  and row[20] == p['operador']
                  and p['mcp']['transcricao'] == entrada.transcricao
                  and p['mcp']['fonte_referencia'] == entrada.fonte_referencia
                  and p['mcp']['fonte_tipo'] == entrada.fonte_tipo)
            ok = ok and (row[1] == id_visita and row[3] == cliente['id'] and row[4] == cliente['nome']
                  and p['mcp']['hash'] == hash_dados and p['id_visita'] == id_visita
                  and p['id_cliente'] == cliente['id'] and p['condominio'] == cliente['nome'])
        except (IndexError, KeyError, ValueError, TypeError):
            ok = False
        if not ok:
            raise RegistroIndisponivel('Conteúdo diferente para a mesma operação. Nada foi sobrescrito.')
        return dict(status='salvo_e_conferido', id_visita=id_visita, cliente_id=cliente['id'],
                    condominio=cliente['nome'], data=p['data'], piscinas=p['piscinas'], hash=hash_dados)

    def registrar(self, dados):
        if not self.escrita:
            raise PermissionError('Gravação desativada nesta implantação.')
        with _LOCK, (self.lock.hold() if self.lock else nullcontext()):
            m, c, h = self.preparar(dados)
            id_visita = 'V-MCP-' + str(m.operacao_id)
            existente = self._localizar(id_visita)
            if existente:
                return self._confirmar(existente, id_visita, c, h)
            # Evita repetir a mesma piscina/data com outro ID por reenvio ou ambiguidade.
            nomes = {p.nome for p in m.piscinas}
            for row in self.store.visitas():
                if len(row) < 5 or row[3] != c['id'] or row[2] != m.data_coleta.strftime('%d/%m/%Y'):
                    continue
                try:
                    p = json.loads(row[22])
                except (IndexError, TypeError, ValueError):
                    raise RegistroIndisponivel('Há registro da data sem payload legível. Conferir antes de acrescentar.')
                if not isinstance(p, dict):
                    raise RegistroIndisponivel('Registro da data inválido; conferir antes de acrescentar.')
                if p.get('arquivo_campo_ref'):
                    raise RegistroIndisponivel('Há visita com anexo externo nesta data. Conferir antes de acrescentar.')
                if not isinstance(p, dict) or not isinstance(p.get('piscinas'), list):
                    raise RegistroIndisponivel('Visita da data sem piscinas identificadas. Conferir antes de acrescentar.')
                if nomes & {q.get('nome') for q in p.get('piscinas', [])}:
                    raise RegistroIndisponivel('Já há medição desta piscina/data. Conferir; não criar outra operação para corrigir.')
            piscinas = [p.payload() for p in m.piscinas]
            payload = dict(data=m.data_coleta.strftime('%d/%m/%Y'), condominio=c['nome'], id_cliente=c['id'],
                           id_visita=id_visita, empresa='aqua_gestao', operador=self.responsavel,
                           tipo_visita='RT semanal', visita_rt_semanal=True, status='Concluída',
                           piscinas=piscinas, observacao=m.observacao,
                           mcp=dict(schema='acqua.medicao.v1', operacao_id=str(m.operacao_id), hash=h,
                                    fonte_tipo=m.fonte_tipo, fonte_referencia=m.fonte_referencia,
                                    transcricao=m.transcricao, coletado_em=m.data_coleta.isoformat(), entrada=m.model_dump(mode='json')))
            texto = json.dumps(payload, ensure_ascii=False, allow_nan=False)
            if len(texto) > 38000:
                raise ValueError('Registro excede o limite seguro de célula.')
            p = piscinas[0]
            row = ['', id_visita, payload['data'], c['id'], c['nome'],
                   *[p[k] for k in PARAMETROS[:6]], '', '', '', m.observacao, '', '', '', '',
                   'Concluída', self.responsavel, '', texto,
                   datetime.now(ZoneInfo('America/Sao_Paulo')).isoformat(), 'MCP ACQUA', m.data_coleta.strftime('%m/%Y')]
            try:
                self.store.append(row)
            except Exception:
                # Não repetir escrita em erro ambíguo: a API pode ter gravado antes do timeout.
                try:
                    recuperada = self._localizar(id_visita)
                    if recuperada:
                        return self._confirmar(recuperada, id_visita, c, h)
                except Exception:
                    pass
                raise RegistroIndisponivel('Gravação não confirmada. Consulte/reenvie a MESMA operacao_id; não crie outra.') from None
            try:
                confirmada = self._localizar(id_visita)
            except Exception:
                confirmada = None
            if confirmada is None:
                raise RegistroIndisponivel('Gravação não confirmada por releitura. Mantenha a mesma operacao_id.')
            return self._confirmar(confirmada, id_visita, c, h)

    def consultar(self, operacao_id):
        from uuid import UUID
        id_visita = 'V-MCP-' + str(UUID(operacao_id))
        row = self._localizar(id_visita)
        if row is None:
            return dict(status='nao_localizado', id_visita=id_visita)
        p = json.loads(row[22])
        return self._confirmar(row, id_visita, self.cliente(row[3]), p['mcp']['hash'])

    def exportar_mes(self, cliente_id, competencia):
        """Exporta medições rastreáveis para o agente; não inventa ART, fotos ou checklist."""
        import re
        if not re.fullmatch(r'\d{4}-\d{2}', competencia):
            raise ValueError('Competência deve ser AAAA-MM.')
        periodo = date.fromisoformat(competencia + '-01')
        c = self.cliente(cliente_id)
        analises, fontes, pendencias = [], [], []
        for row in self.store.visitas():
            if len(row) < 5 or row[3] != cliente_id or not row[1].startswith('V'):
                continue
            try:
                d = datetime.strptime(row[2], '%d/%m/%Y').date()
            except ValueError:
                continue
            if (d.year, d.month) != (periodo.year, periodo.month):
                continue
            try:
                p = json.loads(row[22])
            except (IndexError, TypeError, ValueError):
                pendencias.append(f'{row[1]}: sem payload verificável; excluído.')
                continue
            # Primeira versão exporta só registros emitidos por este MCP e íntegros.
            if not isinstance(p.get('mcp'), dict):
                pendencias.append(f'{row[1]}: registro anterior/externo ao MCP; conferir na fonte, sem misturar automaticamente.')
                continue
            self._confirmar(row, row[1], c, p['mcp']['hash'])
            if not p.get('visita_rt_semanal') or p.get('data') != row[2]:
                raise RegistroIndisponivel('Origem/data incompatível; exportação bloqueada.')
            for piscina in p['piscinas']:
                analises.append(dict(data=p['data'], piscina=piscina['nome'], origem='RT', operador=p['operador'],
                                     **{k: piscina.get(k, '') for k in PARAMETROS}))
            fontes.append(dict(id_visita=row[1], hash=p['mcp']['hash'], fonte=p['mcp']['fonte_referencia']))
        analises.sort(key=lambda a: (datetime.strptime(a['data'], '%d/%m/%Y'), a['piscina']))
        pendencias += ['Conferir ART e vigência, tipo construtivo, instrumentos e método do relatório.',
                       'Conferir fotos/legendas, checklist, EPI, recomendações e parâmetros ausentes com o RT.']
        return dict(status='dados_para_conferencia', dados_relatorio=dict(nome_condominio=c['nome'],
                    endereco_condominio=c['endereco'], mes_referencia=f'{periodo.month:02}',
                    ano_referencia=str(periodo.year), origem_dados='RT', analises=analises),
                    piscinas_cadastro=c['piscinas'], fontes=fontes, pendencias=pendencias)
