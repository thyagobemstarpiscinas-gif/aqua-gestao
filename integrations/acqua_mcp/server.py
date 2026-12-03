"""MCP remoto autenticado, isolado do processo Streamlit."""
import os
from urllib.parse import urlsplit

from mcp.server.auth.middleware.auth_context import get_access_token
from mcp.server.auth.settings import AuthSettings
from mcp.server.fastmcp import FastMCP
from mcp.server.transport_security import TransportSecuritySettings
from mcp.types import ToolAnnotations
from pydantic import AnyHttpUrl
from starlette.responses import JSONResponse

from integrations.acqua_mcp.locking import FileLock
from integrations.acqua_mcp.auth import JWTVerifier, https_url
from integrations.acqua_mcp.models import Medicao
from integrations.acqua_mcp.service import AcquaService
from integrations.acqua_mcp.sheets import LazyStore


READ = ToolAnnotations(readOnlyHint=True, destructiveHint=False, openWorldHint=False)
WRITE = ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=True, openWorldHint=False)


def create_server(service, *, issuer, resource, verifier):
    https_url(resource)
    mcp = FastMCP('ACQUA GESTÃO', instructions=(
        'Registrar somente medições informadas pelo responsável técnico, com condomínio, piscina, data real e origem RT confirmados. '
        'Áudio deve ser transcrito antes; esclarecer leituras duvidosas. Nunca inventar ausências. '
        'Uma operacao_id UUID estável por mensagem/lote; reutilizar em toda tentativa. '
        'Somente salvo_e_conferido prova gravação. Exportar mês entrega dados para o agente de relatórios conferir, sem gerar/enviaremail.'),
        host='0.0.0.0', port=int(os.environ.get('PORT', '8000')), stateless_http=True, json_response=True,
        token_verifier=verifier, auth=AuthSettings(issuer_url=AnyHttpUrl(issuer),
            resource_server_url=AnyHttpUrl(resource), required_scopes=['acqua:read'], validate_token_resource=True),
        transport_security=TransportSecuritySettings(enable_dns_rebinding_protection=True,
            allowed_hosts=[urlsplit(resource).netloc, '127.0.0.1:*', 'localhost:*'],
            allowed_origins=[f'https://{urlsplit(resource).netloc}']))

    def permission(scope):
        token = get_access_token()
        if token is None or scope not in token.scopes:
            raise PermissionError('Ação não autorizada para esta conexão.')

    def run(action, *args):
        try:
            return action(*args)
        except (ValueError, PermissionError):
            raise
        except Exception:
            raise ValueError('Fonte indisponível. Não foi possível confirmar a operação; mantenha a operacao_id.') from None

    @mcp.tool(annotations=READ)
    def listar_condominios() -> list[dict]:
        """Use ao identificar condomínio/piscina. Retorna IDs e nomes exatos de clientes ACQUA ativos."""
        permission('acqua:read')
        return [{'id': c['id'], 'nome': c['nome'], 'piscinas': c['piscinas']} for c in run(service.clientes)]

    @mcp.tool(annotations=READ)
    def preparar_medicao(dados: Medicao) -> dict:
        """Valida sem gravar a transcrição confirmada, a data real e os parâmetros separados por piscina."""
        permission('acqua:read')
        return run(service.previa, dados)

    @mcp.tool(annotations=WRITE)
    def registrar_medicao(dados: Medicao) -> dict:
        """Acrescenta visita RT autorizada e relê o registro. Reutilize operacao_id; nunca corrige por sobrescrita."""
        permission('acqua:write')
        return run(service.registrar, dados)

    @mcp.tool(annotations=READ)
    def consultar_operacao(operacao_id: str) -> dict:
        """Use após falha/timeout para verificar se a operação já foi salva, sem gravar novamente."""
        permission('acqua:read')
        return run(service.consultar, operacao_id)

    @mcp.tool(annotations=READ)
    def exportar_medicoes_mes(cliente_id: str, competencia: str) -> dict:
        """Exporta AAAA-MM para o agente de relatórios: valores reais, fontes e pendências; não envia e-mail."""
        permission('acqua:read')
        return run(service.exportar_mes, cliente_id, competencia)

    @mcp.custom_route('/health', methods=['GET'])
    async def health(request):
        return JSONResponse({'status': 'ok', 'service': 'acqua-mcp'})

    return mcp


def resource_from_env():
    explicit = os.environ.get('ACQUA_MCP_RESOURCE')
    external = os.environ.get('RENDER_EXTERNAL_URL')
    if explicit:
        return https_url(explicit)
    if external:
        return https_url(external.rstrip('/') + '/mcp')
    raise ValueError('Configure ACQUA_MCP_RESOURCE ou a URL externa fornecida pelo Render.')


def main():
    # Falha fechada: nenhuma variável tem fallback para a produção.
    issuer = os.environ['ACQUA_OAUTH_ISSUER']
    resource = resource_from_env()
    verifier = JWTVerifier(issuer, resource, os.environ['ACQUA_OAUTH_JWKS_URL'],
                           os.environ['ACQUA_OAUTH_ALLOWED_SUBJECTS'].split(','))
    escrita = os.environ.get('ACQUA_MCP_WRITE_ENABLED') == 'true'
    lock = FileLock(os.environ['ACQUA_MCP_LOCK_FILE']) if escrita else None
    service = AcquaService(LazyStore(), responsavel=os.environ['ACQUA_RT_NOME'], escrita=escrita, lock=lock)
    create_server(service, issuer=issuer, resource=resource, verifier=verifier).run(transport='streamable-http')


if __name__ == '__main__':
    main()
