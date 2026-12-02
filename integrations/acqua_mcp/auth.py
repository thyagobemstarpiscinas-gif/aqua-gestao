"""Resource server OAuth: valida assinatura, issuer, audience, expiração e usuário permitido."""
import asyncio
from urllib.parse import urlsplit

import jwt
from mcp.server.auth.provider import AccessToken, TokenVerifier


def https_url(value):
    u = urlsplit(value)
    if u.scheme != 'https' or not u.hostname or u.username or u.password or u.fragment or u.query:
        raise ValueError('Configure uma URL HTTPS válida, sem credenciais/query/fragmento.')
    return value


class JWTVerifier(TokenVerifier):
    def __init__(self, issuer, resource, jwks_url, subjects):
        self.issuer = https_url(issuer)
        self.resource = https_url(resource)
        self.subjects = frozenset(subjects)
        if not self.subjects or not all(self.subjects):
            raise ValueError('Configure explicitamente os usuários autorizados do OAuth.')
        https_url(jwks_url)
        if urlsplit(jwks_url).hostname != urlsplit(issuer).hostname:
            raise ValueError('JWKS deve pertencer ao domínio do emissor configurado.')
        self.jwks = jwt.PyJWKClient(jwks_url, timeout=10)

    def decode(self, token):
        key = self.jwks.get_signing_key_from_jwt(token).key
        return jwt.decode(token, key, algorithms=['RS256'], audience=self.resource,
                          issuer=self.issuer, options={'require': ['exp', 'iat', 'sub', 'iss', 'aud']})

    async def verify_token(self, token):
        try:
            claims = await asyncio.to_thread(self.decode, token)
            if claims['sub'] not in self.subjects:
                return None
            scope = claims.get('scope', '')
            if not isinstance(scope, str):
                return None
            return AccessToken(token=token, client_id=claims.get('azp') or claims['sub'],
                               subject=claims['sub'], scopes=scope.split(), expires_at=claims['exp'],
                               resource=self.resource)
        except Exception:
            return None  # nunca devolver token/claims/detalhes criptográficos ao cliente.
