import asyncio
import time

import jwt
import pytest
from cryptography.hazmat.primitives.asymmetric import rsa

from integrations.acqua_mcp.auth import JWTVerifier


def make_verifier(monkeypatch):
    private = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    verifier = JWTVerifier('https://auth.example.com/', 'https://mcp.example.com/mcp',
                           'https://auth.example.com/.well-known/jwks.json', ['user-ficticio'])
    monkeypatch.setattr(verifier.jwks, 'get_signing_key_from_jwt',
                        lambda token: type('Key', (), {'key': private.public_key()})())
    claims = dict(iss='https://auth.example.com/', aud='https://mcp.example.com/mcp', sub='user-ficticio',
                  iat=int(time.time())-10, exp=int(time.time())+300, scope='acqua:read acqua:write')
    return verifier, private, claims


def test_jwt_real_assinado_e_usuario_permitido(monkeypatch):
    verifier, private, claims = make_verifier(monkeypatch)
    token = jwt.encode(claims, private, algorithm='RS256')
    r = asyncio.run(verifier.verify_token(token))
    assert r.subject == 'user-ficticio' and r.scopes == ['acqua:read', 'acqua:write']


@pytest.mark.parametrize('change', [dict(aud='outra-api'), dict(iss='https://outro.example.com/'),
                                     dict(sub='outro-usuario'), dict(exp=1)])
def test_jwt_rejeita_audience_issuer_usuario_expirado(monkeypatch, change):
    verifier, private, claims = make_verifier(monkeypatch)
    claims.update(change)
    assert asyncio.run(verifier.verify_token(jwt.encode(claims, private, algorithm='RS256'))) is None


def test_jwt_rejeita_assinatura_incorreta(monkeypatch):
    verifier, private, claims = make_verifier(monkeypatch)
    outra = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    assert asyncio.run(verifier.verify_token(jwt.encode(claims, outra, algorithm='RS256'))) is None


def test_config_rejeita_sem_usuario_e_jwks_externo():
    with pytest.raises(ValueError):
        JWTVerifier('https://auth.example.com/', 'https://mcp.example.com/mcp', 'https://auth.example.com/jwks', [])
    with pytest.raises(ValueError):
        JWTVerifier('https://auth.example.com/', 'https://mcp.example.com/mcp', 'https://evil.example.com/jwks', ['user'])


def test_diagnostico_nao_expoe_token_ou_excecao(monkeypatch, caplog):
    verifier, _, _ = make_verifier(monkeypatch)
    def fail(token):
        raise jwt.InvalidAudienceError('dado-confidencial:' + token)
    monkeypatch.setattr(verifier, 'decode', fail)
    assert asyncio.run(verifier.verify_token('token-secreto-ficticio')) is None
    assert 'InvalidAudienceError' in caplog.text
    assert 'token-secreto-ficticio' not in caplog.text
    assert 'dado-confidencial' not in caplog.text
