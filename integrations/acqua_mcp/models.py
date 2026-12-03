"""Entradas explícitas: ausente não é zero; limites físicos não são faixas de conformidade."""
from datetime import date
from typing import Literal
from uuid import UUID

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

PARAMETROS = ('ph', 'cloro_livre', 'cloro_total', 'alcalinidade', 'dureza',
              'cianurico', 'turbidez', 'orp', 'tds', 'temperatura')


class PiscinaMedida(BaseModel):
    model_config = ConfigDict(extra='forbid', allow_inf_nan=False)
    nome: str = Field(min_length=1, max_length=150)
    ph: float | None = Field(default=None, ge=0, le=14)
    cloro_livre: float | None = Field(default=None, ge=0)
    cloro_total: float | None = Field(default=None, ge=0)
    alcalinidade: float | None = Field(default=None, ge=0)
    dureza: float | None = Field(default=None, ge=0)
    cianurico: float | None = Field(default=None, ge=0)
    turbidez: float | None = Field(default=None, ge=0)
    orp: float | None = None
    tds: float | None = Field(default=None, ge=0)
    temperatura: float | None = Field(default=None, ge=-10, le=100)

    @field_validator(*PARAMETROS, mode='before')
    @classmethod
    def decimal(cls, valor):
        if isinstance(valor, bool):
            raise ValueError('Valor booleano não é uma medição.')
        if isinstance(valor, str):
            valor = valor.strip().replace(',', '.')
            if not valor:
                return None
        return valor

    @model_validator(mode='after')
    def tem_leitura(self):
        if not any(getattr(self, k) is not None for k in PARAMETROS):
            raise ValueError('Informe pelo menos uma medição para cada piscina.')
        return self

    def payload(self):
        dados = {'nome': self.nome}
        # Strings preservam inclusive zero nos importadores legados do app.
        dados.update({k: '' if getattr(self, k) is None else str(getattr(self, k)) for k in PARAMETROS})
        cl, ct = self.cloro_livre, self.cloro_total
        dados['cloraminas'] = str(round(ct - cl, 6)) if ct is not None and cl is not None and ct >= cl else ''
        return dados


class Medicao(BaseModel):
    model_config = ConfigDict(extra='forbid')
    operacao_id: UUID
    cliente_id: str = Field(pattern=r'^C[0-9]+$')
    data_coleta: date
    origem: Literal['RT']  # confirmar origem com o usuário; não inferir pelo nome.
    fonte_tipo: Literal['texto', 'audio', 'foto']
    fonte_referencia: str = Field(min_length=1, max_length=250)
    transcricao: str = Field(min_length=1, max_length=6000)
    piscinas: list[PiscinaMedida] = Field(min_length=1, max_length=12)
    observacao: str = Field(default='', max_length=3000)

    @model_validator(mode='after')
    def distintas(self):
        nomes = [p.nome.casefold().strip() for p in self.piscinas]
        if len(nomes) != len(set(nomes)):
            raise ValueError('Piscina repetida na mesma coleta.')
        return self
