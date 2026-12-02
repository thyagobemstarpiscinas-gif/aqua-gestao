"""Importação RT semanal na data real, com seleção independente por piscina."""
from datetime import datetime
from utils.datas_visitas import normalizar_data_visita


def selecionar_visitas_rt_semanais(lancamentos):
    """Primeira coleta informada por piscina/semana ISO; não muda datas nem origem.

    Recebe apenas visitas já filtradas como RT pelo chamador. Preserva ordem e
    originais. Visitas sem piscinas mantêm a regra legada de uma por semana.
    """
    vistos, resultado = set(), []
    for lc in lancamentos or []:
        try:
            d = datetime.strptime(normalizar_data_visita(lc.get('data', '')), '%d/%m/%Y').date()
        except (TypeError, ValueError):
            continue
        iso = d.isocalendar()
        piscinas = lc.get('piscinas')
        if not piscinas:
            chave = (iso.year, iso.week, '')
            if chave not in vistos:
                vistos.add(chave)
                resultado.append(lc)
            continue
        selecionadas = []
        for p in piscinas:
            chave = (iso.year, iso.week, str(p.get('nome', '')).strip().casefold())
            if chave not in vistos:
                vistos.add(chave)
                selecionadas.append(p)
        if selecionadas:
            resultado.append(dict(lc, piscinas=selecionadas))
    return resultado
