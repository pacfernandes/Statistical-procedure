#!/usr/bin/env python3
"""
ADORA Statistical Analysis and Reporting Tool

Author: Pedro Alexandre Clemente Fernandes, PhD
Version: 9.0.0

Copyright (C) 2026 Pedro Alexandre Clemente Fernandes
All rights reserved.

License: Restricted Scientific Research Software License
SPDX-License-Identifier: LicenseRef-Restricted-Scientific-Research

Authorized non-commercial scientific research use only.

Unauthorised redistribution, modification and commercial
use are prohibited, except as permitted by applicable law.

See LICENSE for the complete licensing terms.
"""
from __future__ import annotations

import datetime as dt
from collections import Counter
import io
import importlib.util
import os
import re
from pathlib import Path
import tempfile
import textwrap
from zipfile import ZipFile
from xml.etree import ElementTree

import numpy as np
import pandas as pd
from scipy.stats import mannwhitneyu
from matplotlib.figure import Figure
from matplotlib.backends.backend_agg import FigureCanvasAgg
from openpyxl.utils import get_column_letter

# Configuração estatística: dois grupos independentes, teste bilateral.
ALFA = 0.05
VERSAO = '9 — publicação científica ADORA'
FOLHAS = ('Form responses Group 1', 'Form responses group 2')
TIPOS = ('Pergunta', 'Sociodemográfico numérico', 'Categórica (moda)', 'Ignorar')


def vazio(valor):
    return pd.isna(valor) or (isinstance(valor, str) and not valor.strip())


def chave_nome(nome):
    nome = ' '.join(str(nome).split()).casefold()
    # O Forms pode introduzir espaços antes/depois dos parênteses retos.
    return re.sub(r'\s*([\[\]])\s*', r'\1', nome)


def ler_folha(ficheiro, folha, cabecalho=1):
    """Preservar cada coluna, mesmo com cabeçalhos repetidos ou vazios.

    Os rótulos mostram a letra da coluna Excel e a ocorrência do cabeçalho.
    O nome original e a posição ficam em tabela.attrs['colunas_origem'].
    """
    if cabecalho < 1:
        raise ValueError('A linha do cabeçalho deve ser pelo menos 1.')
    bruto = pd.read_excel(ficheiro, sheet_name=folha, header=None,
                          engine='openpyxl', keep_default_na=False)
    if len(bruto) <= cabecalho:
        raise ValueError(f'A folha {folha} não tem dados após o cabeçalho.')
    bruto = bruto.map(lambda v: np.nan if vazio(v) else v)
    bruto = bruto.iloc[cabecalho - 1:].dropna(axis=1, how='all')
    originais = [None if vazio(v) else str(v).strip() for v in bruto.iloc[0]]
    totais = Counter(chave_nome(n) for n in originais if n is not None)
    ocorrencias = Counter()
    nomes, metadados = [], {}
    for posicao, original in zip(bruto.columns, originais):
        letra = get_column_letter(int(posicao) + 1)
        chave = chave_nome(original) if original is not None else None
        ocorrencias[chave] += 1
        ocorrencia = ocorrencias[chave]
        repeticao = f' · ocorrência {ocorrencia:02d}' if totais[chave] > 1 else ''
        nome = f'[{letra}{repeticao}] {original if original is not None else "Sem cabeçalho"}'
        nomes.append(nome)
        metadados[nome] = {'original': original, 'chave': chave,
                          'ocorrencia': ocorrencia, 'total': totais[chave], 'coluna_excel': letra}
    tabela = bruto.iloc[1:].copy()
    tabela.columns = nomes
    tabela = tabela.dropna(how='all').reset_index(drop=True)
    tabela.attrs['colunas_origem'] = metadados
    return tabela


def numeros(serie, decimal=','):
    """Ignorar células vazias; exigir que os valores preenchidos sejam números.

    Não transforma categorias, datas ou probabilidades em classes.
    Para números guardados como texto, não usar separadores de milhares.
    """
    def converter(v):
        if isinstance(v, (bool, np.bool_, dt.date, dt.time, dt.timedelta,
                          pd.Timestamp, pd.Timedelta, np.datetime64)):
            return np.nan
        if isinstance(v, str):
            v = v.strip()
            if decimal == ',':
                if ',' in v and '.' in v:
                    return np.nan
                v = v.replace(',', '.')
        return v
    preenchidos = serie[~serie.map(vazio)]
    valores = pd.to_numeric(preenchidos.map(converter), errors='coerce').astype(float)
    if not np.isfinite(valores).all():
        raise ValueError(f'A coluna «{serie.name}» contém valores não numéricos, datas ou infinitos. '
                         'Escolha Ignorar ou corrija a codificação no Excel.')
    return valores.to_numpy()


def correspondencias(g1, g2):
    """Nomes únicos por nome; repetidos por ocorrência, se as contagens coincidem.

    Repetidos só representam a mesma pergunta se a ordem das competências
    for a mesma nas duas folhas: conferir na interface antes de selecionar.
    Contagens diferentes e cabeçalhos vazios exigem associação manual.
    """
    def grupos(tabela):
        origem = tabela.attrs.get('colunas_origem', {})
        saida = {}
        for coluna in tabela.columns:
            chave = origem[coluna]['chave'] if coluna in origem else chave_nome(coluna)
            if chave is not None:
                saida.setdefault(chave, []).append(coluna)
        return saida
    a, b = grupos(g1), grupos(g2)
    mapa = {}
    for chave, colunas in a.items():
        if len(colunas) == len(b.get(chave, [])):
            mapa.update(zip(colunas, b[chave]))
    return [(c, mapa[c]) for c in g1.columns if c in mapa]


def preparar_selecao(g1, g2, colunas1, colunas2):
    """Associar só correspondências completas selecionadas; preservar as restantes.

    As correspondências são obtidas nas folhas completas, para não renumerar
    ocorrências quando só se seleciona parte das colunas repetidas.
    None indica ausência de coluna selecionada nesse grupo.
    """
    c1, c2 = list(dict.fromkeys(colunas1)), list(dict.fromkeys(colunas2))
    if not c1 and not c2:
        raise ValueError('Selecione pelo menos uma coluna num dos grupos.')
    if any(c not in g1.columns for c in c1) or any(c not in g2.columns for c in c2):
        raise ValueError('A seleção contém uma coluna que não existe na folha.')
    mapa = {a: b for a, b in correspondencias(g1, g2) if a in c1 and b in c2}
    config = [(a, mapa.get(a), 'Ignorar') for a in c1]
    usadas = set(mapa.values())
    config.extend((None, b, 'Ignorar') for b in c2 if b not in usadas)
    return config


def associar_selecao(config, a, b):
    """Reassociar duas colunas sem perder as antigas parceiras."""
    if not a or not b:
        raise ValueError('Escolha uma coluna em cada grupo.')
    if not any(x == a for x, _, _ in config) or not any(y == b for _, y, _ in config):
        raise ValueError('Escolha apenas colunas da seleção atual.')
    if any(x == a and y == b for x, y, _ in config):
        return list(config)
    saida, tipo_novo = [], 'Ignorar'
    for x, y, tipo in config:
        if x == a or y == b:
            if tipo_novo == 'Ignorar':
                tipo_novo = tipo
            if x == a and y is not None and y != b:
                saida.append((None, y, tipo))
            if y == b and x is not None and x != a:
                saida.append((x, None, tipo))
        else:
            saida.append((x, y, tipo))
    saida.append((a, b, tipo_novo))
    return saida


def moda(valores):
    """Todas as modas; convenção: valores todos distintos => Sem moda."""
    s = pd.Series(valores)
    s = s[~s.map(vazio)]
    if s.empty:
        return 'Sem dados'
    frequencias = s.value_counts(sort=False)
    maximo = frequencias.max()
    if maximo == 1 and len(frequencias) > 1:
        return 'Sem moda'
    modas = frequencias[frequencias == maximo].index.tolist()
    if len(modas) == 1:
        return modas[0]
    def texto(v):
        if isinstance(v, (int, float, np.number)):
            return f'{v:g}'.replace('.', ',')
        return str(v)
    return ' ; '.join(texto(v) for v in modas)


def resumo(x):
    """Média, moda, mediana, amplitude interquartil, mínimo e máximo."""
    q1, mediana, q3 = np.quantile(x, [.25, .5, .75], method='linear')
    return {'Média': np.mean(x), 'Moda': moda(x), 'Mediana (Mdn)': mediana, 'IQR': q3 - q1,
            'Mínimo': np.min(x), 'Máximo': np.max(x)}


def mann_whitney(x, y):
    """U do grupo 1; Z com empates e continuidade; p bilateral; r em magnitude.

    r = abs(Z) / sqrt(n1+n2). O sinal de Z indica a direção dos postos.
    Utiliza aproximação normal para manter U, Z, p e r coerentes.
    """
    n1, n2 = len(x), len(y)
    if not n1 or not n2:
        raise ValueError('Cada grupo deve ter pelo menos um valor válido.')
    _, repeticoes = np.unique(np.concatenate([x, y]), return_counts=True)
    if len(repeticoes) == 1:
        return {'U': n1*n2/2, 'Z': np.nan, 'p': 1.0, 'r': np.nan}
    teste = mannwhitneyu(x, y, alternative='two-sided', method='asymptotic', use_continuity=True)
    u = float(teste.statistic)
    n = n1 + n2
    t = repeticoes.astype(float)
    variancia = n1*n2/12 * (n + 1 - np.sum(t**3 - t)/(n*(n-1)))
    diferenca = u - n1*n2/2
    z = (diferenca - .5*np.sign(diferenca)) / np.sqrt(variancia)
    return {'U': u, 'Z': float(z), 'p': float(teste.pvalue), 'r': abs(float(z))/np.sqrt(n)}


def observacoes_comparacao(linha, x, y):
    """Interpretar o teste sem confundir ausência de significância com igualdade."""
    if not np.isfinite(linha['Z']):
        return ('Todos os valores são iguais nos dois grupos: p = 1. '
                'Z e r não estão definidos porque a variância dos postos é nula.')
    if linha['p'] < ALFA:
        texto = 'Diferença estatisticamente significativa entre as distribuições (p < 0,05). '
        texto += ('O grupo 1 apresenta postos superiores ao grupo 2. '
                  if linha['Z'] > 0 else 'O grupo 1 apresenta postos inferiores ao grupo 2. ')
        if (linha['Mediana (Mdn) — G1'] == linha['Mediana (Mdn) — G2']
                and linha['IQR — G1'] == linha['IQR — G2']):
            texto += 'As medianas e os IQR são iguais, mas as distribuições diferem. '
    else:
        texto = ('Não se detetou uma diferença estatisticamente significativa (p ≥ 0,05). '
                 'Este resultado não demonstra igualdade entre os grupos. ')
    if min(len(x), len(y)) < 10:
        texto += 'Amostra pequena: o valor-p assintótico pode ser pouco preciso. '
    return texto.strip()


def legenda(folhas):
    """Definições visíveis numa folha Excel e no botão Legenda da janela."""
    return pd.DataFrame([
        ('Versão', VERSAO),
        ('G1', f'Grupo 1: {folhas[0]}'),
        ('G2', f'Grupo 2: {folhas[1]}'),
        ('Média', 'Média aritmética: soma dos valores válidos dividida pelo número desses valores. '
         'Apresentada nas perguntas e nos sociodemográficos numéricos. Losango verde nos box plots.'),
        ('Moda', 'Valor mais frequente. Se houver várias modas, são apresentadas todas. '
         'Convenção: se todos os valores são distintos e há mais de um, apresenta-se Sem moda.'),
        ('Mdn', 'Mediana: valor central dos dados ordenados; com um número par de valores, média dos dois centrais.'),
        ('Q1 e Q3', 'Primeiro e terceiro quartis: percentis 25 e 75, por interpolação linear. Limites da caixa no box plot.'),
        ('IQR / AIQ', 'Amplitude interquartil: Q3 − Q1. IQR e AIQ designam a mesma medida.'),
        ('Mínimo / Máximo', 'Menor e maior valor observado, incluindo os valores além dos bigodes do box plot.'),
        ('Desvio-padrão', 'Desvio-padrão amostral: raiz da soma dos quadrados dos desvios à média dividida por n−1. '
         'Não definido com uma única resposta.'),
        ('U', 'Estatística de Mann–Whitney correspondente ao grupo 1. '
         'U conta pares em que G1 excede G2, atribuindo metade aos empates. Não é necessariamente o menor U dos dois grupos.'),
        ('Z', 'U padronizado, com correção de empates e de continuidade. '
         'Z negativo: postos menores no grupo 1; Z positivo: postos maiores no grupo 1.'),
        ('p', 'Valor-p bilateral da aproximação normal. Avalia a incompatibilidade dos dados com a hipótese nula '
         'no modelo do teste. Considera-se significativo se p < 0,05. Sem correção de Holm.'),
        ('α = 0,05', 'Nível de significância de 5%. Não significa que foi calculado um intervalo de confiança de 95%.'),
        ('r', 'Magnitude da dimensão do efeito: |Z| / √(n1+n2). O sinal de Z indica a direção. '
         'Este r não é o coeficiente MCC nem a correlação bisserial de postos.'),
        ('n1 e n2', 'Números de respostas numéricas válidas em cada grupo, usados internamente no cálculo de r.'),
        ('Observações', 'Interpretação do resultado ou esclarecimento sobre medidas não aplicáveis. '
         'Nesta coluna, observações significa comentários, não número de participantes.'),
        ('Seleção independente', 'Pode selecionar uma, várias ou todas as colunas de cada grupo. '
         'Uma coluna sem parceira selecionada recebe apenas estatísticas descritivas. U, Z, p e r não se aplicam.'),
        ('A, B, …, Z, AA, AB…', 'Letras que identificam as colunas no Excel de origem, não grupos nem medidas estatísticas. '
         'A folha Identificacao relaciona cada letra com o cabeçalho original e o tipo de análise.'),
        ('[J · ocorrência 02]', 'Coluna J do Excel de origem; segunda ocorrência desse cabeçalho na respetiva folha. '
         'O número da ocorrência não é necessariamente o número da competência.'),
        ('Cabeçalhos repetidos', 'Associados pela ordem das ocorrências quando as contagens coincidem. '
         'Confirmar a ordem das competências nas duas folhas; se diferir, associar manualmente.'),
        ('Box plot', 'Caixa: Q1 a Q3; linha escura: mediana; losango verde: média. '
         'Bigodes: valores observados até aos limites de 1,5 × IQR; círculos: valores além dos bigodes.'),
        ('Categórica (moda)', 'Usa os códigos/textos originais. A média e a mediana não são calculadas '
         'porque códigos nominais, como género ou serviço, não são quantidades nem têm uma ordem numérica relevante.'),
        ('Método', 'Dois grupos independentes, Mann–Whitney bilateral assintótico. '
         'Comparação das distribuições, não um teste específico da diferença entre médias ou apenas entre medianas.'),
        ('Não definido', 'Resultado matematicamente não definido; por exemplo, Z e r quando todos os valores são iguais.'),
    ], columns=['Símbolo / elemento', 'Significado'])


def identificar_colunas(g1, g2, configuracao, folhas):
    linhas = []
    for c1, c2, tipo in configuracao:
        if tipo == 'Ignorar':
            continue
        for i, (tabela, coluna) in enumerate([(g1, c1), (g2, c2)]):
            if coluna is None:
                continue
            meta = tabela.attrs.get('colunas_origem', {}).get(coluna, {})
            linhas.append({'Grupo': f'G{i+1}', 'Folha de origem': folhas[i],
                           'Letra no Excel de origem': meta.get('coluna_excel', 'Não disponível'),
                           'Cabeçalho original': meta.get('original') or coluna,
                           'Ocorrência do cabeçalho': meta.get('ocorrencia', 1),
                           'Identificação no resultado': coluna, 'Análise': tipo})
    return pd.DataFrame(linhas)


def analisar(g1, g2, configuracao, decimal=','):
    """configuracao: lista de (coluna_grupo1, coluna_grupo2, tipo).

    tipo: Pergunta, Sociodemográfico numérico, Categórica (moda) ou Ignorar.
    Os tamanhos dos grupos podem ser diferentes. Uma coluna None significa
    que só foi selecionada uma variável no outro grupo, sem teste comparativo.
    """
    perguntas, socio, categorias, graficos, avisos = [], [], [], [], []
    vistos1, vistos2 = set(), set()
    for c1, c2, tipo in configuracao:
        if tipo == 'Ignorar':
            continue
        if tipo not in TIPOS:
            raise ValueError(f'Tipo desconhecido: {tipo}')
        if c1 is None and c2 is None:
            continue
        if (c1 is not None and c1 in vistos1) or (c2 is not None and c2 in vistos2):
            raise ValueError('Uma coluna foi associada a mais de uma comparação.')
        if c1 is not None:
            vistos1.add(c1)
        if c2 is not None:
            vistos2.add(c2)
        identificacao = {'Variável — grupo 1': c1 or 'Não selecionada',
                         'Variável — grupo 2': c2 or 'Não selecionada'}
        if tipo == 'Categórica (moda)':
            categorias.append({**identificacao, 'Moda — G1': moda(g1[c1]) if c1 is not None else 'Não selecionada',
                               'Moda — G2': moda(g2[c2]) if c2 is not None else 'Não selecionada',
                               'Observações': 'Variável categórica: apresenta-se a moda. '
                               'A média e a mediana não são aplicáveis aos códigos nominais.'})
            continue
        x = numeros(g1[c1], decimal) if c1 is not None else None
        y = numeros(g2[c2], decimal) if c2 is not None else None
        if (x is not None and not len(x)) or (y is not None and not len(y)):
            raise ValueError(f'«{c1} / {c2}»: um dos grupos não tem dados numéricos. '
                             'Marque esta linha como Ignorar.')
        if tipo == 'Pergunta':
            linha = dict(identificacao)
            for grupo, v in [('G1', x), ('G2', y)]:
                res = resumo(v) if v is not None else dict.fromkeys(
                    ['Média', 'Moda', 'Mediana (Mdn)', 'IQR', 'Mínimo', 'Máximo'], 'Não selecionada')
                linha.update({f'{nome} — {grupo}': valor for nome, valor in res.items()})
            if x is not None and y is not None:
                linha.update(mann_whitney(x, y))
                linha['Observações'] = observacoes_comparacao(linha, x, y)
            else:
                linha.update(dict.fromkeys(['U', 'Z', 'p', 'r'], 'Não aplicável'))
                linha['Observações'] = 'Apenas um grupo selecionado para esta variável: análise descritiva, sem Mann–Whitney.'
            perguntas.append(linha)
            if x is not None and y is not None and min(len(x), len(y)) < 10:
                avisos.append(f'«{c1}»: grupo com menos de 10 respostas; o p assintótico pode ser pouco preciso.')
        else:
            linha = dict(identificacao)
            for grupo, v in [('G1', x), ('G2', y)]:
                if v is None:
                    linha.update({f'{nome} — {grupo}': 'Não selecionada' for nome in
                                 ['Média','Desvio-padrão','Moda','Mediana (Mdn)','IQR','Mínimo','Máximo']})
                    continue
                linha.update({f'Média — {grupo}': np.mean(v),
                              f'Desvio-padrão — {grupo}': np.std(v, ddof=1) if len(v) > 1 else np.nan})
                linha.update({f'{nome} — {grupo}': valor for nome, valor in resumo(v).items()})
            linha['Observações'] = 'Descrição dos dois grupos; não foi aplicado um teste de comparação a esta variável.'
            if any(len(v) < 2 for v in [x, y] if v is not None):
                linha['Observações'] += ' Desvio-padrão não definido no grupo com apenas uma resposta.'
            socio.append(linha)
        titulo = (c1 or c2) if c1 is None or c2 is None or c1 == c2 else f'{c1} / {c2}'
        graficos.append((titulo, x, y))
    if not perguntas and not socio and not categorias:
        raise ValueError('Selecione pelo menos uma variável para analisar.')
    return pd.DataFrame(perguntas), pd.DataFrame(socio), pd.DataFrame(categorias), graficos, avisos


def box_plot(titulo, x, y, folhas=FOLHAS):
    """Figura exportável sem depender da janela de gráficos do Spyder."""
    titulo_formatado = textwrap.fill(titulo, 66)
    altura = 4.8 + .17 * max(0, len(titulo_formatado.splitlines()) - 2)
    fig = Figure(figsize=(8, altura), dpi=140, facecolor='white')
    FigureCanvasAgg(fig)
    ax = fig.subplots()
    grupos = [(i+1, v, folhas[i]) for i, v in enumerate([x, y]) if v is not None]
    desenho = ax.boxplot([v for _, v, _ in grupos], positions=[i for i, _, _ in grupos], widths=.48, whis=1.5,
                         patch_artist=True, showfliers=True, showmeans=True,
                         meanprops={'marker': 'D', 'markerfacecolor': '#16824B',
                                    'markeredgecolor': '#0B4428', 'markersize': 6},
                         medianprops={'color': '#152238', 'linewidth': 2},
                         flierprops={'marker': 'o', 'markersize': 4, 'alpha': .6})
    for caixa, cor in zip(desenho['boxes'], [['#72B2D8', '#F3B278'][i-1] for i, _, _ in grupos]):
        caixa.set_facecolor(cor)
    ax.set_xticks([i for i, _, _ in grupos], [textwrap.fill(str(n), 28) for _, _, n in grupos])
    ax.set_title(titulo_formatado, fontsize=11, pad=12)
    ax.set_ylabel('Valor da resposta')
    ax.grid(axis='y', alpha=.2)
    ax.set_axisbelow(True)
    ax.spines[['top', 'right']].set_visible(False)
    fig.text(.5, .02, 'Caixa: Q1–Q3 · Linha: mediana · Losango: média\nBigodes: até 1,5 × IQR · Círculos: valores além dos bigodes',
             ha='center', fontsize=8, color='#444444')
    fig.tight_layout(rect=(0, .05, 1, 1))
    return fig


def validar_estrutura_excel(ficheiro):
    """Verificar o ZIP e a sintaxe XML antes de disponibilizar o resultado.

    É uma verificação de integridade, não substitui abrir no Microsoft Excel.
    """
    with ZipFile(ficheiro) as pacote:
        danificado = pacote.testzip()
        if danificado:
            raise ValueError('Falha de integridade na exportação: ' + danificado)
        obrigatorios = {'[Content_Types].xml', 'xl/workbook.xml', 'xl/styles.xml'}
        if not obrigatorios.issubset(pacote.namelist()):
            raise ValueError('A exportação não contém todos os componentes de um Excel.')
        for nome in pacote.namelist():
            if nome.endswith(('.xml', '.rels')):
                ElementTree.fromstring(pacote.read(nome))


def resultados_artigo(g1, g2, configuracao, decimal=','):
    """Frequências por respostas válidas e texto científico em inglês."""
    freq, textos, conhecimentos = [], [], []
    for c1, c2, tipo in configuracao:
        if tipo == 'Ignorar' or not (c1 or c2):
            continue
        ident = {'Variável G1': c1 or '', 'Variável G2': c2 or '', 'Tipo': tipo}
        grupos = []
        for df, c, nome in [(g1,c1,'CNS'), (g2,c2,'GCN')]:
            if c is None:
                grupos.append(None); continue
            raw = df[c].loc[~df[c].map(vazio)]
            v = list(numeros(df[c],decimal)) if tipo != 'Categórica (moda)' else [' '.join(str(x).strip().split()) for x in raw]
            # Canonicalize the order of explicitly named knowledge dimensions.
            def dimensoes(x):
                t = re.sub(r'[–—‑]', '-', str(x).casefold())
                t = re.sub(r'know[ -]+how[ -]+to[ -]+be', 'know-how-to-be', t)
                t = re.sub(r'know[ -]+why', 'know-why', t)
                t = re.sub(r'know[ -]+how', 'know-how', t)
                return tuple(k for k in ('know-why','know-how','know-how-to-be') if re.search(r'(?<![\w-])'+k+r'(?![\w-])',t))
            ds = [dimensoes(x) for x in v] if tipo == 'Categórica (moda)' else []
            if ds and all(ds):
                v = [' + '.join(d) for d in ds]
                for k in ('know-why','know-how','know-how-to-be'):
                    n = sum(k in d for d in ds)
                    conhecimentos.append({**ident,'Grupo':nome,'Dimensão':k,'n':n,'N válido':len(v),'Percentagem':100*n/len(v)})
            grupos.append((v,len(df),nome))
        cats = sorted(set(x for g in grupos if g is not None for x in g[0]),key=lambda x: (str(type(x)),x))
        if tipo == 'Pergunta' and cats and set(cats).issubset({1,2,3}):
            cats = [1.,2.,3.]
        partes = []
        for g in grupos:
            if g is None: continue
            v,total,nome = g; n=len(v); cont=Counter(v)
            for cat in cats:
                freq.append({**ident,'Grupo':nome,'Categoria':cat,'n':cont[cat],'N válido':n,'N total':total,'Omissos':total-n,'Percentagem':100*cont[cat]/n if n else np.nan})
            if not n:
                partes.append(f'{nome}: no valid responses.'); continue
            if tipo == 'Sociodemográfico numérico':
                sd = f'{np.std(v,ddof=1):.2f}' if n>1 else 'undefined'
                partes.append(f'{nome}: mean = {np.mean(v):.2f}, SD = {sd} (n = {n}).')
            elif tipo == 'Pergunta':
                q = np.quantile(v,[.25,.5,.75]); partes.append(f'{nome}: Mdn = {q[1]:g}, IQR = {q[2]-q[0]:g} (n = {n}); '+', '.join(f'{cat:g}: {cont[cat]} ({100*cont[cat]/n:.1f}%)' for cat in cats)+'.')
            else:
                partes.append(f'{nome} (n = {n}): '+', '.join(f'{cat}: {cont[cat]} ({100*cont[cat]/n:.1f}%)' for cat in cats)+'.')
        pval = np.nan
        if tipo == 'Pergunta' and all(g is not None and len(g[0]) for g in grupos):
            a,b = [np.asarray(g[0]) for g in grupos]; t=mann_whitney(a,b); pval=t['p']
            ps='p < 0.001' if pval<.001 else f'p = {pval:.3f}'
            z,r=t['Z'],t['r']; zs=f'{z:.2f}' if np.isfinite(z) else 'undefined'; rs=f'{r:.3f}' if np.isfinite(r) else 'undefined'
            partes.append(f'Mann–Whitney U (CNS) = {t["U"]:g}, Z = {zs}, {ps}, r = {rs}.')
            if pval<ALFA:
                partes.append('Response distributions differed significantly; '+('CNS' if z>0 else 'GCN')+' had higher ranks (higher numerical codes).')
            else: partes.append('No statistically significant difference was detected; this does not establish equivalence.')
        textos.append({**ident,'p':pval,'Resultados (EN)':' '.join(partes)})
    valid=[t for t in textos if np.isfinite(t['p'])]
    sig=sum(t['p']<ALFA for t in valid)
    geral=pd.DataFrame([{'Síntese (EN)':f'Of {len(valid)} selected paired numerical comparisons, {sig} reached the nominal significance threshold of 0.05. Tests were unadjusted for multiplicity. These exploratory findings describe self-reported perceptions, not objectively measured competence. Differences cannot be attributed solely to professional category because potential confounders were not adjusted for. Non-significant findings do not establish equivalence.'}])
    return pd.DataFrame(freq),pd.DataFrame(conhecimentos),pd.DataFrame(textos),geral


def guardar_resultados(destino, g1, g2, configuracao, decimal=',', folhas=FOLHAS, origem=''):
    """Gravar com XlsxWriter, sem comentários VML nem formatos condicionais."""
    if importlib.util.find_spec('xlsxwriter') is None:
        raise ValueError('Falta a biblioteca XlsxWriter. No Anaconda Prompt execute: '
                         'conda install xlsxwriter. Depois reinicie o Spyder.')
    destino = Path(destino)
    if destino.suffix.lower() != '.xlsx':
        raise ValueError('O ficheiro de resultados deve terminar em .xlsx.')
    if origem and destino.resolve() == Path(origem).resolve():
        raise ValueError('Guarde os resultados num ficheiro diferente do original.')
    perguntas, socio, categorias, graficos, avisos = analisar(g1, g2, configuracao, decimal)
    freq, conhecimentos, textos, geral = resultados_artigo(g1, g2, configuracao, decimal)
    identificacao = identificar_colunas(g1, g2, configuracao, folhas)
    fd, temporario = tempfile.mkstemp(suffix='.xlsx', dir=destino.parent)
    os.close(fd)
    buffers = []
    try:
        opcoes = {'strings_to_formulas': False, 'strings_to_urls': False}
        with pd.ExcelWriter(temporario, engine='xlsxwriter',
                            engine_kwargs={'options': opcoes}) as writer:
            livro = writer.book
            cabecalho = livro.add_format({'bold': True, 'font_color': '#FFFFFF',
                                          'bg_color': '#17365D', 'text_wrap': True,
                                          'valign': 'vcenter'})
            numero = livro.add_format({'num_format': '0.000'})
            media = livro.add_format({'num_format': '0.000', 'bg_color': '#FFF2CC'})
            # Formato científico integrado do Excel: conserva valores-p pequenos.
            valor_p = livro.add_format({'num_format': 11})
            texto = livro.add_format({'text_wrap': True, 'valign': 'top'})
            for nome, tabela in [('Comparacao', perguntas), ('Sociodemograficos', socio),
                                 ('Categoricas', categorias), ('Legenda', legenda(folhas)),
                                 ('Identificacao', identificacao), ('Percentagens', freq),
                                 ('Conhecimento_dimensoes', conhecimentos), ('Resultados_artigo', textos), ('Sintese_artigo', geral)]:
                if tabela.empty:
                    continue
                tabela.to_excel(writer, sheet_name=nome, index=False,
                                 na_rep='Não definido', startrow=1, header=False)
                ws = writer.sheets[nome]
                ws.freeze_panes(1, 2 if nome != 'Legenda' else 0)
                ws.autofilter(0, 0, len(tabela), len(tabela.columns) - 1)
                ws.set_row(0, 38)
                for j, titulo in enumerate(tabela.columns):
                    ws.write_string(0, j, str(titulo), cabecalho)
                    formato = media if str(titulo).startswith('Média —') else valor_p if titulo == 'p' else numero
                    largura = 38 if j < 2 else 18
                    if titulo in ('Observações', 'Resultados (EN)', 'Síntese (EN)'):
                        formato, largura = texto, 95
                        for i, comentario in enumerate(tabela[titulo], start=1):
                            ws.set_row(i, min(200, max(60, 15*(len(str(comentario))//90 + 2))))
                    ws.set_column(j, j, largura, formato)
                if nome == 'Legenda':
                    ws.set_column(0, 0, 30, texto)
                    ws.set_column(1, 1, 115, texto)
                    for i in range(1, len(tabela)+1):
                        ws.set_row(i, 48)
                if nome == 'Identificacao':
                    for j in [1, 3, 5]:
                        ws.set_column(j, j, 55, texto)
            if graficos:
                ws = livro.add_worksheet('Box_plots')
                linha = 0
                for i, (titulo, x, y) in enumerate(graficos, start=1):
                    fig = box_plot(titulo, x, y, folhas)
                    altura = float(fig.get_size_inches()[1])*100
                    buffer = io.BytesIO()
                    fig.savefig(buffer, format='png', dpi=100)
                    fig.clear()
                    buffer.seek(0)
                    buffers.append(buffer)
                    ws.insert_image(linha, 0, f'box_plot_{i:03d}.png',
                                    {'image_data': buffer, 'x_scale': 100/96,
                                     'y_scale': 100/96, 'object_position': 2,
                                     'description': str(titulo)[:250]})
                    linha += int(np.ceil(altura / 20)) + 2
            livro.set_properties({'title': 'Comparação dos dois grupos',
                                  'comments': 'Versão 7. Mann–Whitney bilateral assintótico; '
                                  'p < 0,05, sem Holm. r = |Z| / raiz(n1+n2).'})
        validar_estrutura_excel(temporario)
        os.replace(temporario, destino)
    except PermissionError as erro:
        raise ValueError('Feche o ficheiro de resultados no Excel antes de o substituir, '
                         'ou escolha um novo nome.') from erro
    finally:
        for buffer in buffers:
            buffer.close()
        if os.path.exists(temporario):
            os.unlink(temporario)
    return avisos


def interface():
    """Uma única janela: escolher Excel, classificar colunas e guardar."""
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    root = tk.Tk()
    root.title('Comparação dos dois grupos — versão ' + VERSAO)
    root.geometry('1120x780')
    root.minsize(1000, 720)
    root.attributes('-topmost', True)
    root.after(1500, lambda: root.attributes('-topmost', False))
    painel = ttk.Frame(root, padding=14)
    painel.pack(fill='both', expand=True)
    caminho = tk.StringVar()
    folhas = [tk.StringVar(), tk.StringVar()]
    cabecalhos = [tk.StringVar(value='1'), tk.StringVar(value='1')]
    decimal = tk.StringVar(value=',')
    estado = tk.StringVar(value='Abra o Excel com as duas folhas.')
    dados, seletores = {}, []

    ttk.Label(painel, text='Média · Moda · Mediana (Mdn) · IQR · mínimo · máximo · U · Z · p · r',
              font=('Arial', 16, 'bold')).pack(anchor='w')
    ttk.Label(painel, text='Sociodemográficos: também média e desvio-padrão. Percentagens, texto científico e box plots incluídos. p < 0,05, sem Holm.').pack(anchor='w', pady=6)
    def mostrar_legenda():
        janela = tk.Toplevel(root)
        janela.title('Legenda dos resultados')
        janela.geometry('850x600')
        texto = tk.Text(janela, wrap='word', padx=14, pady=14)
        scroll = ttk.Scrollbar(janela, command=texto.yview)
        texto.configure(yscrollcommand=scroll.set)
        scroll.pack(side='right', fill='y')
        texto.pack(fill='both', expand=True)
        for _, linha in legenda(tuple(v.get() or FOLHAS[i] for i,v in enumerate(folhas))).iterrows():
            texto.insert('end', linha.iloc[0] + '\n' + linha.iloc[1] + '\n\n')
        texto.configure(state='disabled')
    ttk.Button(painel, text='Legenda: significado das letras e dos resultados', command=mostrar_legenda).pack(anchor='w')
    ficheiro = ttk.Frame(painel)
    ficheiro.pack(fill='x', pady=5)
    ttk.Entry(ficheiro, textvariable=caminho, state='readonly').pack(side='left', fill='x', expand=True)
    opcoes = ttk.Frame(painel)
    opcoes.pack(fill='x', pady=6)
    for i in range(2):
        ttk.Label(opcoes, text=f'Grupo {i+1}:').grid(row=i, column=0, sticky='w', pady=4)
        seletor = ttk.Combobox(opcoes, textvariable=folhas[i], state='readonly', width=40)
        seletor.grid(row=i, column=1, padx=8)
        seletores.append(seletor)
        ttk.Label(opcoes, text='Linha do cabeçalho:').grid(row=i, column=2)
        ttk.Spinbox(opcoes, from_=1, to=1000, textvariable=cabecalhos[i], width=5).grid(row=i, column=3, padx=8)
    ttk.Label(opcoes, text='Decimal em texto:').grid(row=0, column=4, padx=6)
    ttk.Combobox(opcoes, textvariable=decimal, values=[',', '.'], state='readonly', width=3).grid(row=0, column=5)
    abas = ttk.Notebook(painel)
    abas.pack(fill='both', expand=True, pady=6)
    escolha, analise = ttk.Frame(abas, padding=8), ttk.Frame(abas, padding=8)
    abas.add(escolha, text='1. Escolher colunas de cada grupo')
    abas.add(analise, text='2. Definir análise')
    ttk.Label(escolha, text='Escolha uma, várias ou todas as colunas, independentemente em cada grupo. '
              'Use Ctrl/Shift para seleção múltipla.', wraplength=1000).pack(anchor='w', pady=4)
    pares_listas = ttk.Frame(escolha)
    pares_listas.pack(fill='both', expand=True)
    pares_listas.columnconfigure(0, weight=1)
    pares_listas.columnconfigure(1, weight=1)
    pares_listas.rowconfigure(0, weight=1)
    listas = []
    for i in range(2):
        bloco = ttk.LabelFrame(pares_listas, text=f'Grupo {i+1}', padding=6)
        bloco.grid(row=0, column=i, sticky='nsew', padx=4)
        bloco.rowconfigure(0, weight=1)
        bloco.columnconfigure(0, weight=1)
        lista = tk.Listbox(bloco, selectmode='extended', exportselection=False, width=35)
        vertical = ttk.Scrollbar(bloco, command=lista.yview)
        horizontal_lista = ttk.Scrollbar(bloco, orient='horizontal', command=lista.xview)
        lista.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal_lista.set)
        lista.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal_lista.grid(row=1, column=0, sticky='ew')
        acoes = ttk.Frame(bloco)
        acoes.grid(row=2, column=0, sticky='w', pady=6)
        ttk.Button(acoes, text='Selecionar todas', command=lambda l=lista: l.selection_set(0, 'end')).pack(side='left')
        ttk.Button(acoes, text='Retirar seleção', command=lambda l=lista: l.selection_clear(0, 'end')).pack(side='left', padx=6)
        listas.append(lista)
    ttk.Button(escolha, text='Preparar análise das colunas selecionadas →', command=lambda: preparar()).pack(fill='x', pady=8)
    ttk.Label(analise, text='Selecione linhas e atribua o tipo de análise. Colunas sem parceira terão apenas descritivas. '
              'Nos cabeçalhos repetidos, confira se a ordem das competências é igual nas duas folhas.',
              wraplength=1000).pack(anchor='w', pady=6)
    ttk.Button(analise, text='← Alterar seleção de colunas', command=lambda: abas.select(escolha)).pack(anchor='w')
    moldura = ttk.Frame(analise)
    moldura.pack(fill='both', expand=True)
    tabela = ttk.Treeview(moldura, columns=('c1', 'c2', 'tipo'), show='headings', selectmode='extended')
    for coluna, nome, largura in [('c1', 'Coluna — grupo 1', 350), ('c2', 'Coluna — grupo 2', 350), ('tipo', 'Análise', 220)]:
        tabela.heading(coluna, text=nome)
        tabela.column(coluna, width=largura)
    barra = ttk.Scrollbar(moldura, orient='vertical', command=tabela.yview)
    horizontal = ttk.Scrollbar(moldura, orient='horizontal', command=tabela.xview)
    tabela.configure(yscrollcommand=barra.set, xscrollcommand=horizontal.set)
    tabela.grid(row=0, column=0, sticky='nsew')
    barra.grid(row=0, column=1, sticky='ns')
    horizontal.grid(row=1, column=0, sticky='ew')
    moldura.rowconfigure(0, weight=1)
    moldura.columnconfigure(0, weight=1)

    def ver_par(event):
        item = tabela.identify_row(event.y)
        if item:
            a, b, tipo = tabela.item(item, 'values')
            messagebox.showinfo('Correspondência completa', f'Grupo 1:\n{a}\n\nGrupo 2:\n{b}\n\nAnálise: {tipo}')
    tabela.bind('<Double-1>', ver_par)
    botoes = ttk.Frame(analise)
    botoes.pack(fill='x', pady=8)

    def atribuir(tipo):
        for item in tabela.selection():
            a, b, _ = tabela.item(item, 'values')
            tabela.item(item, values=(a, b, tipo))
    for tipo in TIPOS:
        ttk.Button(botoes, text=tipo, command=lambda t=tipo: atribuir(t)).pack(side='left', padx=(0, 6))
    ttk.Button(botoes, text='Selecionar todas', command=lambda: tabela.selection_set(tabela.get_children())).pack(side='left', padx=6)
    manual = ttk.LabelFrame(analise, text='Associar duas colunas da seleção — só se medirem a mesma variável', padding=8)
    manual.pack(fill='x', pady=6)
    manuais = [ttk.Combobox(manual, state='readonly', width=37) for _ in range(2)]
    for combo in manuais:
        combo.pack(side='left', fill='x', expand=True, padx=4)

    def config_tabela():
        return [(a or None, b or None, tipo) for a,b,tipo in
                [tabela.item(i,'values') for i in tabela.get_children()]]

    def mostrar_config(config):
        tabela.delete(*tabela.get_children())
        for a,b,tipo in config:
            tabela.insert('', 'end', values=(a or '', b or '', tipo))

    def acrescentar():
        a, b = [m.get() for m in manuais]
        if not a or not b:
            messagebox.showinfo('Escolher colunas', 'Escolha uma coluna em cada lista.')
            return
        try:
            mostrar_config(associar_selecao(config_tabela(), a, b))
            estado.set('Correspondência atualizada. As antigas parceiras continuam disponíveis para análise individual.')
        except ValueError as erro:
            messagebox.showerror('Não foi possível associar', str(erro))

    def separar():
        for item in list(tabela.selection()):
            a,b,tipo = tabela.item(item,'values')
            if a and b:
                tabela.item(item,values=(a,'',tipo))
                tabela.insert('', 'end',values=('',b,tipo))
        estado.set('Par separado: cada variável terá apenas análise descritiva.')

    ttk.Button(manual, text='Associar / substituir par', command=acrescentar).pack(side='left', padx=4)
    ttk.Button(botoes, text='Separar par', command=separar).pack(side='left', padx=6)

    def selecao_atual():
        return tuple(tuple(l.get(i) for i in l.curselection()) for l in listas)

    def preparar():
        try:
            if dados.get('configuracao') != configuracao_atual():
                raise ValueError('Carregue as folhas com a configuração atual.')
            selecao = selecao_atual()
            if dados.get('selecao') != selecao:
                config = preparar_selecao(*dados['grupos'], *selecao)
                mostrar_config(config)
                dados['selecao'] = selecao
                for combo, nomes in zip(manuais, selecao):
                    combo.set('')
                    combo['values'] = list(nomes)
            abas.select(analise)
            estado.set('Atribua Pergunta, Sociodemográfico numérico ou Categórica às linhas que pretende analisar. '
                       'Use Ignorar para excluir; depois clique em Calcular.')
        except Exception as erro:
            messagebox.showerror('Não foi possível preparar', str(erro))

    def configuracao_atual():
        return (caminho.get(), *(v.get() for v in folhas), *(v.get() for v in cabecalhos))

    def carregar():
        try:
            dados.clear()
            tabela.delete(*tabela.get_children())
            if folhas[0].get() == folhas[1].get():
                raise ValueError('Selecione duas folhas diferentes.')
            grupos = [ler_folha(caminho.get(), folhas[i].get(), int(cabecalhos[i].get())) for i in range(2)]
            dados.update(grupos=grupos, configuracao=configuracao_atual())
            for lista, combo, grupo in zip(listas, manuais, grupos):
                lista.delete(0, 'end')
                for c in grupo.columns:
                    lista.insert('end',c)
                lista.selection_set(0,'end')
                combo.set('')
                combo['values'] = []
            abas.select(escolha)
            estado.set('Escolha as colunas em cada grupo e clique em Preparar análise. Pode selecionar tudo ou deixar um grupo sem seleção.')
        except Exception as erro:
            messagebox.showerror('Não foi possível carregar', str(erro))

    def abrir():
        nome = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx *.xlsm')])
        if not nome:
            return
        try:
            dados.clear()
            tabela.delete(*tabela.get_children())
            with pd.ExcelFile(nome, engine='openpyxl') as excel:
                nomes = excel.sheet_names
            if len(nomes) < 2:
                raise ValueError('São necessárias duas folhas no mesmo ficheiro.')
            caminho.set(nome)
            for i, seletor in enumerate(seletores):
                seletor['values'] = nomes
                folhas[i].set(next((n for n in nomes if n.strip().casefold() == FOLHAS[i].casefold()), nomes[i]))
            carregar()
        except Exception as erro:
            messagebox.showerror('Não foi possível abrir', str(erro))
    ttk.Button(ficheiro, text='Abrir Excel…', command=abrir).pack(side='left', padx=8)
    ttk.Button(opcoes, text='Carregar folhas', command=carregar).grid(row=1, column=4, columnspan=2)

    def guardar():
        try:
            if dados.get('configuracao') != configuracao_atual():
                raise ValueError('Carregue as folhas com a configuração atual.')
            if dados.get('selecao') != selecao_atual():
                raise ValueError('Clique em Preparar análise para aplicar a seleção atual das colunas.')
            config = config_tabela()
            # Validar antes de abrir o diálogo de destino.
            _, _, _, _, avisos = analisar(*dados['grupos'], config, decimal.get())
            if avisos:
                messagebox.showwarning('Aproximação normal em amostras pequenas',
                    'Há perguntas com menos de 10 respostas num dos grupos; o p assintótico pode ser pouco preciso. '
                    'Consulte a coluna Observações no Excel.')
            destino = filedialog.asksaveasfilename(defaultextension='.xlsx',
                initialfile=Path(caminho.get()).stem + '_resultados_v6.xlsx', filetypes=[('Excel', '*.xlsx')])
            if not destino:
                return
            root.config(cursor='watch')
            root.update_idletasks()
            guardar_resultados(destino, *dados['grupos'], config, decimal.get(),
                               tuple(v.get() for v in folhas), origem=caminho.get())
            estado.set('Resultados e box plots guardados: ' + destino)
            messagebox.showinfo('Concluído', 'Resultados e box plots guardados no Excel:\n' + destino)
        except Exception as erro:
            messagebox.showerror('Não foi possível calcular', str(erro))
        finally:
            root.config(cursor='')
    ttk.Button(painel, text='Gerar relatório e tabelas científicas — ADORA…', command=lambda: dialogo_adora(root)).pack(fill='x', pady=8)
    ttk.Button(painel, text='Calcular e guardar Excel com box plots…', command=guardar).pack(fill='x', pady=8)
    ttk.Label(painel, textvariable=estado, wraplength=1000).pack(anchor='w', pady=4)
    root.mainloop()



ROTULOS_ADORA = ['Female', 'Male', 'Age, mean (SD)', 'Professional experience, years, mean (SD)', 'Specialist experience, years, mean (SD)', 'Master’s degree', 'Bachelor’s degree', 'Specific disaster training', 'No training or mission', 'Mission participation', 'Adult ICU / adult medical specialties', 'Operating room', 'Adult emergency department', 'Obstetric / puerperium service', 'Psychiatry', 'Primary care', 'Inpatient wards (adult / pediatric in CNS; adult in GCN)', 'Pediatric inpatient / emergency', 'Pediatric/neonatal ICU (CNS code also includes general emergency)', 'Undefined practice code 9 (CNS)', 'Rehabilitation', 'Perioperative', 'Mental health and psychiatry', 'Child health and pediatrics', 'Maternal and obstetric', 'Chronic illness', 'Palliative care', 'Family health', 'Community and public health', 'Critical care specialty (not separately coded)', 'Prehospital emergency care', 'Infection prevention and control', 'Digestive endoscopy', 'Clinical supervision', 'Tissue viability and wound care', 'Dialysis', 'General care nurses']
CRITERIOS_ADORA = [('Criterion 1.1', 'Recognize information-gathering procedures'), ('Criterion 1.2', 'Recognize information sources'), ('Criterion 1.3', 'Identify critical information'), ('Criterion 1.4', 'Communicate effectively and assertively'), ('Criterion 2.1', 'Recognize guidelines for resources and procedures'), ('Criterion 2.2', 'Identify resource needs'), ('Criterion 2.3', 'Recognize applicable documents and procedures'), ('Criterion 2.4', 'Communicate effectively and assertively'), ('Criterion 3.1', 'Recognize procedures for gathering risk and hazard information'), ('Criterion 3.2', 'Recognize risks and hazards associated with nursing interventions'), ('Criterion 4.1', 'Recognize information analysis procedures'), ('Criterion 4.2', 'Assess information quality'), ('Criterion 4.3', 'Select, format and correlate relevant information'), ('Criterion 4.4', 'Synthesize and interpret relevant information'), ('Criterion 5.1', 'Recognize procedures for implementing strategic objectives'), ('Criterion 5.2', 'Assess priority health interventions'), ('Criterion 5.3', 'Redefine nursing intervention objectives'), ('Criterion 6.1', 'Recognize action plan development procedures'), ('Criterion 6.2', 'Determine nursing interventions'), ('Criterion 6.3', 'Organize intervention resources'), ('Criterion 6.4', 'Delegate interventions'), ('Criterion 6.5', 'Demonstrate leadership'), ('Criterion 7.1', 'Recognize procedures for implementing strategic objectives'), ('Criterion 7.2', 'Assess priority health interventions'), ('Criterion 7.3', 'Redefine nursing intervention objectives'), ('Criterion 7.4', 'Recognize action plan communication procedures'), ('Criterion 7.5', 'Establish effective communication'), ('Criterion 8.1', 'Recognize procedures leading to nursing interventions'), ('Criterion 8.2', 'Maintain continuous information flow'), ('Criterion 9.1', 'Recognize outcome assessment procedures'), ('Criterion 9.2', 'Compare achieved and expected intervention outcomes')]

def gerar_tabelas_adora(origem, destino):
    """Formato ADORA original: cabeçalhos 1–3, participantes 4–183.
    Rejeita alterações de estrutura e códigos inválidos; não inclui as legendas.
    """
    from openpyxl import load_workbook, Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from docx import Document
    from docx.shared import Pt, Cm
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from scipy.stats import norm
    import scipy, sys
    w = load_workbook(origem, data_only=True)
    sheets = [next(s for s in w if s.title.casefold() == nome.casefold()) for nome in FOLHAS]
    grupos=[]
    for s, inicio in zip(sheets,(9,8)):
        for j,(crit,_) in enumerate(CRITERIOS_ADORA):
            coluna = inicio + 3*j
            esperado = crit.split()[-1]
            cab = str(s.cell(2,coluna).value or '').strip()
            match = re.match(r'^(?:Criterion\s+|Critério\s+)?(\d+)\s*\.\s*(\d+)(?=\s|[.:;–—-]|$)', cab, re.IGNORECASE)
            if not match or '.'.join(match.groups()) != esperado:
                raise ValueError(f'Cabeçalho inesperado: {s.title}, {crit}, célula {s.cell(2,coluna).coordinate}. Encontrado: {cab!r}. Selecione o Excel original, não um ficheiro de resultados.')
            for k, termo in ((1,'import'),(2,'dific')):
                h = str(s.cell(3,coluna+k).value or '').casefold()
                if termo not in h and not (k == 2 and 'difficult' in h):
                    raise ValueError(f'Coluna inesperada: {s.title}, {s.cell(3,coluna+k).coordinate}: {h!r}')
        a=np.array([[s.cell(r,c).value for c in range(1,inicio+93)] for r in range(4,184)],dtype=float)
        if not np.isfinite(a).all(): raise ValueError('Existem valores omissos ou inválidos nas linhas 4–183.')
        for j in range(31):
            for k,lim in enumerate((6,3,3)):
                if not np.isin(a[:,inicio-1+3*j+k],range(1,lim+1)).all(): raise ValueError(f'Código inválido: {s.title}, critério {j+1}.')
        grupos.append(a)
    a,b=grupos
    def freq(x,k):
        n=int(np.sum(x==k)); return f'{n} ({100*n/len(x):.1f}%)'
    def ms(x): return f'{np.mean(x):.2f} ({np.std(x,ddof=1):.2f})'
    def pair(c,d,k,l=None): return freq(a[:,c],k),freq(b[:,d],k if l is None else l)
    vals=[pair(1,1,2),pair(1,1,1),(ms(a[:,0]),ms(b[:,0])),(ms(a[:,3]),ms(b[:,3])),(ms(a[:,6]),'—'),pair(2,2,1,2),pair(2,2,2,1)]
    vals += [pair(7,6,k) for k in (1,2,3)]
    vals += [pair(4,4,k) for k in range(1,8)]
    vals += [('—',freq(b[:,4],8)),pair(4,4,8,9),(freq(a[:,4],9),'—')]
    vals += [(freq(a[:,5],k),'—') for k in range(1,10)] + [('Not available','—')]+[('—',freq(b[:,5],k)) for k in range(1,8)]
    doc=Document(); sec=doc.sections[0]; sec.top_margin=Cm(1.5);sec.bottom_margin=Cm(1.5)
    doc.styles['Normal'].font.size=Pt(9)
    book=Workbook(); ws=book.active;ws.title='Table 1'; detail=book.create_sheet('Table 2'); raw=book.create_sheet('Statistics'); agg=book.create_sheet('Summary')
    header=['Characteristic','CNS (n = 180)','GCN (n = 180)']
    def table(rows):
        t=doc.add_table(rows=0,cols=3);t.style='Table Grid'
        for i,row in enumerate(rows):
            rr=t.add_row(); trpr=rr._tr.get_or_add_trPr();trpr.append(OxmlElement('w:cantSplit'))
            for c,v in zip(rr.cells,row):
                c.text=str(v)
                if i==0:
                    c.paragraphs[0].runs[0].bold=True
        return t
    doc.add_heading('Table 1. Sociodemographic and professional characteristics',0)
    rows=[header]+[[l,*v] for l,v in zip(ROTULOS_ADORA,vals)];table(rows)
    for row in rows: ws.append(row)
    doc.add_paragraph('Values are n (%) unless indicated. — = not applicable. CNS practice code 9 is undefined; critical care specialty is not separately coded.')
    detail.append(['Criterion','Description','Measure / category','CNS','GCN'])
    raw.append(['Criterion','Dimension','CNS n','GCN n','CNS Mdn','CNS IQR','GCN Mdn','GCN IQR','U (CNS)','Z','p (two-sided)','r','p < 0.05'])
    knowledge=['Know-why + know-how + know-how-to-be','Know-why + know-how','Know-why + know-how-to-be','Know-why','Know-how + know-how-to-be','Know-how']
    for j,(crit,name) in enumerate(CRITERIOS_ADORA):
        if j%2==0: doc.add_page_break()
        doc.add_heading(crit+' — '+name,2)
        rows=[['Measure / category',*header[1:]]]
        for k,dim,cats in [(1,'Importance',['Extremely important','Important','Slightly important']),(2,'Difficulty',['Extreme difficulty','Moderate difficulty','Low difficulty'])]:
            x=a[:,8+3*j+k];y=b[:,7+3*j+k]
            for code,label in enumerate(cats,1): rows.append([dim+' — '+label,freq(x,code),freq(y,code)])
            m1,m2=np.median(x),np.median(y);q1,q2=np.ptp(np.percentile(x,[25,75])),np.ptp(np.percentile(y,[25,75]))
            rows.append([dim+' — Mdn (IQR)',f'{m1:g} ({q1:g})',f'{m2:g} ({q2:g})'])
            res=mannwhitneyu(x,y,alternative='two-sided',method='asymptotic',use_continuity=True);u=float(res.statistic);p=float(res.pvalue)
            delta=u-len(x)*len(y)/2;z=float(np.sign(delta)*norm.isf(p/2));r=abs(z)/np.sqrt(len(x)+len(y))
            rows.append([dim+' — Mann–Whitney',f'U = {u:,.1f}; Z = {z:.2f}',f'p = {p:.3f}; r = {r:.3f}' if p>=.001 else f'p < 0.001; r = {r:.3f}'])
            raw.append([crit,dim,len(x),len(y),float(m1),float(q1),float(m2),float(q2),u,z,p,r,p<.05])
        for k,label in enumerate(knowledge,1): rows.append([label,freq(a[:,8+3*j],k),freq(b[:,7+3*j],k)])
        table(rows)
        for row in rows[1:]: detail.append([crit,name,*row])
    agg.append(['Measure','CNS (%)','GCN (%)'])
    for label,offset,codes in [('Highest importance',1,[1]),('Highest difficulty',2,[1]),('Know-why',0,[1,2,3,4]),('Know-how',0,[1,2,5,6]),('Know-how-to-be',0,[1,3,5]),('All three',0,[1])]:
        agg.append([label,*[float(100*np.isin(g[:,start+offset:start+93:3],codes).mean()) for g,start in [(a,8),(b,7)]]])
    agg.append(['Python',sys.version.split()[0]]);agg.append(['SciPy',scipy.__version__]);agg.append(['Note','Unadjusted p-values; knowledge percentages descriptive.'])
    doc.add_paragraph('Notes: U for CNS; signed Z; r = |Z| / sqrt(N). Two-sided asymptotic tests with tie and continuity corrections; unadjusted p-values. Criterion labels are abbreviated. Verify repeated source wording in criteria 7.1–7.3.')
    for s in book:
        s.freeze_panes='B2';s.auto_filter.ref=s.dimensions
        for cell in s[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='24476A')
        for col in s.columns:
            letter=col[0].column_letter;s.column_dimensions[letter].width=min(65,max(15,max(len(str(c.value or '')) for c in col)+2))
    dest=Path(destino)
    doc.save(dest.with_suffix('.docx'))
    # Publication tables: reuse the exact same calculated statistics.
    doc=Document()
    sec=doc.sections[0];sec.top_margin=Cm(1.7);sec.bottom_margin=Cm(1.7)
    sec.left_margin=Cm(1.6);sec.right_margin=Cm(1.6)
    doc.styles['Normal'].font.size=Pt(9)
    def pubtable(rows):
        t=doc.add_table(rows=0,cols=len(rows[0]));t.style='Table Grid'
        for i,row in enumerate(rows):
            rr=t.add_row();pr=rr._tr.get_or_add_trPr();pr.append(OxmlElement('w:cantSplit'))
            if i==0: pr.append(OxmlElement('w:tblHeader'))
            for cell,v in zip(rr.cells,row):
                cell.text=str(v)
                if i==0:
                    for run in cell.paragraphs[0].runs:run.bold=True
        return t
    def export_sheet(name,rows):
        sh=book.create_sheet(name)
        for row in rows:sh.append(row)
        sh.freeze_panes='B2';sh.auto_filter.ref=sh.dimensions
        for cell in sh[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='24476A')
        for col in sh.columns:sh.column_dimensions[col[0].column_letter].width=min(65,max(13,max(len(str(c.value or '')) for c in col)+2))
    def mi(x):return f'{np.median(x):g} ({np.ptp(np.percentile(x,[25,75])):g})'
    groups=[('Sociodemographic characteristics',0,3),('Professional characteristics',3,5),('Academic qualifications',5,7),('Previous disaster-related exposure',7,10),('Clinical practice settings',10,20),('Clinical specialization — CNS',20,30),('Additional differentiated competencies — GCN',30,37)]
    t1=[header]
    for label,lo,hi in groups:
        t1.append([label,'',''])
        for i in range(lo,hi):
            t1.append([ROTULOS_ADORA[i],*vals[i]])
            if i==2:t1.append(['Age, Mdn (IQR)',mi(a[:,0]),mi(b[:,0])])
    doc.add_heading('Table 1. Sociodemographic and professional characteristics',1);pubtable(t1)
    doc.add_paragraph('Values are n (%) unless indicated. — = not applicable or no equivalent source category. CNS practice code 9 is undefined; critical care specialty is not separately coded.')
    export_sheet('Publication Table 1',t1)
    doc.add_page_break();doc.add_heading('Table 2. Perceived importance and difficulty',1)
    t2=[['Criterion','Dimension','CNS Mdn (IQR)','GCN Mdn (IQR)','U (CNS)','Z','p','r']]
    stats=list(raw.values)[1:]
    for crit,dim,n1,n2,m1,q1,m2,q2,u,z,pv,r,sig in stats:
        t2.append([crit.replace('Criterion ',''),dim,f'{m1:g} ({q1:g})',f'{m2:g} ({q2:g})',f'{u:g}',f'{z:.2f}',f'{pv:.3f}' if pv>=.001 else '< 0.001',f'{r:.3f}'])
    pubtable(t2);export_sheet('Publication Table 2',t2)
    doc.add_paragraph('Two-sided Mann–Whitney U; U refers to CNS. Signed Z with tie and continuity corrections; r = |Z| / sqrt(N). Unadjusted p-values; 1 = highest level, 3 = lowest level.')
    doc.add_page_break();doc.add_heading('Table 3. Procedural knowledge requirements',1)
    t3=[['Knowledge dimension','CNS n (%)','GCN n (%)']]
    for label,codes in [('Know-why',[1,2,3,4]),('Know-how',[1,2,5,6]),('Know-how-to-be',[1,3,5]),('All three',[1])]:
        cells=[]
        for g,start in [(a,8),(b,7)]:
            arr=g[:,start:start+93:3];n=int(np.isin(arr,codes).sum());cells.append(f'{n} ({100*n/arr.size:.1f}%)')
        t3.append([label,*cells])
    pubtable(t3);export_sheet('Publication Table 3',t3)
    doc.add_paragraph('Denominator: 5,580 competency-level responses per group. Categories overlap; percentages are descriptive and do not represent unique participants.')
    details=list(detail.values)[1:]
    for title,shname,select in [('Supplementary Table S1. Importance and difficulty frequencies','Supplement S1',lambda v: v.startswith(('Importance —','Difficulty —')) and 'Mdn' not in v and 'Mann' not in v),('Supplementary Table S2. Procedural knowledge combinations','Supplement S2',lambda v:v in knowledge)]:
        doc.add_page_break();doc.add_heading(title,1)
        rr=[['Criterion','Category','CNS n (%)','GCN n (%)']]+[[c.replace('Criterion ',''),v,x,y] for c,name,v,x,y in details if select(v)]
        pubtable(rr);export_sheet(shname,rr)
    doc.add_paragraph('Criterion descriptions are abbreviated in the detailed report. Confirm repeated source wording for criteria 7.1–7.3.')
    doc.add_page_break();doc.add_heading('Results — summary for manuscript',1)
    summary=dict((row[0],row[1:]) for row in list(agg.values)[1:] if row[0] in ('Highest importance','Highest difficulty'))
    for dim,key in [('Importance','Highest importance'),('Difficulty','Highest difficulty')]:
        subset=[v for v in stats if v[1]==dim];count=sum(v[-1] for v in subset);largest=max(subset,key=lambda v:v[-2]);x,y=summary[key]
        doc.add_paragraph(f'Across the 31 criteria, the highest {dim.lower()} category accounted for {x:.1f}% of CNS responses and {y:.1f}% of GCN responses. Unadjusted between-group differences were significant in {count} of 31 criteria ({100*count/31:.1f}%). The largest effect was observed for {largest[0]} (U = {largest[8]:g}, Z = {largest[9]:.2f}, p {"< 0.001" if largest[10]<.001 else "= "+format(largest[10],".3f")}, r = {largest[11]:.3f}).')
    doc.add_paragraph('Procedural knowledge selections (CNS versus GCN): '+ '; '.join(f'{v[0]}: {v[1]} versus {v[2]}' for v in t3[1:])+'. These are competency-level descriptive frequencies.')
    doc.add_paragraph(f'Python {sys.version.split()[0]}; SciPy {scipy.__version__}. No multiplicity or confounder adjustment.')
    publication=dest.with_name(dest.stem+'_Publicacao.docx');doc.save(publication)
    book.save(dest.with_suffix('.xlsx'))
    return dest.with_suffix('.docx'),publication,dest.with_suffix('.xlsx')


def dialogo_adora(root):
    from tkinter import filedialog,messagebox
    origem=filedialog.askopenfilename(parent=root,title='Selecionar Excel original ADORA',filetypes=[('Excel','*.xlsx')])
    if not origem:return
    destino=filedialog.asksaveasfilename(parent=root,defaultextension='.docx',initialfile='Relatorio_ADORA.docx',filetypes=[('Word','*.docx')])
    if not destino:return
    try:
        paths=gerar_tabelas_adora(origem,destino);messagebox.showinfo('Concluído','Ficheiros criados:\n'+'\n'.join(map(str,paths)),parent=root)
    except Exception as e:messagebox.showerror('Erro ADORA',str(e),parent=root)

if __name__ == '__main__':
    interface()
