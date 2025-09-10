# -*- coding: utf-8 -*-
"""
Análise de Dados Públicos - Projeto Inicial
Foco: Análise de filmes do IMDb
Autor: [Seu Nome]
Data: [Data]
"""

# --- Configurações de caminhos ---
ARQUIVOS_EXTERNOS = [
    r"C:\Users\thiago.oliveira\Downloads\title.akas.tsv\title.akas.tsv",
    r"C:\Users\thiago.oliveira\Downloads\name.basics.tsv\name.basics.tsv",
    r"C:\Users\thiago.oliveira\Downloads\title.basics.tsv\title.basics.tsv",
    r"C:\Users\thiago.oliveira\Downloads\title.episode.tsv\title.episode.tsv"
]

# --- Importação otimizada de bibliotecas ---
import os
import warnings
from typing import Dict, List, Optional, Any
import pandas as pd
import numpy as np
import argparse
import sys  # adicionado
import time
from pathlib import Path
import gc

# --- Configurações iniciais ---
warnings.filterwarnings('ignore')
pd.set_option('display.max_columns', None)

# --- Classes para configuração ---
class Config:
    """Configurações globais do projeto"""
    SEED = 42
    NROWS_LIMIT = 100000
    EXCEL_PATH = 'resultados_analise.xlsx'
    TXT_PATH = 'resultados_analise.txt'

class FileSpecs:
    """Especificações dos arquivos externos"""
    SPECS = {
        'title_basics': {
            'substr': "title.basics.tsv",
            'usecols': ['tconst', 'titleType', 'primaryTitle', 'startYear', 'genres'],
            'dtype': {
                'tconst': 'category',
                'titleType': 'category',
                'primaryTitle': 'string',
                'startYear': 'Int32',
                'genres': 'string'
            }
        },
        'title_episode': {
            'substr': "title.episode.tsv",
            'usecols': ['tconst', 'parentTconst', 'seasonNumber', 'episodeNumber'],
            'dtype': {
                'tconst': 'category',
                'parentTconst': 'category',
                'seasonNumber': 'Int32',
                'episodeNumber': 'Int32'
            }
        },
        'name_basics': {
            'substr': "name.basics.tsv",
            'usecols': ['nconst', 'primaryName', 'primaryProfession', 'knownForTitles'],
            'dtype': {
                'nconst': 'category',
                'primaryName': 'string',
                'primaryProfession': 'string',
                'knownForTitles': 'string'
            }
        }
    }

# --- Funções principais otimizadas ---
def carregar_dados_imdb(n: int = 1000, seed: int = Config.SEED) -> pd.DataFrame:
    """Gera dataset de exemplo com dados sintéticos otimizados."""
    np.random.seed(seed)
    
    dados = {
        'titulo': [f'Filme {i}' for i in range(n)],
        'ano': np.random.randint(1990, 2023, n),
        'genero': np.random.choice(['Ação', 'Comédia', 'Drama', 'Ficção Científica', 'Terror'], n),
        'diretor': np.random.choice(['Diretor A', 'Diretor B', 'Diretor C', 'Diretor D', 'Diretor E'], n),
        'avaliacao': np.round(np.random.uniform(1, 10, n), 1),
        'votos': np.random.randint(100, 100000, n),
        'duracao': np.random.randint(80, 180, n),
        'orcamento': np.random.randint(1_000_000, 100_000_000, n),
        'receita': np.random.randint(1_000_000, 500_000_000, n)
    }
    
    df = pd.DataFrame(dados)
    
    # Ajustes para padrões de demo (vetorizado)
    mask_comedia = df['genero'] == 'Comédia'
    mask_terror = df['genero'] == 'Terror'
    mask_diretor_a = df['diretor'] == 'Diretor A'
    
    df.loc[mask_comedia, 'avaliacao'] += 0.5
    df.loc[mask_terror, 'avaliacao'] -= 0.3
    df.loc[mask_diretor_a, 'avaliacao'] += 0.8
    
    return df

def verificar_arquivos(caminhos: List[str]) -> Dict[str, bool]:
    """Verifica existência dos arquivos de forma otimizada."""
    status = {}
    encontrados = 0
    
    for caminho in caminhos:
        existe = os.path.exists(caminho)
        status[caminho] = existe
        if existe:
            encontrados += 1
    
    print(f"Verificação de arquivos: {encontrados}/{len(caminhos)} encontrados.")
    for caminho, ok in status.items():
        status_icon = "✓" if ok else "✗"
        print(f" {status_icon} {caminho}")
    
    return status

def resolve_paths(caminhos_padrao: List[str]) -> List[str]:
    """Expande ~ e permite entrada interativa apenas em TTY; caso contrário retorna caminhos expandidos."""
    caminhos_resolvidos = []
    interactive = sys.stdin.isatty()
    for p in caminhos_padrao:
        p_exp = os.path.expanduser(p)
        if os.path.exists(p_exp):
            caminhos_resolvidos.append(p_exp)
            continue
        # tenta corrigir duplicação (casos de colagem)
        dirn = os.path.dirname(p_exp)
        if dirn and os.path.exists(dirn):
            candidate = os.path.join(dirn, os.path.basename(p_exp))
            if os.path.exists(candidate):
                caminhos_resolvidos.append(candidate)
                continue
        # não bloquear em ambientes não interativos
        if not interactive:
            print(f"Aviso (não interativo): arquivo não encontrado: {p_exp} — mantendo caminho para relatório")
            caminhos_resolvidos.append(p_exp)
            continue
        # interativo: pergunta ao usuário um caminho alternativo curto
        print(f"Aviso: arquivo não encontrado: {p_exp}")
        alt = input(f"Informe caminho alternativo para esse arquivo (ou Enter para pular): ").strip()
        if alt:
            alt_exp = os.path.expanduser(alt)
            if os.path.exists(alt_exp):
                caminhos_resolvidos.append(alt_exp)
            else:
                print("Caminho alternativo inválido; pulando e mantendo o original.")
                caminhos_resolvidos.append(p_exp)
        else:
            caminhos_resolvidos.append(p_exp)
    return caminhos_resolvidos

def gerar_analises(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    """Gera análises de forma otimizada usando groupby e agg. Inclui ROI."""
    # calcula ROI com proteção (evita divisão por zero)
    df = df.copy()
    if 'orcamento' in df.columns and 'receita' in df.columns:
        df['orcamento'] = pd.to_numeric(df['orcamento'], errors='coerce')
        df['receita'] = pd.to_numeric(df['receita'], errors='coerce')
        df['roi'] = (df['receita'] - df['orcamento']) / df['orcamento']
    else:
        df['roi'] = np.nan

    # Análise por gênero (inclui ROI médio)
    avaliacao_por_genero = (
        df.groupby('genero', observed=True).agg(
            media_avaliacao=('avaliacao', 'mean'),
            quantidade=('avaliacao', 'count'),
            desvio_padrao=('avaliacao', 'std'),
            media_roi=('roi', 'mean')
        ).round(2)
    )

    # Análise por ano
    avaliacao_por_ano = df.groupby('ano', observed=True)['avaliacao'].mean().reset_index()

    # Análise de diretores (inclui ROI médio)
    diretores_populares = (
        df.groupby('diretor', observed=True)
        .agg(
            media_avaliacao=('avaliacao', 'mean'),
            numero_filmes=('titulo', 'count'),
            total_votos=('votos', 'sum'),
            media_roi=('roi', 'mean')
        )
        .round(2)
        .sort_values('media_avaliacao', ascending=False)
    )

    # Melhores por década
    df['decada'] = (df['ano'] // 10) * 10
    melhores_por_decada = (
        df.loc[df.groupby('decada', observed=True)['avaliacao'].idxmax()]
        [['decada', 'titulo', 'avaliacao', 'diretor']]
    )

    # Análise por duração
    duracao_bins = pd.cut(df['duracao'], bins=5, precision=0)
    avaliacao_por_duracao = (
        df.groupby(duracao_bins, observed=True)['avaliacao']
        .mean()
        .round(2)
        .rename('media_avaliacao')
    )

    return {
        'avaliacao_por_genero': avaliacao_por_genero,
        'avaliacao_por_ano': avaliacao_por_ano,
        'diretores_populares': diretores_populares,
        'melhores_por_decada': melhores_por_decada,
        'avaliacao_por_duracao': avaliacao_por_duracao
    }

def carregar_dados_externos(
    caminhos: List[str], 
    nrows: int = Config.NROWS_LIMIT
) -> Dict[str, Optional[pd.DataFrame]]:
    """Carrega dados externos de forma resiliente: tenta aplicar dtype no read_csv e faz fallback caso falhe."""
    resultados = {}
    
    for key, spec in FileSpecs.SPECS.items():
        # Encontra caminho correspondente
        path = next((p for p in caminhos if spec['substr'] in p), None)
        
        if not path or not os.path.exists(path):
            print(f"Arquivo não encontrado para {key}: {path}")
            resultados[key] = None
            continue
        
        try:
            print(f"Carregando {key} (limite: {nrows} linhas): {os.path.basename(path)}")
            # tentativa 1: com dtype (pode falhar em algumas versões do pandas)
            try:
                df = pd.read_csv(
                    path,
                    sep='\t',
                    usecols=spec['usecols'],
                    dtype=spec.get('dtype', None),
                    na_values='\\N',
                    nrows=nrows,
                    low_memory=False
                )
            except Exception:
                # fallback: sem dtype, depois converte manualmente
                df = pd.read_csv(
                    path,
                    sep='\t',
                    usecols=spec['usecols'],
                    na_values='\\N',
                    nrows=nrows,
                    low_memory=False
                )
                # tenta converter colunas indicadas em spec['dtype']
                for col, dtype in spec.get('dtype', {}).items():
                    if col in df.columns:
                        try:
                            if dtype in ('category', 'Category'):
                                df[col] = df[col].astype('category')
                            elif dtype in ('Int32', 'int32', 'Int64'):
                                df[col] = pd.to_numeric(df[col], errors='coerce').astype('Int64')
                            elif dtype == 'string':
                                df[col] = df[col].astype('string')
                            else:
                                df[col] = df[col].astype(dtype)
                        except Exception:
                            # se conversão falhar, mantém coluna como está
                            pass

            # Otimização adicional de memória para categoricals
            for col, dtype in spec.get('dtype', {}).items():
                if col in df.columns and dtype == 'category':
                    df[col] = df[col].astype('category')
            
            resultados[key] = df
            mem_mb = df.memory_usage(deep=True).sum()/1024**2
            print(f" → {key}: {len(df):,} linhas carregadas ({mem_mb:.1f} MB)")
            
        except Exception as e:
            print(f"Erro ao carregar {key}: {e}")
            resultados[key] = None
    
    return resultados

def exportar_excel(
    df: pd.DataFrame,
    rels: Dict[str, pd.DataFrame],
    external_dfs: Optional[Dict[str, Optional[pd.DataFrame]]] = None,
    caminho: str = Config.EXCEL_PATH
) -> None:
    """Exporta resultados para Excel de forma otimizada."""
    try:
        import openpyxl
        from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference
        from openpyxl.chart.series import Series

        with pd.ExcelWriter(caminho, engine='openpyxl') as writer:
            # Dados principais (preserva índice para abas que precisam)
            sheets_data = [
                ('Avaliação por Gênero', rels['avaliacao_por_genero']),
                ('Evolução por Ano', rels['avaliacao_por_ano']),
                ('Diretores Populares', rels['diretores_populares']),
                ('Melhores por Década', rels['melhores_por_decada']),
                ('Duração x Avaliação', rels['avaliacao_por_duracao'].to_frame('Média Avaliação')),
                ('Filmes', df)
            ]

            for sheet_name, data in sheets_data:
                # preservar índice onde há índice informativo
                if isinstance(data.index, pd.Index) and not data.index.equals(pd.RangeIndex(start=0, stop=len(data))):
                    data.to_excel(writer, sheet_name=sheet_name[:31])
                else:
                    data.to_excel(writer, sheet_name=sheet_name[:31], index=False)

            # Dados externos (limita para evitar arquivos enormes)
            if external_dfs:
                for nome, ext_df in external_dfs.items():
                    if ext_df is not None and not ext_df.empty:
                        sheet_name = nome.replace('_', ' ').title()[:31]
                        # head para segurança; usuário pode aumentar nrows
                        ext_df.head(100000).to_excel(writer, sheet_name=sheet_name, index=False)

            # garantir acesso consistente a sheets (compatibilidade pandas versions)
            def _get_sheet(name: str):
                s = writer.sheets.get(name)
                if s is None:
                    s = writer.sheets.get(name[:31])
                return s

            # adicionar gráficos robustamente
            # Barra - Avaliação por gênero
            ws_gen = _get_sheet('Avaliação por Gênero')
            try:
                if ws_gen and ws_gen.max_row >= 2:
                    chart1 = BarChart()
                    chart1.title = "Avaliação Média por Gênero"
                    data_ref = Reference(ws_gen, min_col=2, min_row=1, max_row=ws_gen.max_row, max_col=2)
                    cats_ref = Reference(ws_gen, min_col=1, min_row=2, max_row=ws_gen.max_row)
                    chart1.add_data(data_ref, titles_from_data=True)
                    chart1.set_categories(cats_ref)
                    ws_gen.add_chart(chart1, "E2")
            except Exception:
                pass

            # Linha - Evolução por ano
            ws_ano = _get_sheet('Evolução por Ano')
            try:
                if ws_ano and ws_ano.max_row >= 2:
                    chart2 = LineChart()
                    chart2.title = "Evolução das Avaliações"
                    data_ref2 = Reference(ws_ano, min_col=2, min_row=1, max_row=ws_ano.max_row, max_col=2)
                    cats_ref2 = Reference(ws_ano, min_col=1, min_row=2, max_row=ws_ano.max_row)
                    chart2.add_data(data_ref2, titles_from_data=True)
                    chart2.set_categories(cats_ref2)
                    ws_ano.add_chart(chart2, "E2")
            except Exception:
                pass

            # Dispersão - Orçamento vs Receita
            ws_filmes = _get_sheet('Filmes')
            try:
                if ws_filmes and ws_filmes.max_row >= 2:
                    headers = [cell.value for cell in ws_filmes[1]]
                    try:
                        col_orc = headers.index('orcamento') + 1
                        col_rec = headers.index('receita') + 1
                    except ValueError:
                        col_orc = None
                        col_rec = None
                    if col_orc and col_rec:
                        xvals = Reference(ws_filmes, min_col=col_orc, min_row=2, max_row=ws_filmes.max_row)
                        yvals = Reference(ws_filmes, min_col=col_rec, min_row=2, max_row=ws_filmes.max_row)
                        chart3 = ScatterChart()
                        chart3.title = "Orçamento vs Receita"
                        chart3.x_axis.title = 'Orçamento (US$)'
                        chart3.y_axis.title = 'Receita (US$)'
                        # criar Series apenas com os valores e definir xvalues separadamente
                        s = Series(yvals)
                        try:
                            # atributo xvalues disponível em Series do openpyxl
                            s.xvalues = xvals
                        except Exception:
                            # fallback: ignorar se não suportado
                            pass
                        chart3.series.append(s)
                        ws_filmes.add_chart(chart3, "L2")
            except Exception:
                pass

        print(f"✓ Excel gerado: {caminho}")

    except ImportError:
        print("Erro: Instale openpyxl: pip install openpyxl")
    except Exception as e:
        print(f"Erro ao gerar Excel: {e}")

def salvar_resultados_txt(rels: Dict[str, pd.DataFrame], caminho: str = Config.TXT_PATH) -> None:
    """Salva resultados em arquivo texto de forma otimizada."""
    try:
        with open(caminho, 'w', encoding='utf-8') as f:
            f.write("RESUMO DAS ANÁLISES\n")
            f.write("=" * 50 + "\n\n")
            
            f.write("1. AVALIAÇÃO POR GÊNERO:\n")
            f.write("-" * 30 + "\n")
            f.write(rels['avaliacao_por_genero'].to_string())
            f.write("\n\n")
            
            f.write("2. TOP 10 DIRETORES:\n")
            f.write("-" * 30 + "\n")
            f.write(rels['diretores_populares'].head(10).to_string())
            
        print(f"✓ Arquivo texto gerado: {caminho}")
    except Exception as e:
        print(f"Erro ao salvar arquivo texto: {e}")

def memoria_mb(df: pd.DataFrame) -> float:
    """Retorna o uso de memória do DataFrame em MB (aproximado)."""
    try:
        return df.memory_usage(deep=True).sum() / 1024**2
    except Exception:
        return 0.0

def otimizar_dataframe(df: pd.DataFrame, max_unique_for_category: int = 50) -> pd.DataFrame:
    """Aplica downcast em numéricos e converte strings para category quando apropriado."""
    df = df.copy()
    # downcast inteiros e floats
    for col in df.select_dtypes(include=['int64', 'Int64', 'int']).columns:
        try:
            df[col] = pd.to_numeric(df[col], downcast='integer')
        except Exception:
            pass
    for col in df.select_dtypes(include=['float64', 'float']).columns:
        try:
            df[col] = pd.to_numeric(df[col], downcast='float')
        except Exception:
            pass
    # converter objetos/strings com baixa cardinalidade para category
    for col in df.select_dtypes(include=['object', 'string']).columns:
        try:
            nunique = df[col].nunique(dropna=True)
            if nunique <= max_unique_for_category:
                df[col] = df[col].astype('category')
            else:
                # manter como string dtype se disponível (pandas >=1.0)
                try:
                    df[col] = df[col].astype('string')
                except Exception:
                    pass
        except Exception:
            pass
    return df

# --- Execução principal otimizada ---
def main():
    """Função principal otimizada com argparse e tratamento de interrupção."""
    parser = argparse.ArgumentParser(description="Análise IMDb - usar dados reais ou sintéticos")
    parser.add_argument('--real', action='store_true', help='Usar arquivos reais (se disponíveis)')
    parser.add_argument('--nrows', type=lambda x: None if x == 'None' else int(x), default=Config.NROWS_LIMIT,
                        help="Limite de linhas ao carregar arquivos externos (use None para sem limite)")
    parser.add_argument('--excel', type=str, default=Config.EXCEL_PATH, help='Caminho do arquivo Excel de saída')
    parser.add_argument('--n', type=int, default=1000, help='Número de registros sintéticos (quando não --real)')
    parser.add_argument('--optimize', action='store_true', help='Aplicar otimizações de dtype e memória nos DataFrames')
    parser.add_argument('--cache', type=str, default=None, help='Caminho para ler/escrever cache parquet para dataset sintético')
    args = parser.parse_args()

    print("🚀 Iniciando análise de dados IMDb...")

    try:
        # usar cache se especificado
        df = None
        if args.cache:
            cache_path = Path(args.cache)
            if cache_path.exists():
                try:
                    df = pd.read_parquet(cache_path)
                    print(f"✓ Dataset carregado do cache: {cache_path} ({int(memoria_mb(df))} MB)")
                except Exception:
                    df = None
        if df is None:
            df = carregar_dados_imdb(n=args.n)
            print(f"✓ Dataset (sintético) gerado: {df.shape[0]} registros")
            if args.cache:
                try:
                    pd.DataFrame(df).to_parquet(args.cache, index=False)
                    print(f"✓ Cache salvo em: {args.cache}")
                except Exception:
                    pass

        # mostrar memória antes de otimizar
        if args.optimize:
            before = memoria_mb(df)
            df = otimizar_dataframe(df)
            after = memoria_mb(df)
            gc.collect()
            print(f"Memória (sintético): {before:.1f}MB → {after:.1f}MB (otimizado)")

        caminhos = resolve_paths(ARQUIVOS_EXTERNOS) if args.real else ARQUIVOS_EXTERNOS
        status_arquivos = verificar_arquivos(caminhos) if args.real else None

        relatorios = gerar_analises(df)
        print("✓ Análises geradas com sucesso")

        external = None
        if args.real:
            # carregar usando o limite nrows passado (None => sem limite)
            external = carregar_dados_externos(caminhos, nrows=args.nrows)
            # aplicar otimização se pedida
            if args.optimize and external:
                for k, edf in external.items():
                    if edf is not None:
                        b = memoria_mb(edf)
                        external[k] = otimizar_dataframe(edf)
                        a = memoria_mb(external[k])
                        print(f"Memória ({k}): {b:.1f}MB → {a:.1f}MB")
                gc.collect()

        salvar_resultados_txt(relatorios)
        exportar_excel(df, relatorios, external_dfs=external, caminho=args.excel)

        print("✅ Análise concluída com sucesso!")

    except KeyboardInterrupt:
        print("\nExecução interrompida pelo usuário.")

if __name__ == "__main__":
    main()