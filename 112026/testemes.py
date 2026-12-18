python -c "import sys; sys.path.insert(0,'scripts'); import loader as L; df=L.carregar_base(); print('MES_FOCO =', L.MES_FOCO, '| ANO =', L.ANO_FOCO); print(L.janela_13m(df['Categoria DRG CP'].eq('A') and df).AnoMes.unique()[-3:]); print(L.__file__)"

