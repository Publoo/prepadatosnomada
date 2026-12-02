"""
Proyecto Final - Preparación de Datos
Caso: Cervecería Nómada (datos de Soft Restaurant 12)

Pipeline completo: obtención -> limpieza -> transformación -> reducción -> integración.
Uso:  python proyecto_nomada.py <carpeta_datos> <carpeta_salida>
"""
import sys, json, os
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

DATA = sys.argv[1] if len(sys.argv) > 1 else "data"
OUT = sys.argv[2] if len(sys.argv) > 2 else "salida"
FIG = os.path.join(OUT, "figuras")
os.makedirs(FIG, exist_ok=True)
R = {}  # resultados para el reporte

plt.rcParams.update({"figure.dpi": 130, "axes.spines.top": False,
                     "axes.spines.right": False, "font.size": 9})
C1, C2, C3 = "#1f4e79", "#c0504d", "#9bbb59"

# =====================================================================
# 1) OBTENCIÓN
# =====================================================================
ventas_raw = pd.read_excel(os.path.join(DATA, "ventasxdia.xls"), sheet_name="ventasxdia")
prod_raw = pd.read_excel(os.path.join(DATA, "Productosmásvendidos_20261021123506.xlsx"),
                         sheet_name="Info", header=None)
R["ventas_shape"] = list(ventas_raw.shape)
R["prod_raw_shape"] = list(prod_raw.shape)
R["ventas_nulos"] = int(ventas_raw.isna().sum().sum())
R["ventas_duplicados"] = int(ventas_raw.duplicated().sum())
R["ventas_dtypes"] = {c: str(t) for c, t in ventas_raw.dtypes.items()}
R["fecha_min"] = str(ventas_raw.fecha.min().date())
R["fecha_max"] = str(ventas_raw.fecha.max().date())

desc = ventas_raw.drop(columns="fecha").describe().T
desc.to_csv(os.path.join(OUT, "estadisticas_originales.csv"))
R["desc_original"] = desc.round(2).reset_index().rename(columns={"index": "atributo"}).to_dict("records")

# =====================================================================
# 2) LIMPIEZA
# =====================================================================
v = ventas_raw.copy()
v["fecha"] = pd.to_datetime(v["fecha"])
v = v.sort_values("fecha").drop_duplicates("fecha").reset_index(drop=True)

# 2.1 Continuidad de la serie (¿faltan fechas?)
rango = pd.date_range(v.fecha.min(), v.fecha.max(), freq="D")
R["fechas_faltantes"] = int(len(rango.difference(v.fecha)))

# 2.2 Días cerrados (sin operación): total == 0
v["abierto"] = (v["total"] > 0).astype(int)
cerrados = v[v.abierto == 0].copy()
cerrados["dia"] = cerrados.fecha.dt.day_name()
R["dias_cerrados"] = int(len(cerrados))
R["dias_cerrados_domingo"] = int((cerrados.fecha.dt.dayofweek == 6).sum())
R["dias_cerrados_otros"] = [str(d.date()) + " (" + ["Lunes","Martes","Miércoles","Jueves","Viernes","Sábado","Domingo"][d.dayofweek] + ")" for d in cerrados.fecha if d.dayofweek != 6]
R["domingos_abiertos"] = [str(d.date()) for d in v[(v.fecha.dt.dayofweek == 6) & (v.abierto == 1)].fecha]

# 2.3 Reglas de consistencia contable
v["chk_total"] = (v.venta_neta + v.iva - v.total).round(2)
v["chk_neta"] = (v.alimentos + v.bebidas + v.otros - v.cortesias - v.descuentos - v.venta_neta).round(2)
v["chk_bruta"] = (v.alimentos + v.bebidas + v.otros - v.venta_neta).round(2)
R["inconsist_total"] = int((v.chk_total.abs() > 1).sum())
R["inconsist_neta"] = int((v.chk_neta.abs() > 1).sum())
R["dif_bruta_vs_neta"] = int((v.chk_bruta.abs() > 1).sum())
R["chk_neta_desc"] = v.loc[v.abierto == 1, "chk_neta"].describe().round(2).to_dict()
abiertos_tmp = v[v.abierto == 1]
R["iva_efectivo"] = round(float((abiertos_tmp.iva / abiertos_tmp.venta_neta).median() * 100), 2)
R["neg_values"] = int((v.select_dtypes("number") < 0).sum().sum())
v = v.drop(columns=["chk_total", "chk_neta", "chk_bruta"])

# 2.4 Conjunto de trabajo: sólo días abiertos
va = v[v.abierto == 1].copy().reset_index(drop=True)
R["dias_abiertos"] = int(len(va))

# 2.5 Detección de outliers en total diario (días abiertos)
x = va["total"]
q1, q3 = x.quantile([.25, .75]); iqr = q3 - q1
li, ls = q1 - 1.5 * iqr, q3 + 1.5 * iqr
z = (x - x.mean()) / x.std()
med = x.median(); mad = (x - med).abs().median()
mz = 0.6745 * (x - med) / mad
p1, p99 = x.quantile([.01, .99])
va["out_iqr"] = ((x < li) | (x > ls)).astype(int)
va["out_z"] = (z.abs() > 3).astype(int)
va["out_mad"] = (mz.abs() > 3.5).astype(int)
va["out_pct"] = ((x < p1) | (x > p99)).astype(int)
R["outliers"] = {
    "Q1": round(q1, 2), "Q3": round(q3, 2), "IQR": round(iqr, 2),
    "lim_inf": round(li, 2), "lim_sup": round(ls, 2),
    "n_iqr": int(va.out_iqr.sum()), "n_z": int(va.out_z.sum()),
    "n_mad": int(va.out_mad.sum()), "n_pct": int(va.out_pct.sum()),
    "media": round(x.mean(), 2), "mediana": round(med, 2), "std": round(x.std(), 2), "MAD": round(mad, 2),
}
R["outlier_dias"] = va.loc[va.out_iqr == 1, ["fecha", "total", "nopersonas", "cuentas"]] \
    .assign(fecha=lambda d: d.fecha.dt.strftime("%Y-%m-%d"), dia=lambda d: pd.to_datetime(d.fecha).dt.dayofweek.map({0:"Lunes",1:"Martes",2:"Miércoles",3:"Jueves",4:"Viernes",5:"Sábado",6:"Domingo"})) \
    .round(2).to_dict("records")
# Decisión: los outliers son ventas reales (eventos, fines de semana fuertes) -> se CONSERVAN
# y se marcan con una bandera; para modelos se ofrece versión winsorizada.
va["total_winsor"] = x.clip(upper=ls)

fig, ax = plt.subplots(1, 2, figsize=(9, 3.2))
ax[0].boxplot(x, vert=False, widths=.5, patch_artist=True,
              boxprops=dict(facecolor="#dce6f1", color=C1), medianprops=dict(color=C2))
ax[0].set_title("Boxplot del total diario (días abiertos)"); ax[0].set_xlabel("MXN")
ax[1].hist(x, bins=25, color=C1, alpha=.85)
ax[1].axvline(ls, color=C2, ls="--", label=f"Límite IQR sup. ${ls:,.0f}")
ax[1].set_title("Distribución del total diario"); ax[1].set_xlabel("MXN"); ax[1].legend()
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig2_outliers.png")); plt.close(fig)

# 2.6 Limpieza del catálogo de productos
hdr_row = prod_raw.index[prod_raw.iloc[:, 0].astype(str).str.strip() == "Empresa"][0]
p = prod_raw.iloc[hdr_row + 1:].copy()
p.columns = ["Empresa", "Clave", "Descripcion", "Grupo", "Cantidad", "Precio_promedio",
             "Importe_sin_impuesto", "Total"]
filas_antes = len(p)
p = p[pd.to_numeric(p["Clave"], errors="coerce").notna()]          # quita totales/encabezados repetidos
p["Empresa"] = p["Empresa"].ffill().fillna("Nomada")
for c in ["Cantidad", "Precio_promedio", "Importe_sin_impuesto", "Total"]:
    p[c] = pd.to_numeric(p[c], errors="coerce")
p["Clave"] = p["Clave"].astype(int).astype(str)
p["Descripcion"] = p["Descripcion"].astype(str).str.strip().str.upper()
p["Grupo"] = p["Grupo"].astype(str).str.strip().str.upper()
p = p.drop_duplicates("Clave").reset_index(drop=True)
R["prod_filas_meta_eliminadas"] = int(prod_raw.shape[0] - len(p))
R["prod_n"] = int(len(p)); R["prod_grupos"] = int(p.Grupo.nunique())
R["prod_nulos"] = int(p.isna().sum().sum())
R["prod_total"] = round(float(p.Total.sum()), 2); R["prod_cant"] = round(float(p.Cantidad.sum()), 2)
R["prod_cero"] = int((p.Total == 0).sum())

# =====================================================================
# 3) TRANSFORMACIÓN
# =====================================================================
dias_es = {0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves", 4: "Viernes", 5: "Sábado", 6: "Domingo"}
meses_es = {6: "Junio", 7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre"}
for df in (v, va):
    df["dia_semana_num"] = df.fecha.dt.dayofweek
    df["dia_semana"] = df.dia_semana_num.map(dias_es)
    df["mes_num"] = df.fecha.dt.month
    df["mes"] = df.mes_num.map(meses_es)
    df["semana_iso"] = df.fecha.dt.isocalendar().week.astype(int)
    df["quincena"] = np.where(df.fecha.dt.day <= 15, 1, 2)
    df["fin_de_semana"] = df.dia_semana_num.isin([4, 5]).astype(int)  # viernes-sábado (domingo cierra)

# variables derivadas (ratios de negocio)
va["pct_bebidas"] = (va.bebidas / (va.alimentos + va.bebidas + va.otros)).round(4)
va["pct_alimentos"] = (va.alimentos / (va.alimentos + va.bebidas + va.otros)).round(4)
va["pct_propina"] = (va.propina / va.venta_neta).round(4)
va["personas_por_cuenta"] = (va.nopersonas / va.cuentas).round(3)
va["ticket_persona"] = (va.venta_neta / va.nopersonas).round(2)
va["ticket_cuenta"] = (va.venta_neta / va.cuentas).round(2)
# normalización
for c in ["total", "nopersonas", "cuentas"]:
    va[c + "_minmax"] = ((va[c] - va[c].min()) / (va[c].max() - va[c].min())).round(4)
    va[c + "_z"] = ((va[c] - va[c].mean()) / va[c].std()).round(4)
va["log_total"] = np.log1p(va.total).round(4)
va["sqrt_total"] = np.sqrt(va.total).round(4)
R["skew_total"] = round(float(va.total.skew()), 3); R["skew_log"] = round(float(va.log_total.skew()), 3); R["skew_sqrt"] = round(float(va.sqrt_total.skew()), 3)
# discretización por cuantiles
va["nivel_venta"] = pd.qcut(va.total, 3, labels=["Baja", "Media", "Alta"])
R["cortes_nivel"] = [round(float(c), 2) for c in pd.qcut(va.total, 3, retbins=True)[1]]
# one-hot del día
dummies = pd.get_dummies(va.dia_semana, prefix="dia", dtype=int)
va = pd.concat([va, dummies], axis=1)
R["n_cols_transformado"] = int(va.shape[1])

# Resúmenes por día de la semana y mes
orden = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
por_dia = va.groupby("dia_semana").agg(dias=("total", "size"), total_prom=("total", "mean"),
                                        personas_prom=("nopersonas", "mean"), ticket_persona=("ticket_persona", "mean"),
                                        pct_bebidas=("pct_bebidas", "mean")).reindex(orden).dropna(how="all").round(2)
por_mes = va.groupby(["mes_num", "mes"]).agg(dias_abiertos=("total", "size"), venta_total=("total", "sum"),
                                              total_prom=("total", "mean"), personas=("nopersonas", "sum"),
                                              ticket_persona=("ticket_persona", "mean")).round(2).reset_index()
por_dia.to_csv(os.path.join(OUT, "resumen_por_dia_semana.csv"))
por_mes.to_csv(os.path.join(OUT, "resumen_por_mes.csv"), index=False)
R["por_dia"] = por_dia.reset_index().to_dict("records")
R["por_mes"] = por_mes.drop(columns="mes_num").to_dict("records")
R["pct_bebidas_global"] = round(float(va.bebidas.sum() / (va.alimentos + va.bebidas + va.otros).sum() * 100), 2)
R["pct_alimentos_global"] = round(float(va.alimentos.sum() / (va.alimentos + va.bebidas + va.otros).sum() * 100), 2)
R["pct_otros_global"] = round(100 - R["pct_bebidas_global"] - R["pct_alimentos_global"], 2)

fig, ax = plt.subplots(figsize=(8.5, 3))
ax.plot(v.fecha, v.total, color="#bbbbbb", lw=.8, label="Total diario (incl. cerrados)")
ax.plot(va.fecha, va.total.rolling(7, min_periods=1).mean(), color=C1, lw=2, label="Media móvil 7 días abiertos")
ax.scatter(va.loc[va.out_iqr == 1, "fecha"], va.loc[va.out_iqr == 1, "total"], color=C2, s=18, zorder=3, label="Outlier IQR")
ax.set_title("Serie diaria de ventas totales – Cervecería Nómada (jun–nov 2026)"); ax.set_ylabel("MXN"); ax.set_ylim(0, 30000); ax.legend(fontsize=7, ncol=3, loc="upper center", frameon=False)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig1_serie.png")); plt.close(fig)

fig, ax = plt.subplots(1, 2, figsize=(9, 3.2))
ax[0].bar(por_dia.index, por_dia.total_prom, color=C1); ax[0].set_title("Venta promedio por día de la semana")
ax[0].tick_params(axis="x", rotation=45); ax[0].set_ylabel("MXN")
ax[1].bar(por_mes.mes, por_mes.total_prom, color=C3); ax[1].set_title("Venta promedio diaria por mes")
ax[1].tick_params(axis="x", rotation=45)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig3_dia_mes.png")); plt.close(fig)

fig, ax = plt.subplots(1, 3, figsize=(9.5, 2.9))
ax[0].hist(va.total, bins=20, color=C1); ax[0].set_title(f"Original (asimetría {R['skew_total']})")
ax[1].hist(va.sqrt_total, bins=20, color=C3); ax[1].set_title(f"Raíz cuadrada (asimetría {R['skew_sqrt']})")
ax[2].hist(va.log_total, bins=20, color=C2); ax[2].set_title(f"log(1+x) (asimetría {R['skew_log']})")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig4_transformacion_log.png")); plt.close(fig)

# =====================================================================
# 4) REDUCCIÓN
# =====================================================================
num = ["alimentos", "bebidas", "otros", "cortesias", "descuentos", "venta_neta", "iva", "total",
       "propina", "nopersonas", "cuentas", "promedio_por_personas", "promedio_por_cuentas"]
corr = va[num].corr()
pares = [(a, b, round(corr.loc[a, b], 3)) for i, a in enumerate(num) for b in num[i + 1:] if abs(corr.loc[a, b]) >= 0.95]
R["pares_correlacion_alta"] = pares
fig, ax = plt.subplots(figsize=(6.5, 5.2))
im = ax.imshow(corr, cmap="RdBu_r", vmin=-1, vmax=1)
ax.set_xticks(range(len(num))); ax.set_xticklabels(num, rotation=90, fontsize=7)
ax.set_yticks(range(len(num))); ax.set_yticklabels(num, fontsize=7)
for i in range(len(num)):
    for j in range(len(num)):
        ax.text(j, i, f"{corr.iloc[i, j]:.2f}", ha="center", va="center", fontsize=5.5)
fig.colorbar(im, ax=ax, shrink=.8); ax.set_title("Matriz de correlación (Pearson)")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig5_correlacion.png")); plt.close(fig)

# a) reducción de atributos: redundantes/derivados
eliminar = ["iva", "total", "promedio_por_personas", "promedio_por_cuentas", "otros", "descuentos"]
R["atributos_eliminados"] = eliminar
var_baja = va[["otros", "cortesias", "descuentos"]].astype(bool).mean().round(3).to_dict()
R["pct_dias_con_valor"] = var_baja
# b) PCA manual (numpy) sobre variables estandarizadas
pca_vars = ["alimentos", "bebidas", "cortesias", "propina", "nopersonas", "cuentas", "venta_neta"]
Xs = (va[pca_vars] - va[pca_vars].mean()) / va[pca_vars].std()
eigval, eigvec = np.linalg.eigh(np.cov(Xs.T))
idx = eigval.argsort()[::-1]; eigval, eigvec = eigval[idx], eigvec[:, idx]
expl = eigval / eigval.sum()
R["pca_varianza"] = [round(float(e) * 100, 2) for e in expl]
R["pca_acum2"] = round(float(expl[:2].sum() * 100), 2)
R["pca_cargas_pc1"] = {k: round(float(c), 3) for k, c in zip(pca_vars, eigvec[:, 0])}
pcs = Xs.values @ eigvec[:, :2]
va["PC1"], va["PC2"] = pcs[:, 0].round(4), pcs[:, 1].round(4)
fig, ax = plt.subplots(1, 2, figsize=(9, 3.2))
ax[0].bar(range(1, len(expl) + 1), expl * 100, color=C1); ax[0].plot(range(1, len(expl) + 1), np.cumsum(expl) * 100, "o-", color=C2)
ax[0].set_title("PCA: varianza explicada (%)"); ax[0].set_xlabel("Componente")
sc = ax[1].scatter(pcs[:, 0], pcs[:, 1], c=va.dia_semana_num, cmap="viridis", s=14)
ax[1].set_title("Días proyectados en PC1–PC2 (color = día sem.)"); ax[1].set_xlabel("PC1"); ax[1].set_ylabel("PC2")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig6_pca.png")); plt.close(fig)
# c) reducción de instancias: agregación semanal
semanal = va.set_index("fecha").resample("W-SAT").agg({"total": "sum", "venta_neta": "sum", "nopersonas": "sum",
                                                          "cuentas": "sum", "abierto": "sum"}).rename(columns={"abierto": "dias_abiertos"})
semanal.round(2).to_csv(os.path.join(OUT, "ventas_semanales.csv"))
R["n_semanas"] = int(len(semanal))
# d) Pareto de productos (80/20)
ps = p.sort_values("Total", ascending=False).reset_index(drop=True)
ps["pct_acum"] = ps.Total.cumsum() / ps.Total.sum()
n80 = int((ps.pct_acum < 0.80).sum() + 1)
R["pareto_n80"] = n80; R["pareto_pct_prod"] = round(n80 / len(ps) * 100, 1)
R["top10"] = ps.head(10)[["Descripcion", "Grupo", "Cantidad", "Total"]].round(2).to_dict("records")
fig, ax = plt.subplots(figsize=(8.5, 3))
ax.bar(range(len(ps)), ps.Total, color=C1, width=1)
ax2 = ax.twinx(); ax2.plot(range(len(ps)), ps.pct_acum * 100, color=C2); ax2.axhline(80, ls="--", color="gray")
ax2.axvline(n80, ls=":", color="gray"); ax2.set_ylabel("% acumulado")
ax.set_title(f"Diagrama de Pareto: {n80} de {len(ps)} productos generan el 80% del ingreso"); ax.set_xlabel("Productos (ordenados)"); ax.set_ylabel("MXN")
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig7_pareto.png")); plt.close(fig)

va_reducido = va[["fecha", "dia_semana", "mes", "semana_iso", "fin_de_semana", "alimentos", "bebidas", "cortesias",
                  "venta_neta", "propina", "nopersonas", "cuentas", "ticket_persona", "pct_bebidas",
                  "nivel_venta", "out_iqr", "PC1", "PC2"]]
R["reducido_shape"] = list(va_reducido.shape)

# =====================================================================
# 5) INTEGRACIÓN
# =====================================================================
# 5.1 Catálogo de grupos -> categoría contable de Soft Restaurant (alimentos / bebidas / otros)
def categoria(g):
    g = g.upper()
    if any(k in g for k in ["CERVEZA", "BEBIDA", "COCKTAIL", "REFRESCO", "COCTEL", "COCTEL", "MEZCAL", "VINO", "TEQUILA",
                            "DESTILADO", "CAFE", "AGUA", "GROWLER", "LATA", "BOTELLA", "SIN ALCOHOL", "TRAGO",
                            "MICHE", "SHOT", "LICOR", "WHISKY", "RON", "GIN"]):
        return "bebidas"
    if any(k in g for k in ["MERCH", "PROMO", "GORRA", "PLAYERA", "ARTICULO", "VARIOS", "EVENTO", "ENVASE"]):
        return "otros"
    return "alimentos"
grupos = p.groupby("Grupo").agg(productos=("Clave", "size"), cantidad=("Cantidad", "sum"), total=("Total", "sum")) \
    .sort_values("total", ascending=False)
grupos["categoria"] = [categoria(g) for g in grupos.index]
grupos.round(2).to_csv(os.path.join(OUT, "resumen_por_grupo.csv"))
R["grupos"] = grupos.round(2).reset_index().to_dict("records")
p["categoria"] = p.Grupo.map(grupos.categoria)

# 5.2 Ventana común: 21-jun-2026 a 21-oct-2026
ini, fin = pd.Timestamp("2026-06-21"), pd.Timestamp("2026-10-21")
vw = v[(v.fecha >= ini) & (v.fecha <= fin)]
mix_diario = {"alimentos": vw.alimentos.sum(), "bebidas": vw.bebidas.sum(), "otros": vw.otros.sum()}
mix_prod = p.groupby("categoria").Importe_sin_impuesto.sum().to_dict()
comp = pd.DataFrame({"ventasxdia_MXN": pd.Series(mix_diario), "productos_MXN": pd.Series(mix_prod)}).fillna(0)
comp["pct_ventasxdia"] = comp.ventasxdia_MXN / comp.ventasxdia_MXN.sum() * 100
comp["pct_productos"] = comp.productos_MXN / comp.productos_MXN.sum() * 100
comp = comp.round(2)
comp.to_csv(os.path.join(OUT, "integracion_comparativo_categorias.csv"))
R["integ_comp"] = comp.reset_index().rename(columns={"index": "categoria"}).to_dict("records")
R["integ_dias_ventana"] = int(len(vw)); R["integ_dias_abiertos_ventana"] = int((vw.abierto == 1).sum())
R["integ_total_ventasxdia"] = round(float(vw.total.sum()), 2)
R["integ_neta_ventasxdia"] = round(float((vw.alimentos + vw.bebidas + vw.otros).sum()), 2)
R["integ_total_productos"] = R["prod_total"]
R["integ_dif_pct"] = round((R["prod_total"] - R["integ_neta_ventasxdia"]) / R["integ_neta_ventasxdia"] * 100, 2)

# 5.3 Tabla integrada (modelo estrella simple): hecho diario + dimensión calendario + perfil de mix por categoría
cal = pd.DataFrame({"fecha": rango})
cal["dia_semana"] = cal.fecha.dt.dayofweek.map(dias_es); cal["mes"] = cal.fecha.dt.month.map(meses_es)
cal["semana_iso"] = cal.fecha.dt.isocalendar().week.astype(int)
cal["en_ventana_productos"] = ((cal.fecha >= ini) & (cal.fecha <= fin)).astype(int)
integrada = cal.merge(v[["fecha", "abierto", "alimentos", "bebidas", "otros", "cortesias", "descuentos", "venta_neta",
                         "iva", "total", "propina", "nopersonas", "cuentas"]], on="fecha", how="left") \
    .merge(va[["fecha", "ticket_persona", "pct_bebidas", "nivel_venta", "out_iqr", "PC1", "PC2"]], on="fecha", how="left")
# Estimación de unidades de cerveza por día: reparte unidades de productos de bebida según el peso de bebidas del día
u_beb = p.loc[p.categoria == "bebidas", "Cantidad"].sum()
peso = integrada.bebidas.where(integrada.en_ventana_productos == 1, 0)
integrada["unid_bebida_estimadas"] = (peso / peso.sum() * u_beb).round(1)
R["integrada_shape"] = list(integrada.shape)
R["u_beb"] = round(float(u_beb), 1)

fig, ax = plt.subplots(figsize=(6.5, 3))
w = .38; xs = np.arange(len(comp))
ax.bar(xs - w / 2, comp.pct_ventasxdia, w, label="ventasxdia.xls", color=C1)
ax.bar(xs + w / 2, comp.pct_productos, w, label="Productos más vendidos", color=C3)
ax.set_xticks(xs); ax.set_xticklabels(comp.index); ax.set_ylabel("% de la venta")
ax.set_title("Integración: mezcla de venta por categoría (21-jun a 21-oct)"); ax.legend()
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig8_integracion.png")); plt.close(fig)

top_g = grupos.head(10)[::-1]
fig, ax = plt.subplots(figsize=(7.5, 3.4))
ax.barh(top_g.index, top_g.total, color=[C1 if c == "bebidas" else C3 if c == "alimentos" else C2 for c in top_g.categoria])
ax.set_title("Top 10 grupos de productos por ingreso (azul = bebidas, verde = alimentos)"); ax.set_xlabel("MXN")
ax.tick_params(axis="y", labelsize=7)
fig.tight_layout(); fig.savefig(os.path.join(FIG, "fig9_grupos.png")); plt.close(fig)

# =====================================================================
# Indicadores generales
# =====================================================================
R["venta_total"] = round(float(v.total.sum()), 2); R["venta_neta"] = round(float(v.venta_neta.sum()), 2)
R["prom_global"] = round(float(v.total.mean()), 2); R["prom_abiertos"] = round(float(va.total.mean()), 2)
pico = va.loc[va.total.idxmax()]
R["max_personas"] = {"fecha": str(va.loc[va.nopersonas.idxmax(),"fecha"].date()), "personas": int(va.nopersonas.max()), "total": round(float(va.loc[va.nopersonas.idxmax(),"total"]),2)}
R["pico"] = {"fecha": str(pico.fecha.date()), "dia": dias_es[pico.fecha.dayofweek], "total": round(float(pico.total), 2),
             "personas": int(pico.nopersonas), "cuentas": int(pico.cuentas)}
R["personas_total"] = int(v.nopersonas.sum()); R["cuentas_total"] = int(v.cuentas.sum())
R["ticket_persona_global"] = round(float(va.venta_neta.sum() / va.nopersonas.sum()), 2)
R["propina_total"] = round(float(v.propina.sum()), 2)
R["pct_propina_global"] = round(float(va.propina.sum() / va.venta_neta.sum() * 100), 2)

# =====================================================================
# Exportación
# =====================================================================
v.to_csv(os.path.join(OUT, "ventasxdia_limpio_completo.csv"), index=False)
va.to_csv(os.path.join(OUT, "ventasxdia_transformado_dias_abiertos.csv"), index=False)
va_reducido.to_csv(os.path.join(OUT, "ventasxdia_reducido.csv"), index=False)
p.to_csv(os.path.join(OUT, "productos_limpio.csv"), index=False)
integrada.to_csv(os.path.join(OUT, "dataset_integrado_nomada.csv"), index=False)
with open(os.path.join(OUT, "resultados.json"), "w", encoding="utf-8") as f:
    json.dump(R, f, ensure_ascii=False, indent=1, default=str)
print(json.dumps(R, ensure_ascii=False, indent=1, default=str))
