import smtplib, ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path
import numpy as np, pandas as pd, plotly.express as px, plotly.graph_objects as go
from plotly.subplots import make_subplots
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Cierre de OFs", page_icon="🏭", layout="wide")
PALETAS = {  # INK, principal, ok, aviso, malo, fondo, tono suave
    "Índigo": ("#1E1B4B", "#4F46E5", "#22A06B", "#F59E0B", "#EF4444", "#F6F7FB", "#C9CDF7"),
    "Esmeralda": ("#10281C", "#047857", "#34B27B", "#F2A516", "#E5484D", "#F4F8F5", "#BFE3D0"),
    "Grafito": ("#1F2933", "#334E68", "#2FA77A", "#F0A030", "#E5484D", "#F5F6F8", "#CBD5E1"),
}
INK, TEAL, OK, WARN, BAD, BG, TINT = PALETAS[st.session_state.get("tema", "Índigo")]

st.markdown(f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Sora:wght@500;700&family=IBM+Plex+Sans:wght@400;500;600&display=swap');
html, body, [class*="css"], .stApp {{ font-family:'IBM Plex Sans',sans-serif; }}
.stApp {{ background:{BG}; }}
#MainMenu, footer, [data-testid="stDeployButton"], [data-testid="stToolbar"] {{ display:none !important; }}
[data-testid="stHeader"] {{ background:transparent; }}
[data-testid="stSidebar"] {{ background:#FFFFFF; border-right:1px solid #E4E7EF; }}
.block-container {{ padding-top:1.6rem; max-width:1500px; }}
h1,h2,h3 {{ font-family:'Sora',sans-serif; color:{INK}; letter-spacing:-.01em; }}
.titulo {{ font-family:'Sora'; font-size:2rem; font-weight:700; color:{INK}; margin:0; line-height:1.15; }}
.sub {{ color:#667085; margin:.15rem 0 1.3rem; }}
.hero {{ background:linear-gradient(115deg,{INK} 0%,{TEAL} 100%); border-radius:18px; padding:26px 30px; margin-bottom:20px; display:flex; justify-content:space-between; align-items:flex-end; gap:20px; flex-wrap:wrap; }}
.hero .titulo {{ color:#fff; }}
.hero .eyebrow {{ color:rgba(255,255,255,.72); font-size:.75rem; font-weight:600; letter-spacing:.14em; margin-bottom:6px; }}
.hero .chips span {{ display:inline-block; background:rgba(255,255,255,.16); color:#fff; border-radius:999px; padding:5px 14px; margin-left:8px; font-size:.82rem; font-weight:500; }}
.kpi {{ background:#fff; border-radius:16px; padding:18px 20px; border:1px solid #E4E7EF; border-left:5px solid var(--c); min-height:148px; box-shadow:0 1px 2px rgba(16,24,40,.04), 0 6px 16px rgba(16,24,40,.05); transition:transform .15s; }}
.kpi:hover {{ transform:translateY(-2px); }}
.kpi .v {{ font-family:'Sora'; font-size:2.1rem; font-weight:700; color:{INK}; line-height:1.1; }}
.kpi .l {{ font-weight:600; color:{INK}; margin-top:5px; }}
.kpi .s {{ font-size:.82rem; color:#667085; margin-top:3px; }}
.kpi .pill {{ float:right; font-size:.68rem; font-weight:700; letter-spacing:.04em; padding:3px 9px; border-radius:999px; }}
.stTabs [role="tablist"] {{ gap:8px; border-bottom:none !important; box-shadow:none !important; margin-bottom:6px; }}
.stTabs button[role="tab"] {{ background:#fff !important; border:1px solid #E4E7EF !important; border-radius:999px !important; padding:6px 18px !important; height:auto !important; font-weight:600; color:#667085; }}
.stTabs button[role="tab"][aria-selected="true"] {{ background:{TEAL} !important; border-color:{TEAL} !important; color:#fff !important; }}
.stTabs button[role="tab"][aria-selected="true"] p {{ color:#fff !important; }}
.stTabs [role="tablist"] ~ div, .stTabs [data-baseweb="tab-border"] {{ border-color:transparent !important; background:transparent !important; }}
.stTabs [data-baseweb="tab-highlight"], .stTabs [data-baseweb="tab-border"] {{ display:none; }}
[data-testid="stPlotlyChart"] {{ background:#fff; border:1px solid #E4E7EF; border-radius:16px; padding:10px 12px; box-shadow:0 1px 2px rgba(16,24,40,.04); }}
[data-testid="stDataFrame"] {{ border:1px solid #E4E7EF; border-radius:14px; overflow:hidden; }}
.stButton > button, .stDownloadButton > button {{ border-radius:10px; border:1px solid {TEAL}; color:{TEAL}; font-weight:600; background:#fff; }}
.stButton > button:hover, .stDownloadButton > button:hover {{ background:{TEAL}; color:#fff; border-color:{TEAL}; }}
</style>""", unsafe_allow_html=True)

def acceso():
    import hmac
    try: clave = st.secrets["app_password"]
    except Exception: return
    if st.session_state.get("ok"): return
    st.markdown('<p class="titulo">Cierre de órdenes de fabricación</p><p class="sub">Ingresa la contraseña para ver el dashboard.</p>', unsafe_allow_html=True)
    p = st.text_input("Contraseña", type="password")
    if p and hmac.compare_digest(p, str(clave)): st.session_state["ok"] = True; st.rerun()
    if p: st.error("Contraseña incorrecta.")
    st.stop()
acceso()
INSUMOS = {"MP & INSUMOS", "PACKAGING", "SUMINISTROS", "ENVASES Y EMBALAJES"}

# ---------- datos ----------
@st.cache_data(show_spinner="Procesando datos…")
def cargar(src):
    x = pd.ExcelFile(src)
    o, c = x.parse("Sheet1"), x.parse("consumo")
    f = lambda s: pd.to_datetime(s, dayfirst=True, errors="coerce")
    o = o.rename(columns={"Nro Documento": "of", "ITEM": "item", "Fecha de Vencimiento": "ven", "Fecha de Cierre": "cie",
        "Fecha de Declaración": "dec", "Estado": "estado", "Cantidad Planificada": "plan", "Cantidad Completada": "comp",
        "Produccion(kilos)": "kg", "Grupo Art": "grupo", "Linea Prod": "linea", "B2B": "b2b"})
    c = c.rename(columns={"ORDEN DE FABRICACIÓN": "of", "FECHA": "creacion", "MATERIA PRIMA, EMBALAJE, ETC": "material",
        "CANT REQUERIDA": "req", "CANT ENTREGADA": "ent", "STOCK EN ALM": "stock"})
    for k in ("ven", "cie", "dec"): o[k] = f(o[k])
    c["creacion"] = f(c["creacion"])
    cer = o.estado.eq("Cerrada")
    o["sin_cierre"] = cer & o.cie.isna()
    o["cierre_incons"] = cer & o.cie.notna() & (o.cie < o.dec)
    o["cierre_ef"] = o.cie.where(~(cer & (o.cie.isna() | (o.cie < o.dec))), o.dec)   # sin cierre -> fecha de declaración
    o["dias_dec"] = (o.dec - o.ven).dt.days
    o["a_tiempo"] = np.where(o.dec.notna(), (o.dec <= o.ven).astype(float), np.nan)
    o["cumpl"] = np.where(cer, o.comp / o.plan.replace(0, np.nan), np.nan)
    c["frac"] = np.minimum(c.ent / c.req.replace(0, np.nan), 1).fillna(1)
    c["falta_stock"] = (c.ent < c.req) & (c.stock < c.req - c.ent)
    ag = c.groupby("of").agg(creacion=("creacion", "first"), entrega=("frac", "mean"), faltas=("falta_stock", "sum")).reset_index()
    o = o.merge(ag, on="of", how="left")
    o["ciclo"] = (o.dec - o.creacion).dt.days
    o["dias_cierre"] = np.where(cer & ~o.sin_cierre & ~o.cierre_incons, (o.cie - o.dec).dt.days, np.nan)
    p = pd.DataFrame()
    if "despacho" in x.sheet_names:
        p = x.parse("despacho").rename(columns={"Número de documento": "doc", "Status de documento": "status", "Fecha de vencimiento": "ven",
            "Descripción del artículo": "art", "Cantidad": "cant", "Unidad de medida de inventario": "um", "De código de almacén": "origen",
            "Código de almacén": "destino", "FechaTransferencia": "ftr", "EstadoTransferencia": "etr", "CantidadAtendida": "aten", "Nombre de grupo": "grupo"})
        for k_ in ("ven", "ftr"): p[k_] = f(p[k_])
        p["fcont"] = f(p["Fecha de contabilización"])
        p["origen"], p["destino"] = p.origen.astype(str), p.destino.astype(str)
        p["pend"] = (p.cant - p.aten).clip(lower=0)
        p["cumpl"] = np.minimum(p.aten / p.cant.replace(0, np.nan), 1).fillna(0)
        p["completa"] = p.pend < 1e-6
        cod = p["Número de artículo"].astype(str).str.strip().str.upper()
        if "Negocio" in x.sheet_names:
            ng = x.parse("Negocio"); ng = ng.assign(k=ng["Número de artículo"].astype(str).str.strip().str.upper()).drop_duplicates("k").set_index("k")["Negocio"]
            p["negocio"] = cod.map(ng).fillna("Sin negocio")
        else: p["negocio"] = "Sin negocio"
        p["tr_ok"] = np.where(p.etr.notna(), (p.ftr <= p.ven).astype(float), np.nan)
    return o, c, p

def kpis(d):
    cer, dc = d[d.estado == "Cerrada"], d[d.dec.notna()]
    n = lambda s: s.mean() if len(s) else np.nan
    return dict(total=len(d), cerradas=len(cer), pct_cierre=100 * len(cer) / len(d) if len(d) else np.nan,
        pct_tiempo=100 * n(dc.a_tiempo), atraso=n(dc.loc[dc.dias_dec > 0, "dias_dec"]), ciclo=n(dc.ciclo),
        dias_cierre=n(cer.dias_cierre.dropna()), cumpl=100 * n(cer.cumpl),
        desv=100 * n((cer.cumpl - 1).abs()), fuera=100 * n(((cer.cumpl - 1).abs() > .05).astype(float)),
        entrega=100 * n(d.entrega.dropna()),
        kg=d.kg.sum(), kg_dia=d.kg.sum() / max(dc.dec.dt.normalize().nunique(), 1))

def filtrar_desp(P, r, g=None, o=None, de=None):
    if P.empty: return P
    p = P
    if len(r) == 2: p = p[(p.ftr.dt.date >= r[0]) & (p.ftr.dt.date <= r[1])]
    if g is not None: p = p[p.grupo.isin(g)]
    if o: p = p[p.origen.isin(o)]
    if de: p = p[p.destino.isin(de)]
    return p

def kdesp(p):
    tr = p[p.etr.notna()]
    return dict(lineas=len(p), docs=p.doc.nunique(), abiertos=p.loc[p.status == "O", "doc"].nunique(), completas=100 * p.completa.mean(), cumpl=100 * p.cumpl.mean(),
        a_tiempo=100 * tr.tr_ok.mean() if len(tr) else np.nan, und=p.loc[p.um == "UNIDAD (BIENES)", "aten"].sum(), kg=p.loc[p.um == "KILOGRAMO", "aten"].sum(), pend_lin=int((~p.completa).sum()))

def fmt(v, suf="", dec=1): return "—" if pd.isna(v) else f"{v:,.{dec}f}{suf}"
def card(l, v, s, c=TEAL):
    pill = {OK: "EN META", WARN: "ATENCIÓN", BAD: "CRÍTICO"}.get(c)
    p = f'<span class="pill" style="background:{c}22;color:{c}">{pill}</span>' if pill else ""
    return f'<div class="kpi" style="--c:{c}">{p}<div class="v">{v}</div><div class="l">{l}</div><div class="s">{s}</div></div>'
def color(v, ok, warn): return OK if v >= ok else WARN if v >= warn else BAD
def estilo(fig, h=360):
    fig.update_layout(template="plotly_white", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)", height=h, colorway=[TEAL, WARN, OK, BAD, TINT, INK],
        margin=dict(l=12, r=12, t=48, b=40), font=dict(family="IBM Plex Sans", color=INK), title=dict(font=dict(family="Sora", size=15)),
        legend=dict(orientation="h", y=-0.2, x=0), hoverlabel=dict(bgcolor="#fff", font_size=12, bordercolor="#E4E7EF"))
    fig.update_xaxes(gridcolor="#EEF0F6", zeroline=False, linecolor="#E4E7EF"); fig.update_yaxes(gridcolor="#EEF0F6", zeroline=False)
    try: fig.update_traces(marker_cornerradius=6, selector=dict(type="bar"))
    except Exception: pass
    return fig

def gauge(v, titulo):
    v = 0 if pd.isna(v) else v
    return go.Figure(go.Indicator(mode="gauge+number", value=v, number=dict(suffix="%", valueformat=".1f", font=dict(size=44, color=INK)),
        title=dict(text=titulo, font=dict(size=16)),
        gauge=dict(axis=dict(range=[0, 100], tickwidth=0, tickcolor="#fff"), bar=dict(color=color(v, 90, 75), thickness=.3), bgcolor="#E9ECF4", borderwidth=0,
        threshold=dict(line=dict(color=INK, width=3), thickness=.8, value=90))))

# ---------- correo ----------
def app_url():
    try: return st.secrets["app_url"]
    except Exception: return "http://localhost:8501"

def graficos(d):
    import io, matplotlib; matplotlib.use("Agg"); import matplotlib.pyplot as plt
    def png(fig):
        b = io.BytesIO(); fig.savefig(b, format="png", dpi=160, bbox_inches="tight", facecolor="white"); plt.close(fig); return b.getvalue()
    def base(h=3.0):
        fig, ax = plt.subplots(figsize=(6.4, h))
        for sp in ("top", "right", "left"): ax.spines[sp].set_visible(False)
        ax.spines["bottom"].set_color("#C9D3DC"); ax.tick_params(colors="#5B6B7B", length=0, labelsize=8)
        return fig, ax
    sem = lambda v: OK if v >= 90 else WARN if v >= 75 else BAD
    out = {}
    g = d.groupby("per").agg(ofs=("of", "size"), t=("a_tiempo", "mean")).reset_index()
    lab = g.per.dt.strftime("%d/%m" if gran == "Día" else "%b %Y"); x = np.arange(len(g))
    fig, ax = base(); ax.bar(x, g.ofs, color=TINT, width=.6); ax.set_xticks(x); ax.set_xticklabels(lab); ax.set_ylabel("OFs", color="#5B6B7B", fontsize=8)
    a2 = ax.twinx(); a2.plot(x, g.t * 100, color=TEAL, lw=2.6, marker="o"); a2.set_ylim(0, 108); a2.axhline(90, color=WARN, lw=1, ls="--")
    a2.yaxis.set_major_formatter(lambda v, _: f"{v:.0f}%"); a2.tick_params(colors=TEAL, length=0, labelsize=8)
    for sp in ("top", "right", "left"): a2.spines[sp].set_visible(False)
    for xi, v in zip(x, g.t * 100):
        if not np.isnan(v): a2.annotate(f"{v:.0f}%", (xi, v), textcoords="offset points", xytext=(0, 8), ha="center", fontsize=8, color=TEAL, fontweight="bold")
    out["tend"] = png(fig)
    L = d[d.dec.notna()].groupby("linea").a_tiempo.mean().mul(100).sort_values()
    fig, ax = base(max(2.2, .3 * len(L) + .8)); ax.barh(L.index, L.values, color=[sem(v) for v in L.values], height=.62); ax.set_xlim(0, 112); ax.xaxis.set_visible(False)
    for i, v in enumerate(L.values): ax.text(v + 1.5, i, f"{v:.0f}%", va="center", fontsize=8, color=INK, fontweight="bold")
    out["linea"] = png(fig)
    D = d[d.estado == "Cerrada"].groupby("linea").cumpl.agg(lambda s: (s - 1).abs().mean() * 100).sort_values().tail(8)
    fig, ax = base(max(2.2, .3 * len(D) + .8)); ax.barh(D.index, D.values, color=WARN, height=.62); ax.set_xlim(0, max(D.max() * 1.15, 1)); ax.xaxis.set_visible(False)
    for i, v in enumerate(D.values): ax.text(v + D.max() * .02, i, f"{v:.1f}%", va="center", fontsize=8, color=INK, fontweight="bold")
    out["desv"] = png(fig)
    return out

def resumen(d, k):
    ab, cer = d[d.estado != "Cerrada"], d[d.estado == "Cerrada"]
    L = d[d.dec.notna()].groupby("linea").a_tiempo.agg(["mean", "size"]); L = L[L["size"] >= 5]
    D = cer.groupby("linea").cumpl.agg(lambda s: (s - 1).abs().mean() * 100).sort_values(ascending=False)
    ent = 100 * ab.entrega.dropna().mean() if len(ab.entrega.dropna()) else np.nan
    p = [f"En el período hay <b>{k['total']:,} órdenes de fabricación</b> y <b>{fmt(k['pct_cierre'], '%')}</b> ya está cerrado ({k['cerradas']:,}).",
         f"<b>Puntualidad.</b> El {fmt(k['pct_tiempo'], '%', 0)} de las OFs declaradas se declaró en su fecha de vencimiento o antes. Las que se retrasaron tardaron {fmt(k['atraso'], ' días')} más de lo previsto, en promedio."
         + (f" La línea con menor puntualidad es <b>{L['mean'].idxmin()}</b> ({L['mean'].min() * 100:.0f}%)." if len(L) else ""),
         f"<b>Tiempos.</b> Pasan en promedio {fmt(k['ciclo'], ' días')} desde que se crea una OF hasta que se declara su producción.",
         f"<b>Producción.</b> Se declararon {fmt(k['kg'], ' kg', 0)} ({fmt(k['kg_dia'], ' kg', 0)} por día de producción)."
         + (f" La línea con más kilos es <b>{d.groupby('linea').kg.sum().idxmax()}</b>." if d.kg.sum() > 0 else ""),
         f"<b>Cantidades.</b> Se produjo el {fmt(k['cumpl'], '%')} de lo planificado. La desviación media por OF es {fmt(k['desv'], '%')}, y {fmt(k['fuera'], '%', 0)} de las OFs cerradas quedó fuera de ±5%."
         + (f" La mayor desviación está en <b>{D.index[0]}</b> ({D.iloc[0]:.1f}%)." if len(D) and D.iloc[0] > 5 else ""),
         f"<b>Componentes.</b> Las OFs abiertas tienen entregado el {fmt(ent, '%', 0)} de sus componentes"
         + (f"; {int(ab.faltas.sum()):,} no pueden entregarse por falta de stock." if ab.faltas.sum() else ".")]
    if len(DP):
        q = kdesp(DP)
        p.append(f"<b>Despacho.</b> Se registraron {q['lineas']:,} líneas de traslado en {q['docs']:,} documentos. El {fmt(q['completas'], '%', 0)} se atendió completo (cumplimiento promedio {fmt(q['cumpl'], '%', 0)}) y {q['abiertos']:,} documentos siguen abiertos.")
    if d.sin_cierre.sum() or d.cierre_incons.sum():
        p.append(f"<b>Calidad de datos.</b> {int(d.sin_cierre.sum()):,} OFs cerradas no tienen fecha de cierre y {int(d.cierre_incons.sum()):,} la tienen anterior a la declaración; en ambos casos se usó la fecha de declaración.")
    return p

def correo(d, k, rango, modo):
    import base64
    imgs = graficos(d)
    src = (lambda n: "data:image/png;base64," + base64.b64encode(imgs[n]).decode()) if modo == "preview" else (lambda n: "cid:" + n)
    txt = "".join(f'<p style="margin:0 0 11px;line-height:1.55;font-size:14px;color:#33475B">{t}</p>' for t in resumen(d, k))
    def tile(v, l, c): return f'<td width="20%" style="padding:10px 10px;background:#F3F6F9;border-left:4px solid {c}"><div style="font-size:18px;font-weight:700;color:{INK}">{v}</div><div style="font-size:11px;color:#5B6B7B;margin-top:2px">{l}</div></td><td width="6"></td>'
    tiles = (tile(fmt(k["pct_cierre"], "%", 0), "OFs cerradas", color(k["pct_cierre"], 90, 70)) + tile(fmt(k["pct_tiempo"], "%", 0), "Declaradas a tiempo", color(k["pct_tiempo"], 90, 75))
             + tile(fmt(k["cumpl"], "%", 0), "Producido vs plan", color(100 - k["desv"], 95, 90)) + tile(fmt(k["kg"], "", 0), "Producción (kg)", TEAL) + tile(fmt(k["ciclo"], " d"), "Creación a declaración", TEAL))
    def bloque(t, s, n): return f'<div style="padding:18px 26px 0"><div style="font-size:15px;font-weight:700;color:{INK}">{t}</div><div style="font-size:12px;color:#5B6B7B;margin:2px 0 8px">{s}</div><img src="{src(n)}" width="548" style="width:100%;max-width:548px;height:auto;display:block" alt="{t}"></div>'
    html = f"""<div style="background:#EEF2F5;padding:18px 0"><div style="font-family:Arial,Helvetica,sans-serif;max-width:600px;margin:auto;background:#fff">
<div style="background:{INK};color:#fff;padding:22px 26px"><div style="font-size:21px;font-weight:700">Cierre de órdenes de fabricación</div><div style="opacity:.75;font-size:13px;margin-top:3px">{rango}</div></div>
<div style="padding:22px 26px 6px"><table width="100%" cellspacing="0" cellpadding="0"><tr>{tiles}</tr></table></div>
<div style="padding:16px 26px 0"><div style="font-size:15px;font-weight:700;color:{INK};margin-bottom:8px">Resumen</div>{txt}</div>
{bloque("Puntualidad en el tiempo", "Barras: OFs del día. Línea: % declaradas a tiempo. La línea punteada marca la meta de 90%.", "tend")}
{bloque("Puntualidad por línea", "Verde: 90% o más. Amarillo: entre 75% y 90%. Rojo: menos de 75%.", "linea")}
{bloque("Desviación de cantidades por línea", "Cuántos puntos porcentuales se aleja, en promedio, lo producido de lo planificado.", "desv")}
<div style="padding:24px 26px 28px"><a href="{app_url()}" style="background:{TEAL};color:#fff;padding:13px 26px;text-decoration:none;font-weight:700;border-radius:6px;display:inline-block">Abrir el dashboard</a></div></div></div>"""
    return html, imgs

def enviar(d, k, rango, asunto):
    from email.mime.image import MIMEImage
    s = st.secrets["smtp"]; html, imgs = correo(d, k, rango, "cid")
    m = MIMEMultipart("related"); m["Subject"], m["From"], m["To"] = asunto, s["user"], s["to"]
    alt = MIMEMultipart("alternative"); m.attach(alt); alt.attach(MIMEText(html, "html", "utf-8"))
    for n, b in imgs.items():
        im = MIMEImage(b, "png"); im.add_header("Content-ID", f"<{n}>"); im.add_header("Content-Disposition", "inline", filename=f"{n}.png"); m.attach(im)
    with smtplib.SMTP(s["host"], int(s.get("port", 587))) as srv:
        srv.starttls(context=ssl.create_default_context()); srv.login(s["user"], s["password"])
        srv.sendmail(s["user"], [x.strip() for x in s["to"].split(",")], m.as_string())

def destino():
    try: return st.secrets["smtp"]["to"]
    except Exception: return "asistenteproduccion01@mariaalmenara.pe"

def enviar_outlook(d, k, rango, asunto):
    import os, tempfile, pythoncom, win32com.client
    html, imgs = correo(d, k, rango, "cid")
    pythoncom.CoInitialize()
    try:
        m = win32com.client.Dispatch("Outlook.Application").CreateItem(0)
        m.To, m.Subject = destino(), asunto
        tmp = tempfile.mkdtemp()
        for n, b in imgs.items():
            p = os.path.join(tmp, n + ".png"); open(p, "wb").write(b)
            a = m.Attachments.Add(p)
            a.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", n)
            a.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x7FFE000B", True)
        m.HTMLBody = html
        m.Send()
    finally:
        pythoncom.CoUninitialize()

def eml_bytes(d, k, rango, asunto):
    from email.mime.image import MIMEImage
    html, imgs = correo(d, k, rango, "cid")
    m = MIMEMultipart("related"); m["Subject"], m["To"], m["X-Unsent"] = asunto, destino(), "1"
    alt = MIMEMultipart("alternative"); m.attach(alt); alt.attach(MIMEText(html, "html", "utf-8"))
    for n, b in imgs.items():
        im = MIMEImage(b, "png"); im.add_header("Content-ID", f"<{n}>"); im.add_header("Content-Disposition", "inline", filename=f"{n}.png"); m.attach(im)
    return m.as_bytes()

# ---------- fuente y filtros ----------
with st.sidebar:
    st.markdown("### Cierre de OFs")
    up = st.file_uploader("Excel con pestañas Sheet1 y consumo", type="xlsx")
src = up or (Path(__file__).parent / "data.xlsx")
if not up and not Path(src).exists():
    st.info("Sube el Excel en la barra lateral, o deja un archivo `data.xlsx` junto a `app.py`."); st.stop()
O, C, P = cargar(src)

with st.sidebar:
    r = st.date_input("Vencimiento entre", (O.ven.min().date(), O.ven.max().date()))
    lineas = st.multiselect("Línea de producción", sorted(O.linea.unique()))
    grupos = st.multiselect("Grupo de artículo", sorted(O.grupo.unique()))
    b2b = st.radio("B2B", ["Todos", "Si", "No"], horizontal=True)
    gran = st.radio("Ver por", ["Día", "Mes"], horizontal=True)
    st.selectbox("Tema de color", list(PALETAS), key="tema")
d = O.copy()
if len(r) == 2: d = d[(d.ven.dt.date >= r[0]) & (d.ven.dt.date <= r[1])]
if lineas: d = d[d.linea.isin(lineas)]
if grupos: d = d[d.grupo.isin(grupos)]
if b2b != "Todos": d = d[d.b2b == b2b]
if d.empty: st.warning("No hay OFs con esos filtros."); st.stop()
d = d.assign(per=d.ven.dt.normalize() if gran == "Día" else d.ven.dt.to_period("M").dt.to_timestamp())
k = kpis(d)
Dn = O.copy()
if lineas: Dn = Dn[Dn.linea.isin(lineas)]
if grupos: Dn = Dn[Dn.grupo.isin(grupos)]
if b2b != "Todos": Dn = Dn[Dn.b2b == b2b]
Dn = Dn.assign(per=Dn.ven.dt.normalize() if gran == "Día" else Dn.ven.dt.to_period("M").dt.to_timestamp())
d_all = d

def en_rango(key):
    lo, hi = Dn.ven.min().date(), Dn.ven.max().date()
    ini = (max(r[0], lo), min(r[1], hi)) if len(r) == 2 else (lo, hi)
    rg = st.date_input("Rango de fechas de esta sección (vencimiento)", ini, min_value=lo, max_value=hi, key=f"rg_{key}_{ini[0]}_{ini[1]}", format="DD/MM/YYYY")
    a_, b_ = (rg[0], rg[-1]) if isinstance(rg, (tuple, list)) and len(rg) else (rg, rg)
    x = Dn[(Dn.ven.dt.date >= a_) & (Dn.ven.dt.date <= b_)]
    if x.empty:
        st.warning("No hay OFs en ese rango; se muestra el período general."); return d_all
    return x
DP = filtrar_desp(P, r, [g for g in sorted(P.grupo.dropna().unique()) if g not in INSUMOS]) if not P.empty else P
rango = f"Vencimiento del {d.ven.min():%d/%m/%Y} al {d.ven.max():%d/%m/%Y}"

with st.sidebar:
    st.divider(); st.markdown("**Resumen por correo**")
    prev = st.toggle("Ver previa", True)
    metodo = st.radio("Enviar con", ["Outlook de esta PC", "SMTP (secrets.toml)"])
    asunto = f"Cierre de OFs · {rango}"
    if st.button("Enviar resumen al jefe", use_container_width=True):
        try:
            if metodo.startswith("Outlook"): enviar_outlook(d, k, rango, asunto)
            else: enviar(d, k, rango, asunto)
            st.success(f"Correo enviado a {destino()}")
        except Exception as e:
            st.error(f"No se pudo enviar. {type(e).__name__}: {e}")
    if st.button("Preparar archivo .eml", use_container_width=True):
        st.session_state["eml"] = eml_bytes(d, k, rango, asunto)
    if "eml" in st.session_state:
        st.download_button("Descargar correo (.eml)", st.session_state["eml"], "resumen_ofs.eml", "message/rfc822", use_container_width=True)

st.markdown(f'<div class="hero"><div><div class="eyebrow">SAP BUSINESS ONE · PRODUCCIÓN</div><div class="titulo">Cierre de órdenes de fabricación</div></div><div class="chips"><span>{rango}</span><span>{k["total"]:,} OFs</span><span>Referencia: vencimiento</span></div></div>', unsafe_allow_html=True)
cols = st.columns(5)
cols[0].markdown(card("OFs cerradas", fmt(k["pct_cierre"], "%"), f'{k["cerradas"]:,} de {k["total"]:,}', color(k["pct_cierre"], 90, 70)), unsafe_allow_html=True)
cols[1].markdown(card("Declaradas a tiempo", fmt(k["pct_tiempo"], "%"), f'Atraso medio de las tardías: {fmt(k["atraso"], " d")}', color(k["pct_tiempo"], 90, 75)), unsafe_allow_html=True)
cols[2].markdown(card("Producción", fmt(k["kg"], " kg", 0), f'Promedio: {fmt(k["kg_dia"], " kg", 0)} por día', TEAL), unsafe_allow_html=True)
cols[3].markdown(card("Creación → declaración", fmt(k["ciclo"], " días"), f'Declaración → cierre: {fmt(k["dias_cierre"], " d")}'), unsafe_allow_html=True)
cols[4].markdown(card("Producido vs planificado", fmt(k["cumpl"], "%"), f'Desviación media: {fmt(k["desv"], "%")} · {fmt(k["fuera"], "%", 0)} fuera de ±5%', color(100 - k["desv"], 95, 90)), unsafe_allow_html=True)
st.write("")

t1, t2, t3, t4, t5, t6 = st.tabs(["Tendencia", "Por línea", "Desviación", "Consumo", "Despacho", "Calidad de datos"])

with t1:
    g = d.groupby("per").agg(ofs=("of", "size"), tiempo=("a_tiempo", "mean"), cerr=("estado", lambda s: (s == "Cerrada").mean())).reset_index()
    a, b = st.columns([2.3, 1])
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    g["lab"] = g.per.dt.strftime("%d/%m" if gran == "Día" else "%b %Y")
    fig.add_bar(x=g.lab, y=g.ofs, name="OFs", marker_color=TINT)
    fig.add_scatter(x=g.lab, y=g.tiempo * 100, name="% a tiempo", mode="lines+markers", line=dict(color=TEAL, width=3), secondary_y=True)
    fig.add_scatter(x=g.lab, y=g.cerr * 100, name="% cerradas", mode="lines+markers", line=dict(color=WARN, width=3, dash="dot"), secondary_y=True)
    fig.update_yaxes(range=[0, 105], ticksuffix="%", secondary_y=True)
    fig.update_xaxes(type="category")
    a.plotly_chart(estilo(fig.update_layout(title=f"OFs, cierre y puntualidad por {gran.lower()}"), 400), use_container_width=True)
    ga = gauge(k["pct_tiempo"], "Declaradas a tiempo")
    b.plotly_chart(estilo(ga, 400), use_container_width=True)

    a, b = st.columns([2.3, 1])
    kd = d[d.dec.notna()].assign(p=lambda x: x.dec.dt.normalize() if gran == "Día" else x.dec.dt.to_period("M").dt.to_timestamp())
    kg_p = kd.groupby("p").kg.sum().reset_index(); kg_p["lab"] = kg_p.p.dt.strftime("%d/%m" if gran == "Día" else "%b %Y")
    f = px.bar(kg_p, x="lab", y="kg", text_auto=",.0f", title=f"Producción declarada (kg) por {gran.lower()}", color_discrete_sequence=[TEAL], labels={"lab": "", "kg": ""})
    a.plotly_chart(estilo(f.update_xaxes(type="category"), 360), use_container_width=True)
    kl = d.groupby("linea").kg.sum().sort_values().tail(10).reset_index()
    b.plotly_chart(estilo(px.bar(kl, x="kg", y="linea", orientation="h", text_auto=",.0f", title="Kilos por línea (top 10)", color_discrete_sequence=[TEAL], labels={"kg": "", "linea": ""}), 360), use_container_width=True)

with t2:
    d = en_rango("t2")
    L = d.groupby("linea").agg(ofs=("of", "size"), tiempo=("a_tiempo", "mean"), cumpl=("cumpl", "mean"), ciclo=("ciclo", "mean"), cerr=("estado", lambda s: (s == "Cerrada").mean()), kg=("kg", "sum")).reset_index()
    a, b = st.columns(2)
    f1 = px.bar(L.sort_values("tiempo"), x=L.tiempo.mul(100).rename("tiempo"), y="linea", orientation="h", color=L.tiempo.mul(100).rename("tiempo"),
        color_continuous_scale=[BAD, WARN, OK], range_color=[60, 100], title="% declaradas a tiempo por línea", labels={"x": "", "linea": ""})
    a.plotly_chart(estilo(f1.update_layout(coloraxis_showscale=False), 420), use_container_width=True)
    pv = d.pivot_table(index="linea", columns=d.ven.dt.normalize(), values="a_tiempo", aggfunc="mean") * 100
    pv.columns = [c.strftime("%d/%m") for c in pv.columns]
    f2 = px.imshow(pv, color_continuous_scale=[BAD, WARN, OK], zmin=50, zmax=100, aspect="auto", title="% a tiempo: línea × día", text_auto=".0f")
    b.plotly_chart(estilo(f2.update_layout(coloraxis_showscale=False), 420), use_container_width=True)
    st.dataframe(L.rename(columns={"linea": "Línea", "ofs": "OFs", "tiempo": "% a tiempo", "cumpl": "Producido/plan", "ciclo": "Días creación→decl.", "cerr": "% cerradas", "kg": "Producción (kg)"})
        .style.format({"Producción (kg)": "{:,.0f}", "% a tiempo": "{:.1%}", "Producido/plan": "{:.1%}", "Días creación→decl.": "{:.1f}", "% cerradas": "{:.1%}"}), use_container_width=True, hide_index=True)

d = d_all

with t3:
    d = en_rango("t3")
    cer = d[d.estado == "Cerrada"].dropna(subset=["cumpl"])
    a, b = st.columns([1.2, 1])
    f = px.histogram(cer, x=cer.cumpl * 100, nbins=40, title="Distribución de producido vs planificado (%)", labels={"x": "% producido / planificado"}, color_discrete_sequence=[TEAL])
    f.add_vline(x=100, line_dash="dash", line_color=INK)
    a.plotly_chart(estilo(f, 380), use_container_width=True)
    dl = cer.groupby("linea").agg(desv=("cumpl", lambda s: (s - 1).abs().mean() * 100)).reset_index().sort_values("desv")
    b.plotly_chart(estilo(px.bar(dl, x="desv", y="linea", orientation="h", title="Desviación media por línea (%)", color_discrete_sequence=[WARN], labels={"desv": "", "linea": ""}), 380), use_container_width=True)
    cer = cer.assign(dif=(cer.cumpl - 1), kg_dif=(cer.kg * (1 - cer.plan / cer.comp.replace(0, np.nan))).fillna(0), fuera=((cer.cumpl - 1).abs() > .05))
    it = cer.groupby(["item", "linea"]).agg(ofs=("of", "size"), fuera=("fuera", "sum"), desv=("dif", "mean"), kg=("kg_dif", "sum")).reset_index()
    it = it[it.fuera > 0].assign(a=lambda x: x.kg.abs()).sort_values(["fuera", "a"], ascending=False).drop(columns="a").head(20)
    st.markdown("**Ítems con más OFs fuera de ±5%**")
    st.caption("Ordenados por cantidad de OFs fuera de tolerancia, para detectar desviaciones repetidas. Diferencia = producido − planificado, convertida a kilos para poder sumar ítems con distinta unidad. Positivo = sobreproducción.")
    st.dataframe(it.rename(columns={"item": "Ítem", "linea": "Línea", "ofs": "OFs cerradas", "fuera": "OFs fuera de ±5%", "desv": "Desviación media", "kg": "Diferencia total (kg)"})
        .style.format({"Desviación media": "{:+.1%}", "Diferencia total (kg)": "{:+,.1f}"}), use_container_width=True, hide_index=True)

d = d_all

with t4:
    d = en_rango("t4")
    ab = d[d.estado != "Cerrada"]
    a, b = st.columns([1, 1.5])
    e = ab.estado.value_counts().reset_index()
    a.plotly_chart(estilo(px.pie(e, names="estado", values="count", hole=.55, title="OFs abiertas por estado de entrega (EC)", color_discrete_sequence=[TEAL, WARN, BAD, "#9AA9B8"]), 380), use_container_width=True)
    el = ab.groupby("linea").agg(entrega=("entrega", "mean")).reset_index().sort_values("entrega")
    b.plotly_chart(estilo(px.bar(el, x=el.entrega * 100, y="linea", orientation="h", title="Componentes entregados en OFs abiertas (%)", color_discrete_sequence=[TEAL], labels={"x": "", "linea": ""}), 380), use_container_width=True)
    fa = C[C.of.isin(ab.of) & (C.ent < C.req)].assign(pendiente=lambda x: x.req - x.ent)
    st.markdown(f"**Componentes pendientes de entrega: {len(fa):,} líneas en {fa.of.nunique():,} OFs; {int(fa.falta_stock.sum()):,} sin stock suficiente**")
    st.dataframe(fa.sort_values(["falta_stock", "pendiente"], ascending=False)[["of", "material", "req", "ent", "pendiente", "stock", "falta_stock"]]
        .rename(columns={"of": "OF", "material": "Material", "req": "Requerida", "ent": "Entregada", "pendiente": "Pendiente", "stock": "Stock", "falta_stock": "Sin stock"}),
        use_container_width=True, hide_index=True)

d = d_all

with t5:
    if P.empty:
        st.info("El Excel no trae la pestaña despacho.")
    else:
        f1, f2, f3, f4, f5 = st.columns([1.3, 1, 1, 1, 1])
        campo = f5.selectbox("Filtrar fecha por", ["Transferencia", "Vencimiento", "Contabilización"])
        col = {"Transferencia": "ftr", "Vencimiento": "ven", "Contabilización": "fcont"}[campo]
        fmin, fmax = P[col].min().date(), P[col].max().date()
        rg = f1.date_input("Fecha", (fmin, fmax), min_value=fmin, max_value=fmax, key=f"fd_{col}", format="DD/MM/YYYY")
        a_, b_ = (rg[0], rg[-1]) if isinstance(rg, (tuple, list)) and len(rg) else (rg, rg)
        osel = f2.multiselect("Almacén origen", sorted(P.origen.unique()))
        dsel = f3.multiselect("Almacén destino", sorted(P.destino.unique()))
        nsel = f4.multiselect("Negocio", sorted(P.negocio.unique()))
        busca = st.text_input("Buscar producto por código o nombre", placeholder="Ej.: V1010136 o torta chocolate (varias palabras a la vez)")
        solo = st.checkbox("Solo producto terminado (excluir insumos y empaque)")
        x = P[(P[col].dt.date >= a_) & (P[col].dt.date <= b_)]
        if osel: x = x[x.origen.isin(osel)]
        if dsel: x = x[x.destino.isin(dsel)]
        if nsel: x = x[x.negocio.isin(nsel)]
        if busca.strip():
            import unicodedata
            sa = lambda v: unicodedata.normalize("NFKD", str(v)).encode("ascii", "ignore").decode().upper()
            txt = (x["Número de artículo"].astype(str) + " " + x.art.astype(str)).map(sa)
            for t_ in sa(busca).split(): x = x[txt.loc[x.index].str.contains(t_, regex=False)]
        if solo: x = x[~x.grupo.isin(INSUMOS)]
        if x.empty: st.warning("No hay despachos con esos filtros.")
        else:
            kp = kdesp(x); cc = st.columns(4)
            cc[0].markdown(card("Documentos", f'{kp["docs"]:,}', f'{kp["abiertos"]:,} abiertos'), unsafe_allow_html=True)
            cc[1].markdown(card("Líneas", f'{kp["lineas"]:,}', f'{kp["pend_lin"]:,} con pendiente'), unsafe_allow_html=True)
            cc[2].markdown(card("Cumplimiento de atención", fmt(kp["cumpl"], "%"), "Atendido vs solicitado, por línea", color(kp["cumpl"], 95, 85)), unsafe_allow_html=True)
            cc[3].markdown(card("Despachado a tiempo", fmt(kp["a_tiempo"], "%"), "Transferido en la fecha requerida o antes", color(kp["a_tiempo"], 90, 75)), unsafe_allow_html=True)
            one = lambda s_: s_.iloc[0] if s_.nunique() == 1 else "varios"
            x = x.assign(est=np.where(x.status == "O", "Abierto", "Cerrado"), pct=np.where(x.cant > 0, np.minimum(x.aten / x.cant.replace(0, np.nan), 1), np.nan))
            D = x.groupby("doc").agg(fecha=(col, "min"), origen=("origen", one), destino=("destino", one), est=("est", one), tr=("NumeroTransferencia", "first"),
                lineas=("cant", "size"), pend=("completa", lambda s_: int((~s_).sum())), pct=("pct", "mean"), neg=("negocio", lambda s_: ", ".join(sorted(s_.unique())))).reset_index().sort_values(["fecha", "doc"])
            D["fecha"], D["tr"], D["doc"] = D.fecha.dt.strftime("%d/%m/%Y"), D.tr.map(lambda v: "" if pd.isna(v) else str(int(v))), D.doc.astype(str)
            st.markdown(f"### Entregas por documento ({len(D):,})")
            Dv = D.rename(columns={"doc": "Documento", "fecha": "Fecha", "origen": "Origen", "destino": "Destino", "est": "Estado", "tr": "N° transferencia", "lineas": "Líneas", "pend": "Líneas pendientes", "pct": "% atendido", "neg": "Negocio"})
            st.dataframe(Dv.style.format({"% atendido": "{:.0%}"}), use_container_width=True, hide_index=True)
            st.download_button("Descargar documentos (CSV)", Dv.to_csv(index=False).encode("utf-8-sig"), "despacho_por_documento.csv", "text/csv")
            sel = st.selectbox("Ver las líneas de un documento", ["Todos los documentos"] + D.doc.tolist())
            Lx = x if sel.startswith("Todos") else x[x.doc.astype(str) == sel]
            Lx = Lx.assign(doc=Lx.doc.astype(str), pend=(Lx.cant - Lx.aten).clip(lower=0)).sort_values(["doc"])
            Lt = Lx[["doc", "origen", "destino", "Número de artículo", "art", "um", "cant", "aten", "pend", "pct", "negocio"]].rename(columns={"doc": "Documento", "origen": "Origen", "destino": "Destino",
                "Número de artículo": "Código", "art": "Artículo", "um": "Unidad", "cant": "Solicitado", "aten": "Atendido", "pend": "Pendiente", "pct": "% atendido", "negocio": "Negocio"})
            st.dataframe(Lt.style.format({"Solicitado": "{:,.2f}", "Atendido": "{:,.2f}", "Pendiente": "{:,.2f}", "% atendido": "{:.0%}"}), use_container_width=True, hide_index=True)
            R = x.groupby(["Número de artículo", "art", "um", "negocio"]).agg(docs=("doc", "nunique"), sol=("cant", "sum")).reset_index().sort_values("sol", ascending=False)
            Rv = R.rename(columns={"Número de artículo": "Código", "art": "Artículo", "um": "Unidad", "docs": "Documentos", "sol": "Solicitado", "negocio": "Negocio"})[["Código", "Artículo", "Unidad", "Documentos", "Solicitado", "Negocio"]]
            st.markdown(f"### Resumen por producto ({len(Rv):,})")
            st.dataframe(Rv.style.format({"Solicitado": "{:,.2f}"}), use_container_width=True, hide_index=True)
            st.download_button("Descargar resumen por producto (CSV)", Rv.to_csv(index=False).encode("utf-8-sig"), "despacho_por_producto.csv", "text/csv")

with t6:
    sc, ci = d[d.sin_cierre], d[d.cierre_incons]
    a, b = st.columns(2)
    a.markdown(card("Cerradas sin fecha de cierre", f"{len(sc):,}", "Se usó la fecha de declaración", WARN), unsafe_allow_html=True)
    b.markdown(card("Cierre anterior a la declaración", f"{len(ci):,}", "Se usó la fecha de declaración y se excluyen del promedio de cierre", BAD), unsafe_allow_html=True)
    st.write("")
    st.dataframe(pd.concat([sc.assign(problema="Sin fecha de cierre"), ci.assign(problema="Cierre antes de declarar")])
        [["problema", "of", "item", "linea", "dec", "cie"]].rename(columns={"of": "OF", "item": "Ítem", "linea": "Línea", "dec": "Declaración", "cie": "Cierre"}),
        use_container_width=True, hide_index=True)

if prev:
    with st.expander("Previa del correo al jefe"):
        components.html(correo(d, k, rango, "preview")[0], height=1250, scrolling=True)
