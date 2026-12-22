import base64
import json
from pathlib import Path
import re
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="ARKIVI 70-VJETOR", layout="wide")

EXCEL_FILE = "maturantet_70_vjetori.xlsx"
BASE_DIR = Path(__file__).resolve().parent


def gjej_excel_path(base_dir: Path, emri_preferuar: str):
    kandidati_direkt = base_dir / emri_preferuar
    if kandidati_direkt.exists() and kandidati_direkt.is_file():
        return kandidati_direkt

    norm_preferuar = emri_preferuar.lower().replace(" ", "")
    for f in sorted(base_dir.glob("*.xlsx")):
        if f.name.startswith("~$"):
            continue
        norm_f = f.name.lower().replace(" ", "")
        if norm_f == norm_preferuar or "maturantet_70_vjetori" in norm_f:
            return f
    return None


def gjej_foto_fillimi(emri: str):
    for p in [
        BASE_DIR / emri,
        BASE_DIR / "faqet_fillimi" / emri,
        BASE_DIR / "faqet_e_fillimit" / emri,
    ]:
        if p.exists() and p.is_file():
            return p
    return None


def foto_ne_base64(shtegu: Path) -> str:
    b64 = base64.b64encode(shtegu.read_bytes()).decode("ascii")
    prapashtesa = shtegu.suffix.lower().lstrip(".")
    if prapashtesa == "jpg":
        prapashtesa = "jpeg"
    return f"data:image/{prapashtesa};base64,{b64}"


def ngarko_te_dhenat(path_str: str) -> pd.DataFrame:
    df = pd.read_excel(path_str, sheet_name=0)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all").copy()
    for col in [
        "emri_mbiemri",
        "roli",
        "statusi",
        "faqja",
        "biografia",
        "skedari_faqes",
    ]:
        if col not in df.columns:
            df[col] = ""
        df[col] = df[col].fillna("").astype(str).str.strip()
    df["faqja"] = df["faqja"].str.replace(r"\.0$", "", regex=True)
    df = df[df["emri_mbiemri"] != ""].copy()
    df["emri_mbiemri"] = df["emri_mbiemri"].str.upper()
    return df.reset_index(drop=True)


def percakto_grupin(row: pd.Series) -> str:
    skedari = row["skedari_faqes"].lower().replace("\\", "/")
    roli = row["roli"].lower()
    if (
        skedari.startswith(("faqet_fillimi/", "faqet_e_fillimit/"))
        or "hyrëse" in roli
        or "hyrje" in roli
    ):
        return "FAQET E FILLIMIT"
    if "fundi_takimet/" in skedari:
        return "JETA SHKOLLORE"
    if (
        skedari.startswith(("biografite/", "biografia/"))
        or "biografi" in skedari
        or any(k in roli for k in ["kujdestar", "maturant", "ndarëse"])
    ):
        return "BIOGRAFITË"
    return "JETA SHKOLLORE"


def normalizo_tekst(s: str) -> str:
    s = str(s or "").lower()
    return (
        s.replace("ë", "e")
        .replace("ç", "c")
        .replace("é", "e")
        .replace("á", "a")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
    )


def perputhet_me_kerkimin(row: pd.Series, kerkimi: str) -> bool:
    if not kerkimi:
        return True
    kerkimi_norm = normalizo_tekst(kerkimi)
    if kerkimi_norm.isdigit():
        nr = int(kerkimi_norm)
        if nr in [int(x) for x in re.findall(r"\b\d+\b", row["faqja"])]:
            return True
        for a, b in re.findall(r"(\d+)\s*[-–—]\s*(\d+)", row["faqja"]):
            if int(a) <= nr <= int(b):
                return True
        return bool(
            re.search(rf"(?:faqja_0*{nr}|_{nr})\b", row["skedari_faqes"].lower())
        )
    teksti = normalizo_tekst(" ".join(str(v) for v in row.values))
    return all(token in teksti for token in kerkimi_norm.split())


def indekso_skedaret_lokale(base_dir: Path) -> dict:
    indeksi_rel = {}
    indeksi_emer = {}
    prapashtesa_lejuara = {".jpg", ".jpeg", ".png", ".webp"}
    for f in base_dir.rglob("*"):
        if not f.is_file():
            continue
        if f.suffix.lower() not in prapashtesa_lejuara:
            continue
        rel = f.relative_to(base_dir).as_posix().lower()
        indeksi_rel[rel] = f
        indeksi_emer.setdefault(f.name.lower(), []).append(f)
    return {"rel": indeksi_rel, "emer": indeksi_emer}


@st.cache_data(show_spinner=False)
def ngarko_indeksin_e_fotove(base_dir_str: str) -> dict:
    return indekso_skedaret_lokale(Path(base_dir_str))


def gjej_skedarin_real(shteg: str, indeksi: dict):
    p = shteg.strip().replace("\\", "/").lstrip("./")
    if not p:
        return None

    variante = [p]
    for a, b in [
        ("biografite/", "biografia/"),
        ("biografia/", "biografite/"),
        ("faqet_fillimi/", "faqet_e_fillimit/"),
        ("faqet_e_fillimit/", "faqet_fillimi/"),
        ("jeta_shkollore/", "jeta-shkollore/"),
        ("jeta-shkollore/", "jeta_shkollore/"),
    ]:
        if p.startswith(a):
            variante.append(b + p[len(a) :])

    kandidatet = []
    for v in variante:
        kandidatet.append(v)
        po = Path(v)
        if po.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp"}:
            kandidatet.extend([
                str(po.with_suffix(".jpg")),
                str(po.with_suffix(".jpeg")),
                str(po.with_suffix(".png")),
                str(po.with_suffix(".webp")),
            ])

    for k in kandidatet:
        f = BASE_DIR.joinpath(*k.split("/"))
        if f.exists() and f.is_file():
            return f

    for k in kandidatet:
        kl = k.lower()
        if kl in indeksi["rel"]:
            return indeksi["rel"][kl]

    emri_baze = Path(p).name.lower()
    if emri_baze in indeksi["emer"]:
        pjeset = [x for x in Path(p).parts[:-1] if x]
        for kandidate in indeksi["emer"][emri_baze]:
            rel_k = kandidate.relative_to(BASE_DIR).as_posix().lower()
            if any(seg.lower() in rel_k for seg in pjeset):
                return kandidate
        return indeksi["emer"][emri_baze][0]

    return None


def gjej_fotot(kolona: str, indeksi: dict) -> tuple:
    if not kolona:
        return [], []
    te_gjetura = []
    te_munguara = []
    for s in re.split(r"[,;]+", kolona):
        emer = s.strip()
        if not emer:
            continue
        f = gjej_skedarin_real(emer, indeksi)
        if f is not None:
            te_gjetura.append(f)
        else:
            te_munguara.append(emer)
    return te_gjetura, te_munguara


def nderto_html_foto(
    src_aktuale: str,
    galeria_json: str,
    idx_fletes: int,
    key_unik: str,
    shigjetat_html: str,
    kontrollet_zoom: str,
) -> str:
    html = """<!DOCTYPE html><html><head><style>
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { background: transparent !important; display: flex; justify-content: center; align-items: center; width: 100%; height: 100%; overflow: hidden; font-family: sans-serif; }
.foto-normale { max-width: 100%; max-height: 100%; width: auto; height: auto; object-fit: contain; cursor: zoom-in; border-radius: 6px; box-shadow: 0 6px 20px rgba(28, 25, 23, 0.16); }
.mbulese-plote { display: none; position: fixed; inset: 0; z-index: 999999; background: rgba(20, 17, 15, 0.95); justify-content: center; align-items: center; overflow: hidden; user-select: none; }
.mbulese-plote.aktive { display: flex; }
.foto-plote { max-width: 92vw; max-height: 90vh; width: auto; height: auto; object-fit: contain; border-radius: 6px; transform-origin: center center; cursor: grab; }
.zoom-kontrolle { position: fixed; top: 14px; left: 50%; transform: translateX(-50%); display: flex; align-items: center; gap: 8px; padding: 6px 12px; background: rgba(28, 25, 23, 0.92); border: 1.5px solid rgba(253, 230, 138, 0.6); border-radius: 12px; z-index: 1000001; }
.btn-zoom { background: #925606; color: #ffffff; border: 1px solid #fde68a; border-radius: 8px; min-width: 40px; height: 36px; padding: 0 10px; font-size: 1.2rem; font-weight: 800; cursor: pointer; }
.btn-reset { font-size: 0.92rem; }
.btn-mbyll { background: #7f1d1d; margin-left: 6px; }
.zoom-vl { color: #fef3c7; font-weight: 700; font-size: 1rem; min-width: 52px; text-align: center; }
.nav-zm { position: fixed; top: 50%; transform: translateY(-50%); width: 52px; height: 64px; border-radius: 10px; border: 1.5px solid rgba(253, 230, 138, 0.65); background: rgba(120, 53, 15, 0.85); color: #ffffff; font-size: 2rem; font-weight: 800; cursor: pointer; z-index: 1000000; }
.nav-zm.majtas { left: 18px; }
.nav-zm.djathtas { right: 18px; }
.tregues-zm { position: fixed; bottom: 14px; left: 50%; transform: translateX(-50%); padding: 6px 14px; background: rgba(28, 25, 23, 0.85); color: #faf7f2; border-radius: 20px; font-size: 0.95rem; font-weight: 600; z-index: 1000000; pointer-events: none; }
</style></head><body>
<img id="img_norm___KEY__" src="__SRC__" alt="FLETA" class="foto-normale" onclick="hapPlote()" />
<div id="mbulesa___KEY__" class="mbulese-plote" onclick="mbyllPlote(event)">
__ZOOM__
<img id="img_plote___KEY__" src="__SRC__" alt="FLETA E ZMADHUAR" class="foto-plote" onclick="event.stopPropagation()" />
__SHIGJETAT__
</div>
<script>
(function(){
const galeria = __GALERIA__;
let idxAkt = __IDX_FLETES__;
let shkalla = 1, posX = 0, posY = 0, dukeTerhequr = false, startX = 0, startY = 0;
const mbulesa = document.getElementById("mbulesa___KEY__");
const imgPlote = document.getElementById("img_plote___KEY__");
const tregues = document.getElementById("tregues_zm___KEY__");
const zoomVl = document.getElementById("zoom_vlera___KEY__");
function rif(){ imgPlote.style.transform = 'translate(' + posX + 'px,' + posY + 'px) scale(' + shkalla + ')'; if(zoomVl) zoomVl.textContent = Math.round(shkalla*100) + '%'; }
window.rivendosZoom = function(ev){ if(ev) ev.stopPropagation(); shkalla=1; posX=0; posY=0; rif(); };
window.ndryshoZoom = function(ev,h){ if(ev) ev.stopPropagation(); shkalla=Math.min(3.5,Math.max(1,shkalla+h)); if(shkalla===1){posX=0;posY=0;} rif(); };
imgPlote.addEventListener('dblclick', function(ev){ ev.stopPropagation(); shkalla=(shkalla===1)?2:1; if(shkalla===1){posX=0;posY=0;} rif(); });
imgPlote.addEventListener('wheel', function(ev){ ev.preventDefault(); ev.stopPropagation(); window.ndryshoZoom(ev, ev.deltaY<0?0.25:-0.25); }, {passive:false});
imgPlote.addEventListener('mousedown', function(ev){ if(shkalla<=1) return; ev.preventDefault(); dukeTerhequr=true; startX=ev.clientX-posX; startY=ev.clientY-posY; });
window.addEventListener('mousemove', function(ev){ if(!dukeTerhequr) return; posX=ev.clientX-startX; posY=ev.clientY-startY; rif(); });
window.addEventListener('mouseup', function(){ dukeTerhequr=false; });
function vendos(){ if(!galeria.length) return; const it=galeria[idxAkt]; imgPlote.src=it.src; if(tregues) tregues.textContent=it.label; window.rivendosZoom(); }
window.levizZm = function(ev,h){ if(ev) ev.stopPropagation(); if(!galeria.length) return; idxAkt=(idxAkt+h+galeria.length)%galeria.length; vendos(); };
window.hapPlote = function(){ idxAkt=__IDX_FLETES__; vendos(); mbulesa.classList.add('aktive'); try{ const pDiv=window.frameElement.parentElement; pDiv.style.position='fixed'; pDiv.style.inset='0'; pDiv.style.width='100vw'; pDiv.style.height='100vh'; pDiv.style.zIndex='999999'; window.frameElement.style.position='fixed'; window.frameElement.style.inset='0'; window.frameElement.style.width='100vw'; window.frameElement.style.height='100vh'; window.frameElement.style.zIndex='999999'; }catch(e){} };
window.mbyllPloteForcuar = function(ev){ if(ev) ev.stopPropagation(); mbulesa.classList.remove('aktive'); window.rivendosZoom(); try{ const pDiv=window.frameElement.parentElement; pDiv.style.position=''; pDiv.style.inset=''; pDiv.style.width=''; pDiv.style.height=''; pDiv.style.zIndex=''; window.frameElement.style.position=''; window.frameElement.style.inset=''; window.frameElement.style.width='100%'; window.frameElement.style.height='560px'; window.frameElement.style.zIndex=''; }catch(e){} };
window.mbyllPlote = function(ev){ if(ev && ev.target!==mbulesa) return; window.mbyllPloteForcuar(ev); };
document.addEventListener('keydown', function(ev){ if(!mbulesa.classList.contains('aktive')) return; if(ev.key==='Escape') window.mbyllPloteForcuar(ev); else if(ev.key==='ArrowLeft') window.levizZm(ev,-1); else if(ev.key==='ArrowRight') window.levizZm(ev,1); else if(ev.key==='+'||ev.key==='=') window.ndryshoZoom(ev,0.35); else if(ev.key==='-') window.ndryshoZoom(ev,-0.35); });
})();
</script></body></html>"""
    return (
        html.replace("__KEY__", str(key_unik))
        .replace("__SRC__", src_aktuale)
        .replace("__ZOOM__", kontrollet_zoom)
        .replace("__SHIGJETAT__", shigjetat_html)
        .replace("__GALERIA__", galeria_json)
        .replace("__IDX_FLETES__", str(int(idx_fletes)))
    )


def shfaq_foto_me_klikim(fotot_lista: list, idx_fletes: int, key_unik: str) -> None:
    fp_aktuale = fotot_lista[idx_fletes]
    src_aktuale = foto_ne_base64(fp_aktuale)
    nr_fletesh = len(fotot_lista)
    ka_shume = nr_fletesh > 1

    galeria_json = json.dumps([
        {"src": foto_ne_base64(p), "label": f"FLETA {i + 1} NGA {nr_fletesh}"}
        for i, p in enumerate(fotot_lista)
    ])

    tregues_html = (
        f'<div id="tregues_zm_{key_unik}" class="tregues-zm">'
        f"FLETA {idx_fletes + 1} NGA {nr_fletesh}</div>"
    )
    if ka_shume:
        btn_majtas = (
            '<button type="button" class="nav-zm majtas" '
            'onclick="levizZm(event, -1)">&lt;</button>'
        )
        btn_djathtas = (
            '<button type="button" class="nav-zm djathtas" '
            'onclick="levizZm(event, 1)">&gt;</button>'
        )
        shigjetat_html = btn_majtas + btn_djathtas + tregues_html
    else:
        shigjetat_html = tregues_html

    kontrollet_zoom = (
        '<div class="zoom-kontrolle" onclick="event.stopPropagation()">'
        '<button type="button" class="btn-zoom" '
        'onclick="ndryshoZoom(event, -0.35)">-</button>'
        f'<span id="zoom_vlera_{key_unik}" class="zoom-vl">100%</span>'
        '<button type="button" class="btn-zoom" '
        'onclick="ndryshoZoom(event, 0.35)">+</button>'
        '<button type="button" class="btn-zoom btn-reset" '
        'onclick="rivendosZoom(event)">100%</button>'
        '<button type="button" class="btn-zoom btn-mbyll" '
        'onclick="mbyllPloteForcuar(event)">X</button>'
        "</div>"
    )

    html_dokumenti = nderto_html_foto(
        src_aktuale,
        galeria_json,
        idx_fletes,
        key_unik,
        shigjetat_html,
        kontrollet_zoom,
    )
    components.html(html_dokumenti, height=560, scrolling=False)


def zgjedh_grupin(grupi_emer: str) -> None:
    st.session_state["grupi_aktiv"] = grupi_emer
    st.session_state["hyrja_aktive"] = None
    st.session_state["indeksi_fletes"] = 0
    st.session_state["shfaq_listen"] = True


def zgjedh_hyrien(idx_val: int) -> None:
    st.session_state["hyrja_aktive"] = idx_val
    st.session_state["indeksi_fletes"] = 0
    st.session_state["shfaq_listen"] = True


def kthehu_ne_fillim() -> None:
    st.session_state["hyrja_aktive"] = None
    st.session_state["indeksi_fletes"] = 0
    st.session_state["shfaq_listen"] = False
    st.session_state["kerkimi_tekst"] = ""


def fleta_para(nr_fletesh: int) -> None:
    st.session_state["indeksi_fletes"] = (int(st.session_state["indeksi_fletes"]) + 1) % nr_fletesh


def fleta_mbrapa(nr_fletesh: int) -> None:
    st.session_state["indeksi_fletes"] = (int(st.session_state["indeksi_fletes"]) - 1) % nr_fletesh


STILI_FAQES = """
<style>
* { box-sizing: border-box !important; }
header,
header[data-testid='stHeader'],
#MainMenu,
footer:not(.fundfaqe-autore),
[data-testid='stToolbar'],
[data-testid='stStatusWidget'],
[data-testid='stDecoration'],
.stAppDeployButton,
.viewerBadge_container__1QSob,
.styles_viewerBadge__CvC9N {
    display: none !important;
    visibility: hidden !important;
    height: 0 !important;
}
html, body, .stApp {
    max-width: 100vw !important;
    background: linear-gradient(180deg, #faf7f2 0%, #f4efe6 100%) !important;
    color: #1c1917 !important;
}
[data-testid='stSidebar'] {
    background-color: #f2ece1 !important;
    border-right: 1.5px solid #d6c7b2 !important;
}
.block-container {
    max-width: 100% !important;
    width: 100% !important;
    margin: 0 auto !important;
    padding: 0.25rem 0.9rem 1.4rem 0.9rem !important;
}
.titulli-box {
    text-align: center;
    text-transform: uppercase;
    border-bottom: 1px solid rgba(124, 45, 18, 0.22);
    padding-bottom: 0.15rem;
    margin-bottom: 0.25rem;
    width: 100%;
}
.titulli-r1 {
    font-size: clamp(1.25rem, 1.8vw, 1.55rem);
    font-weight: 700;
    color: #6b240e;
    line-height: 1.15;
}
.titulli-r2 {
    font-size: clamp(0.95rem, 1.2vw, 1.12rem);
    font-weight: 700;
    letter-spacing: 0.12em;
    color: #44403c;
    line-height: 1.15;
}
.kopertina-rresht-unik {
    display: flex;
    flex-direction: row;
    align-items: center;
    justify-content: flex-start;
    gap: 1.6rem;
    width: 100%;
    margin: 0.25rem auto 0.45rem auto;
}
.kopertina-img-vet {
    flex: 0 0 auto;
    width: auto;
    max-width: 64vw;
    max-height: 82vh;
    height: auto;
    object-fit: contain;
    border-radius: 9px;
    box-shadow: 0 8px 22px rgba(28, 25, 23, 0.16);
    display: block;
}
.pershkrimi-anash-vet {
    flex: 1 1 auto;
    font-size: 1.38rem !important;
    line-height: 1.55 !important;
    color: #292524;
    padding: 0.2rem 0.6rem;
    text-align: left;
}
.titull-grupi-fiks {
    font-size: 1.35rem !important;
    font-weight: 700;
    color: #6b240e;
    margin-bottom: 0.3rem;
    padding-bottom: 0.2rem;
    border-bottom: 1.5px solid rgba(161, 98, 7, 0.35);
    text-align: left;
}
[data-testid='stVerticalBlockBorderWrapper'] {
    background-color: rgba(255, 253, 249, 0.94) !important;
    border: 1.5px solid #d6c7b2 !important;
    border-radius: 10px !important;
    padding: 0.35rem 0.65rem 0.35rem 0.65rem !important;
}
.treagues-fleteje {
    display: block;
    width: 100%;
    text-align: center !important;
    font-size: 1.12rem !important;
    font-weight: 700;
    color: #44403c;
    margin: 0 0 0.2rem 0;
}
.kopertina-mbrapme-bllok {
    max-width: 720px;
    margin: 1.4rem auto 1rem auto;
    text-align: center;
}
.kopertina-mbrapme-titull {
    font-size: 1.2rem;
    font-weight: 700;
    color: #6b240e;
    margin-bottom: 0.6rem;
    text-transform: uppercase;
}
.kopertina-mbrapme-img {
    max-width: 100%;
    max-height: 75vh;
    width: auto;
    height: auto;
    object-fit: contain;
    border-radius: 9px;
    box-shadow: 0 8px 22px rgba(28, 25, 23, 0.16);
    display: inline-block;
}
.fundfaqe-autore {
    display: block !important;
    visibility: visible !important;
    height: auto !important;
    margin-top: 1.2rem;
    background: linear-gradient(180deg, #f7f2e8 0%, #efe8da 100%);
    padding: 0.55rem 1.2rem;
    border-top: 1.5px solid rgba(124, 45, 18, 0.3);
    border-radius: 8px;
    text-align: center;
    width: 100%;
    font-size: 1.12rem !important;
    font-weight: 700;
    letter-spacing: 0.02em;
    color: #3b2f26;
}
button[kind='secondary'] {
    border: 1px solid #78350f !important;
    background: linear-gradient(180deg, #b4730c 0%, #925606 100%) !important;
    color: #ffffff !important;
    font-weight: 700 !important;
    border-radius: 8px !important;
    width: 100% !important;
    min-height: 2.35rem !important;
    font-size: 1.12rem !important;
}
.tast-ballina-anes {
    display: flex;
    align-items: flex-start;
    justify-content: flex-end;
    height: 560px;
    padding-top: 0;
    margin-top: -2.1rem;
}
.tast-ballina-anes button[kind='secondary'] {
    min-height: 2.2rem !important;
    font-size: 0.96rem !important;
    padding: 0.2rem 0.55rem !important;
    white-space: nowrap !important;
}
.shigjete-nderrimi button[kind='secondary'] {
    background: #f5efe4 !important;
    border: 1.5px solid #9a5b13 !important;
    color: #6b240e !important;
    font-size: 1.55rem !important;
    font-weight: 800 !important;
    min-height: 3.1rem !important;
}
button[kind='tertiary'],
button[kind='tertiary'] > div,
button[kind='tertiary'] p,
button[kind='tertiary'] span {
    justify-content: flex-start !important;
    text-align: left !important;
    width: 100% !important;
    font-size: 1.2rem !important;
    line-height: 1.35 !important;
}
button[kind='tertiary'] {
    min-height: 2.2rem !important;
    margin: 0.06rem 0 !important;
    padding-left: 0.25rem !important;
}
button[kind='tertiary'] p,
button[kind='tertiary'] span {
    font-weight: 700 !important;
    color: #1c1917 !important;
    margin: 0 !important;
}
button[kind='tertiary']:hover { background-color: #fde68a !important; }
</style>
"""

st.markdown(STILI_FAQES, unsafe_allow_html=True)

tre_grupet = ["FAQET E FILLIMIT", "BIOGRAFITË", "JETA SHKOLLORE"]
st.session_state.setdefault("grupi_aktiv", tre_grupet[0])
st.session_state.setdefault("hyrja_aktive", None)
st.session_state.setdefault("indeksi_fletes", 0)
st.session_state.setdefault("shfaq_listen", False)
st.session_state.setdefault("kerkimi_tekst", "")

excel_path = gjej_excel_path(BASE_DIR, EXCEL_FILE)
if excel_path is None:
    st.error(f"NUK U GJET SKEDARI `{EXCEL_FILE}` TE `{BASE_DIR}`.")
    st.stop()

try:
    df = ngarko_te_dhenat(str(excel_path))
except Exception as e:
    st.error(f"GABIM GJATË LEXIMIT TË EXCEL-IT: {e}")
    st.stop()

df["grupi"] = df.apply(percakto_grupin, axis=1)
indeksi_fotove = ngarko_indeksin_e_fotove(str(BASE_DIR))

kerkimi_sb = st.sidebar.text_input(
    "KËRKO EMËR, NUMËR FAQEJE OSE TEKST",
    value=st.session_state["kerkimi_tekst"],
    key="sb_kerkimi",
)
if kerkimi_sb != st.session_state["kerkimi_tekst"]:
    st.session_state["kerkimi_tekst"] = kerkimi_sb
    st.session_state["shfaq_listen"] = True

if st.sidebar.button("PASTRO CACHE-IN"):
    st.cache_data.clear()
    st.rerun()

kerkimi_aktiv = st.session_state["kerkimi_tekst"].strip()
faqja_e_pare_fiks = not st.session_state["shfaq_listen"] and not kerkimi_aktiv

if faqja_e_pare_fiks:
    st.markdown(
        '<div class="titulli-box">'
        '<div class="titulli-r1">GJENERATA E TRETË E GJIMNAZIT REAL TË PRIZRENIT</div>'
        '<div class="titulli-r2">ARKIVI DIGJITAL</div>'
        "</div>",
        unsafe_allow_html=True,
    )

    foto_libri = gjej_foto_fillimi("kopertina.jpg") or gjej_foto_fillimi("kopertina.jpeg")
    rreshtat_pershkrimit = [
        "MONOGRAFI PËR MATURANTËT E VITIT SHKOLLOR 1955/1956",
        "ME RASTIN E 70-VJETORIT TË MATURËS,",
        "E SJELLË NË LIBËR NGA KATËR SHOKËT E MBIJETUAR",
        "PAS DEKADASH TAKIMESH",
        "DHE E PROMOVUAR ME PUBLIKUN.",
    ]
    pershkrimi_html = "<br>".join(rreshtat_pershkrimit)
    img_html = (
        f'<img src="{foto_ne_base64(foto_libri)}" alt="KOPERTINA" class="kopertina-img-vet" />'
        if foto_libri is not None
        else ""
    )

    st.markdown(
        f'<div class="kopertina-rresht-unik">{img_html}'
        f'<div class="pershkrimi-anash-vet">{pershkrimi_html}</div></div>',
        unsafe_allow_html=True,
    )

for kolona_g, grupi_emer in zip(st.columns(3, gap="small"), tre_grupet):
    with kolona_g:
        etiketa = (
            f"> {grupi_emer}"
            if (st.session_state["shfaq_listen"] and st.session_state["grupi_aktiv"] == grupi_emer)
            else grupi_emer
        )
        st.button(
            etiketa,
            key=f"g_{grupi_emer}",
            type="secondary",
            use_container_width=True,
            on_click=zgjedh_grupin,
            args=(grupi_emer,),
        )

if st.session_state["shfaq_listen"] or kerkimi_aktiv:
    df_filtruara = (
        df[df.apply(lambda r: perputhet_me_kerkimin(r, kerkimi_aktiv), axis=1)]
        if kerkimi_aktiv
        else df.copy()
    )

    if df_filtruara.empty:
        st.info(f"NUK KA RRESHTA QË PËRPUTHEN ME '{st.session_state['kerkimi_tekst']}'.")
    else:
        rreshtat_e_grupit = df_filtruara[df_filtruara["grupi"] == st.session_state["grupi_aktiv"]]
        if rreshtat_e_grupit.empty:
            for g in tre_grupet:
                prove = df_filtruara[df_filtruara["grupi"] == g]
                if not prove.empty:
                    st.session_state["grupi_aktiv"] = g
                    rreshtat_e_grupit = prove
                    break

        if st.session_state["hyrja_aktive"] not in [int(x) for x in rreshtat_e_grupit.index]:
            st.session_state["hyrja_aktive"] = None
            st.session_state["indeksi_fletes"] = 0

        foto_kopertine = (
            gjej_foto_fillimi("kopertina.jpg")
            or gjej_foto_fillimi("kopertina.jpeg")
            or gjej_skedarin_real("faqet_fillimi/kopertina.jpg", indeksi_fotove)
        )

        if st.session_state["hyrja_aktive"] is not None:
            hyrja_idx = int(st.session_state["hyrja_aktive"])
            skedari_kol = df.loc[hyrja_idx, "skedari_faqes"]
            fotot_aktive, fotot_munguara = gjej_fotot(skedari_kol, indeksi_fotove)
        else:
            fotot_aktive, fotot_munguara = ([foto_kopertine] if foto_kopertine is not None else []), []

        kol_majtas, kol_djathtas = st.columns([0.95, 1.95], gap="medium")

        with kol_majtas:
            st.markdown(
                f'<div class="titull-grupi-fiks">{st.session_state["grupi_aktiv"]}</div>',
                unsafe_allow_html=True,
            )
            kerkimi_kol = st.text_input(
                "Kërko",
                value=st.session_state["kerkimi_tekst"],
                placeholder="Kërko emër, rol, faqe...",
                label_visibility="collapsed",
                key="kol_kerkimi",
            )
            if kerkimi_kol != st.session_state["kerkimi_tekst"]:
                st.session_state["kerkimi_tekst"] = kerkimi_kol
                st.session_state["shfaq_listen"] = True
                st.rerun()

            with st.container(height=540, border=True):
                for idx, r in rreshtat_e_grupit.iterrows():
                    emri_rreshtit = str(r["emri_mbiemri"]).upper()
                    etiketa = (
                        f"> {emri_rreshtit}"
                        if st.session_state["hyrja_aktive"] == int(idx)
                        else emri_rreshtit
                    )
                    st.button(
                        etiketa,
                        key=f"h_{idx}",
                        type="tertiary",
                        use_container_width=True,
                        on_click=zgjedh_hyrien,
                        args=(int(idx),),
                    )

        with kol_djathtas:
            with st.container(border=True):
                if not fotot_aktive:
                    st.warning(
                        "Fotoja nga Excel-i nuk u gjet në dosje."
                        + (f" (`{', '.join(fotot_munguara)}`)" if fotot_munguara else "")
                    )
                    _, kol_btn_d = st.columns([5.2, 1.1])
                    with kol_btn_d:
                        st.markdown('<div class="tast-ballina-anes" style="height:auto;">', unsafe_allow_html=True)
                        st.button(
                            "↑ Ballina",
                            key="btn_kthehu_ne_fillim",
                            type="secondary",
                            use_container_width=True,
                            on_click=kthehu_ne_fillim,
                        )
                        st.markdown("</div>", unsafe_allow_html=True)
                else:
                    if fotot_munguara:
                        st.caption(f"Nuk u gjetën: {', '.join(fotot_munguara)}")
                    nr_fletesh = len(fotot_aktive)
                    idx_fletes = max(
                        0, min(int(st.session_state["indeksi_fletes"]), nr_fletesh - 1)
                    )
                    st.session_state["indeksi_fletes"] = idx_fletes
                    hyrja_tag = "kopertine" if st.session_state["hyrja_aktive"] is None else str(st.session_state["hyrja_aktive"])
                    kyc_foto = f"{hyrja_tag}_{idx_fletes}"

                    if nr_fletesh > 1:
                        st.markdown('<div class="shigjete-nderrimi">', unsafe_allow_html=True)
                        kol_sh_majtas, kol_foto, kol_sh_djathtas, kol_ballina = st.columns(
                            [0.55, 5.2, 0.55, 1.05], gap="small"
                        )
                        with kol_sh_majtas:
                            st.button(
                                "←",
                                key="btn_fleta_para",
                                type="secondary",
                                use_container_width=True,
                                on_click=fleta_mbrapa,
                                args=(nr_fletesh,),
                            )
                        with kol_foto:
                            st.markdown(
                                f'<div class="treagues-fleteje">FLETA {idx_fletes + 1} NGA {nr_fletesh}</div>',
                                unsafe_allow_html=True,
                            )
                            shfaq_foto_me_klikim(fotot_aktive, idx_fletes, kyc_foto)
                        with kol_sh_djathtas:
                            st.button(
                                "→",
                                key="btn_fleta_pas",
                                type="secondary",
                                use_container_width=True,
                                on_click=fleta_para,
                                args=(nr_fletesh,),
                            )
                        with kol_ballina:
                            st.markdown('<div class="tast-ballina-anes">', unsafe_allow_html=True)
                            st.button(
                                "↑ Ballina",
                                key="btn_kthehu_ne_fillim",
                                type="secondary",
                                use_container_width=True,
                                on_click=kthehu_ne_fillim,
                            )
                            st.markdown("</div>", unsafe_allow_html=True)
                        st.markdown("</div>", unsafe_allow_html=True)
                    else:
                        kol_foto, kol_ballina = st.columns([6.3, 1.05], gap="small")
                        with kol_foto:
                            etiketa_fleteje = (
                                ""
                                if st.session_state["hyrja_aktive"] is None
                                else "FLETA 1 NGA 1"
                            )
                            if etiketa_fleteje:
                                st.markdown(
                                    f'<div class="treagues-fleteje">{etiketa_fleteje}</div>',
                                    unsafe_allow_html=True,
                                )
                            shfaq_foto_me_klikim(fotot_aktive, idx_fletes, kyc_foto)
                        with kol_ballina:
                            st.markdown('<div class="tast-ballina-anes">', unsafe_allow_html=True)
                            st.button(
                                "↑ Ballina",
                                key="btn_kthehu_ne_fillim",
                                type="secondary",
                                use_container_width=True,
                                on_click=kthehu_ne_fillim,
                            )
                            st.markdown("</div>", unsafe_allow_html=True)

# Kopertina e mbrapme — vetëm pasi të kenë mbaruar të gjitha menutë (në pamjen e listës/leximit)
if st.session_state["shfaq_listen"] or kerkimi_aktiv:
    foto_mbrapme = (
        gjej_foto_fillimi("kopertina_ne_fund.jpg")
        or gjej_foto_fillimi("kopertina_ne_fund.jpeg")
        or gjej_foto_fillimi("kopertina_ne_fund.png")
        or gjej_foto_fillimi("kopertina_mbrapme.jpg")
        or gjej_skedarin_real("faqet_fillimi/kopertina_ne_fund.jpg", indeksi_fotove)
    )
    if foto_mbrapme is not None:
        try:
            st.divider()
            st.markdown(
                '<div class="kopertina-mbrapme-bllok">'
                '<div class="kopertina-mbrapme-titull">KOPERTINA E MBRAPME</div>'
                f'<img src="{foto_ne_base64(foto_mbrapme)}" alt="KOPERTINA E MBRAPME" class="kopertina-mbrapme-img" />'
                "</div>",
                unsafe_allow_html=True,
            )
        except Exception:
            pass

# Footer me emrin tuaj — i dukshëm edhe në faqen e parë edhe në faqen e dytë
st.markdown(
    '<div class="fundfaqe-autore">'
    "Punoi dhe realizoi web faqen: Inxh. e dipl. e elektron. Mirjeta (Biçaku) Oseku"
    "</div>",
    unsafe_allow_html=True,
)

components.html(
    """
    <script>
    (function(){
      try {
        const doc = window.parent.document;
        const selectors = [
          'header',
          '[data-testid="stHeader"]',
          '[data-testid="stToolbar"]',
          '[data-testid="stStatusWidget"]',
          '[data-testid="stDecoration"]',
          '.stAppDeployButton',
          '[class*="viewerBadge"]'
        ];
        selectors.forEach(sel => {
          doc.querySelectorAll(sel).forEach(el => {
            el.style.display = 'none';
            el.style.visibility = 'hidden';
            el.style.height = '0px';
          });
        });
      } catch (e) {}
    })();
    </script>
    """,
    height=0,
    scrolling=False,
)
