import io
import math
import time
from datetime import datetime

import pandas as pd
import requests
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ── Constantes ────────────────────────────────────────────────────────────────

BUSINESS_TYPES = {
    "restaurant": {
        "label": "Restaurante", "emoji": "🍽️",
        "osm": [("amenity", "restaurant")],
    },
    "cafe": {
        "label": "Cafeteria / Lanchonete", "emoji": "☕",
        "osm": [("amenity", "cafe"), ("amenity", "fast_food")],
    },
    "hotel": {
        "label": "Hotel / Pousada", "emoji": "🏨",
        "osm": [("tourism", "hotel"), ("tourism", "guest_house"), ("tourism", "hostel")],
    },
    "school": {
        "label": "Escola / Faculdade", "emoji": "🏫",
        "osm": [("amenity", "school"), ("amenity", "university"), ("amenity", "college")],
    },
    "hospital": {
        "label": "Hospital / Clínica", "emoji": "🏥",
        "osm": [("amenity", "hospital"), ("amenity", "clinic")],
    },
    "supermarket": {
        "label": "Supermercado / Mercearia", "emoji": "🛒",
        "osm": [("shop", "supermarket"), ("shop", "convenience"), ("shop", "greengrocer")],
    },
    "bakery": {
        "label": "Padaria / Confeitaria", "emoji": "🥖",
        "osm": [("shop", "bakery")],
    },
    "bar": {
        "label": "Bar / Pub", "emoji": "🍺",
        "osm": [("amenity", "bar"), ("amenity", "pub")],
    },
}

PRODUCT_CATEGORIES = [
    "Frutas", "Verduras", "Legumes", "Grãos e Cereais",
    "Laticínios", "Orgânicos", "Temperos e Ervas", "Raízes e Tubérculos",
]

BUSINESS_CATEGORY_MATCH = {
    "restaurant":  ["Frutas", "Verduras", "Legumes", "Grãos e Cereais", "Laticínios", "Temperos e Ervas", "Raízes e Tubérculos"],
    "cafe":        ["Frutas", "Laticínios", "Temperos e Ervas", "Grãos e Cereais"],
    "hotel":       ["Frutas", "Verduras", "Legumes", "Grãos e Cereais", "Laticínios", "Orgânicos"],
    "school":      ["Frutas", "Verduras", "Legumes", "Grãos e Cereais"],
    "hospital":    ["Frutas", "Verduras", "Orgânicos", "Raízes e Tubérculos"],
    "supermarket": ["Frutas", "Verduras", "Legumes", "Grãos e Cereais", "Laticínios", "Orgânicos", "Temperos e Ervas", "Raízes e Tubérculos"],
    "bakery":      ["Frutas", "Grãos e Cereais", "Laticínios"],
    "bar":         ["Frutas", "Verduras", "Temperos e Ervas"],
}

DEFAULT_PRODUCTS = [
    {"Produto": "Banana Prata",       "Categoria": "Frutas",               "Unidade": "kg",  "Preço (R$)": 4.50},
    {"Produto": "Tomate Cereja",      "Categoria": "Verduras",             "Unidade": "kg",  "Preço (R$)": 12.00},
    {"Produto": "Alface Crespa",      "Categoria": "Verduras",             "Unidade": "un",  "Preço (R$)": 3.50},
    {"Produto": "Arroz Parboilizado", "Categoria": "Grãos e Cereais",      "Unidade": "sc",  "Preço (R$)": 85.00},
    {"Produto": "Cenoura",            "Categoria": "Raízes e Tubérculos",  "Unidade": "kg",  "Preço (R$)": 5.00},
    {"Produto": "Manjericão",         "Categoria": "Temperos e Ervas",     "Unidade": "cx",  "Preço (R$)": 8.00},
]

UNITS = ["kg", "un", "cx", "dz", "sc", "lt", "g", "fardo"]

LEAD_STATUS_OPTIONS = [
    "Sem contato",
    "Primeiro contato",
    "Envio de proposta",
    "Negociando",
    "Fechado - Cliente",
    "Sem interesse",
]

LEAD_STATUS_COLOR = {
    "Sem contato":       "⚪",
    "Primeiro contato":  "🔵",
    "Envio de proposta": "🟡",
    "Negociando":        "🟠",
    "Fechado - Cliente": "🟢",
    "Sem interesse":     "🔴",
}

PAGE_SIZE = 10


# ── Funções utilitárias ───────────────────────────────────────────────────────

def haversine_km(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    R = 6371
    dlat = math.radians(lat2 - lat1)
    dlon = math.radians(lon2 - lon1)
    a = (
        math.sin(dlat / 2) ** 2
        + math.cos(math.radians(lat1)) * math.cos(math.radians(lat2)) * math.sin(dlon / 2) ** 2
    )
    return R * 2 * math.atan2(math.sqrt(a), math.sqrt(1 - a))


def build_overpass_query(lat: float, lon: float, radius_m: int, selected_keys: list) -> str:
    parts = []
    for key, info in BUSINESS_TYPES.items():
        if key not in selected_keys:
            continue
        for k, v in info["osm"]:
            parts.append(f'node["{k}"="{v}"](around:{radius_m},{lat},{lon});')
            parts.append(f'way["{k}"="{v}"](around:{radius_m},{lat},{lon});')
    return "[out:json][timeout:30];\n(\n" + "\n".join(parts) + "\n);\nout center;"


def geocode(neighborhood: str, city: str) -> tuple[float, float]:
    url = "https://nominatim.openstreetmap.org/search"
    params = {
        "q": f"{neighborhood}, {city}, Brasil",
        "format": "json",
        "limit": 1,
        "countrycodes": "br",
    }
    r = requests.get(url, params=params, headers={"User-Agent": "HortifrutiLeads/1.0"}, timeout=10)
    r.raise_for_status()
    data = r.json()
    if not data:
        raise ValueError(f'Localidade "{neighborhood}, {city}" não encontrada no OpenStreetMap.')
    return float(data[0]["lat"]), float(data[0]["lon"])


def search_overpass(query: str) -> dict:
    headers = {"User-Agent": "HortifrutiLeads/1.0", "Accept": "application/json"}
    r = requests.post(
        "https://overpass-api.de/api/interpreter",
        data={"data": query},
        headers=headers,
        timeout=45,
    )
    r.raise_for_status()
    return r.json()


def lookup_cnpj(cnpj_digits: str) -> dict:
    r = requests.get(f"https://brasilapi.com.br/api/cnpj/v1/{cnpj_digits}", timeout=10)
    r.raise_for_status()
    return r.json()


def search_cnpj_by_name(name: str, city: str) -> dict | None:
    """Busca CNPJ pelo nome do estabelecimento via ReceitaWS e retorna dados completos."""
    try:
        r = requests.get(
            "https://www.receitaws.com.br/v1/cnpj/search",
            params={"query": f"{name} {city}"},
            headers={"User-Agent": "HortifrutiLeads/1.0"},
            timeout=10,
        )
        if r.status_code != 200:
            return None
        companies = r.json().get("companies", [])
        if not companies:
            return None
        cnpj_digits = "".join(ch for ch in companies[0].get("cnpj", "") if ch.isdigit())
        if len(cnpj_digits) != 14:
            return None
        data = lookup_cnpj(cnpj_digits)
        data.setdefault("cnpj", companies[0].get("cnpj", cnpj_digits))
        return data
    except Exception:
        return None


def get_type_key(tags: dict) -> str | None:
    for key, info in BUSINESS_TYPES.items():
        for k, v in info["osm"]:
            if tags.get(k) == v:
                return key
    return None


def get_product_basket(type_key: str, products_df: pd.DataFrame) -> list[str]:
    cats = BUSINESS_CATEGORY_MATCH.get(type_key, [])
    return products_df[products_df["Categoria"].isin(cats)]["Produto"].tolist()


def build_address(tags: dict) -> str:
    parts = [
        tags.get("addr:street"),
        tags.get("addr:housenumber"),
        tags.get("addr:suburb") or tags.get("addr:neighbourhood"),
        tags.get("addr:city"),
    ]
    return ", ".join(p for p in parts if p) or "Endereço não disponível no OSM"


# ── Template Excel ────────────────────────────────────────────────────────────

def create_template_excel() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Produtos"

    GREEN = "2D5A0E"
    WHITE = "FFFFFF"
    LIGHT = "EAF3DE"

    headers = ["Produto", "Categoria", "Unidade", "Preço (R$)"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True, color=WHITE, size=11)
        cell.fill = PatternFill("solid", start_color=GREEN)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[1].height = 22

    for row_i, prod in enumerate(DEFAULT_PRODUCTS, 2):
        values = [prod["Produto"], prod["Categoria"], prod["Unidade"], prod["Preço (R$)"]]
        for col_i, val in enumerate(values, 1):
            cell = ws.cell(row=row_i, column=col_i, value=val)
            if row_i % 2 == 0:
                cell.fill = PatternFill("solid", start_color=LIGHT)

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 15

    # Aba de categorias válidas
    ws2 = wb.create_sheet("Categorias Válidas")
    ws2["A1"] = "Categorias aceitas na coluna 'Categoria'"
    ws2["A1"].font = Font(bold=True, color=WHITE, size=11)
    ws2["A1"].fill = PatternFill("solid", start_color=GREEN)
    ws2.column_dimensions["A"].width = 40
    for i, cat in enumerate(PRODUCT_CATEGORIES, 2):
        ws2[f"A{i}"] = cat

    # Aba de unidades válidas
    ws3 = wb.create_sheet("Unidades Válidas")
    ws3["A1"] = "Unidades aceitas na coluna 'Unidade'"
    ws3["A1"].font = Font(bold=True, color=WHITE, size=11)
    ws3["A1"].fill = PatternFill("solid", start_color=GREEN)
    ws3.column_dimensions["A"].width = 35
    for i, unit in enumerate(UNITS, 2):
        ws3[f"A{i}"] = unit

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ── Import Excel ──────────────────────────────────────────────────────────────

def parse_uploaded_products(file) -> pd.DataFrame:
    name = file.name.lower()
    if name.endswith(".csv"):
        df = pd.read_csv(file)
    else:
        df = pd.read_excel(file)

    # Mapear colunas de forma flexível
    rename = {}
    for col in df.columns:
        cl = col.lower().strip()
        if any(x in cl for x in ["produto", "product", "nome", "item", "descri"]):
            rename[col] = "Produto"
        elif any(x in cl for x in ["categoria", "category", "cat", "tipo", "grupo"]):
            rename[col] = "Categoria"
        elif any(x in cl for x in ["unidade", "unit", "un", "medida"]):
            rename[col] = "Unidade"
        elif any(x in cl for x in ["preço", "preco", "price", "valor", "custo"]):
            rename[col] = "Preço (R$)"

    df = df.rename(columns=rename)

    if "Produto" not in df.columns:
        raise ValueError("Coluna de produto não encontrada. Certifique-se de ter uma coluna chamada 'Produto', 'Nome' ou 'Item'.")

    if "Categoria" not in df.columns:
        df["Categoria"] = "Frutas"
    if "Unidade" not in df.columns:
        df["Unidade"] = "kg"
    if "Preço (R$)" not in df.columns:
        df["Preço (R$)"] = 0.0

    df = df[["Produto", "Categoria", "Unidade", "Preço (R$)"]].dropna(subset=["Produto"])
    df["Produto"] = df["Produto"].astype(str).str.strip()
    df["Preço (R$)"] = pd.to_numeric(df["Preço (R$)"], errors="coerce").fillna(0.0)
    df = df[df["Produto"].str.len() > 0].reset_index(drop=True)
    return df


# ── Session state init ────────────────────────────────────────────────────────

def init_state():
    if "products" not in st.session_state:
        st.session_state.products = pd.DataFrame(DEFAULT_PRODUCTS)
    if "leads" not in st.session_state:
        st.session_state.leads = []
    if "center" not in st.session_state:
        st.session_state.center = None
    if "cnpj_data" not in st.session_state:
        st.session_state.cnpj_data = {}
    if "lead_status" not in st.session_state:
        st.session_state.lead_status = {}
    if "leads_page" not in st.session_state:
        st.session_state.leads_page = 0


# ── CSS ───────────────────────────────────────────────────────────────────────

CUSTOM_CSS = """
<style>
    .block-container { padding-top: 1.25rem; }
    .stTabs [data-baseweb="tab"] { font-size: 14px; font-weight: 500; }
    .stTabs [data-baseweb="tab-panel"] { padding-top: 1rem; }
    div[data-testid="metric-container"] { background: #f7faf3; border-radius: 10px; padding: 0.75rem 1rem; border: 1px solid #d4e8c2; }
    .rf-block { background: #f0f8eb; border-left: 4px solid #3B6D11; padding: 0.75rem 1rem; border-radius: 0 8px 8px 0; margin-top: 0.5rem; }
</style>
"""


# ── App ───────────────────────────────────────────────────────────────────────

def main():
    st.set_page_config(
        page_title="HortiFruti Leads",
        page_icon="🥬",
        layout="wide",
        initial_sidebar_state="collapsed",
    )
    st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
    init_state()

    st.markdown("## 🥬 HortiFruti Leads")
    st.caption("Prospecção de clientes B2B por bairro — dados reais de OpenStreetMap e Receita Federal")
    st.markdown("---")

    n_prods = len(st.session_state.products)
    n_leads = len(st.session_state.leads)
    tab_prod, tab_search, tab_results = st.tabs([
        f"🛒 Produtos ({n_prods})",
        "🔍 Buscar Leads",
        f"📋 Resultados ({n_leads})",
    ])

    # ── Aba Produtos ──────────────────────────────────────────────────────────
    with tab_prod:
        col_left, col_right = st.columns([3, 2], gap="large")

        with col_left:
            st.markdown("### Catálogo de Produtos")
            st.caption("Edite diretamente na tabela, adicione ou remova linhas (+/−).")

            edited_df = st.data_editor(
                st.session_state.products,
                use_container_width=True,
                num_rows="dynamic",
                column_config={
                    "Produto": st.column_config.TextColumn("Produto", required=True, width="large"),
                    "Categoria": st.column_config.SelectboxColumn(
                        "Categoria", options=PRODUCT_CATEGORIES, required=True, width="medium"
                    ),
                    "Unidade": st.column_config.SelectboxColumn(
                        "Unidade", options=UNITS, width="small"
                    ),
                    "Preço (R$)": st.column_config.NumberColumn(
                        "Preço (R$)", format="R$ %.2f", min_value=0.0, width="small"
                    ),
                },
                hide_index=True,
                key="product_editor",
            )
            # Persiste edição
            st.session_state.products = edited_df.dropna(subset=["Produto"]).reset_index(drop=True)

        with col_right:
            st.markdown("### Importar via Excel / CSV")

            # Download template
            template_bytes = create_template_excel()
            st.download_button(
                label="⬇️ Baixar template Excel",
                data=template_bytes,
                file_name="template_produtos_hortifruti.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                help="Baixe o template, preencha com seus produtos e envie abaixo.",
            )

            uploaded = st.file_uploader(
                "Enviar planilha preenchida",
                type=["xlsx", "xls", "csv"],
                help="Aceita .xlsx, .xls ou .csv. A coluna 'Produto' é obrigatória.",
            )

            if uploaded:
                try:
                    df_upload = parse_uploaded_products(uploaded)
                    st.success(f"✅ {len(df_upload)} produtos detectados no arquivo.")

                    st.markdown("**Pré-visualização:**")
                    st.dataframe(df_upload, use_container_width=True, hide_index=True, height=200)

                    action = st.radio(
                        "Como importar?",
                        ["Adicionar ao catálogo atual", "Substituir catálogo completo"],
                        horizontal=True,
                    )

                    if st.button("✅ Confirmar importação", type="primary", use_container_width=True):
                        if "Substituir" in action:
                            st.session_state.products = df_upload
                        else:
                            st.session_state.products = pd.concat(
                                [st.session_state.products, df_upload], ignore_index=True
                            ).drop_duplicates(subset=["Produto"]).reset_index(drop=True)
                        st.success("Catálogo atualizado com sucesso!")
                        st.rerun()

                except ValueError as e:
                    st.error(str(e))
                except Exception as e:
                    st.error(f"Erro ao ler o arquivo: {e}")

            st.markdown("---")
            st.markdown("**Categorias disponíveis**")
            for cat in PRODUCT_CATEGORIES:
                st.markdown(f"- {cat}")

    # ── Aba Buscar Leads ──────────────────────────────────────────────────────
    with tab_search:
        st.markdown("### Parâmetros de busca")

        col_a, col_b, col_c = st.columns(3)
        with col_a:
            city = st.text_input("Cidade *", placeholder="ex: São Paulo")
        with col_b:
            neighborhood = st.text_input("Bairro *", placeholder="ex: Pinheiros")
        with col_c:
            radius_km = st.slider("Raio de busca (km)", min_value=0.5, max_value=15.0, value=2.0, step=0.5)

        st.markdown("**Tipos de estabelecimento a buscar**")
        type_cols = st.columns(4)
        selected_types = []
        for i, (key, info) in enumerate(BUSINESS_TYPES.items()):
            with type_cols[i % 4]:
                if st.checkbox(f"{info['emoji']} {info['label']}", value=True, key=f"chk_{key}"):
                    selected_types.append(key)

        st.markdown("")
        search_btn = st.button("🔍 Buscar Leads", type="primary")

        if search_btn:
            if not city.strip() or not neighborhood.strip():
                st.error("Preencha cidade e bairro.")
            elif not selected_types:
                st.error("Selecione ao menos um tipo de estabelecimento.")
            elif len(st.session_state.products) == 0:
                st.error("Cadastre ao menos um produto na aba Produtos antes de buscar.")
            else:
                with st.status("Buscando leads...", expanded=True) as status_widget:
                    try:
                        st.write(f"📍 Geocodificando `{neighborhood}, {city}` via Nominatim (OSM)...")
                        lat, lon = geocode(neighborhood, city)
                        st.write(f"✅ Coordenadas encontradas: {lat:.5f}, {lon:.5f}")

                        st.session_state.center = {
                            "lat": lat, "lon": lon,
                            "city": city, "neighborhood": neighborhood,
                            "radius_km": radius_km,
                        }

                        radius_m = int(radius_km * 1000)
                        st.write(f"🗺️ Consultando Overpass API (raio {radius_km} km)...")
                        query = build_overpass_query(lat, lon, radius_m, selected_types)
                        osm_data = search_overpass(query)
                        elements = osm_data.get("elements", [])
                        st.write(f"📦 {len(elements)} elementos OSM retornados. Filtrando...")

                        leads = []
                        for el in elements:
                            tags = el.get("tags", {})
                            name = tags.get("name") or tags.get("name:pt")
                            if not name:
                                continue
                            type_key = get_type_key(tags)
                            if not type_key:
                                continue
                            elat = el.get("lat") or (el.get("center") or {}).get("lat")
                            elon = el.get("lon") or (el.get("center") or {}).get("lon")
                            if not elat or not elon:
                                continue

                            leads.append({
                                "id": f"{el['type']}-{el['id']}",
                                "name": name,
                                "type": type_key,
                                "type_label": BUSINESS_TYPES[type_key]["label"],
                                "emoji": BUSINESS_TYPES[type_key]["emoji"],
                                "address": build_address(tags),
                                "phone": tags.get("phone") or tags.get("contact:phone") or "",
                                "website": tags.get("website") or tags.get("contact:website") or "",
                                "lat": elat,
                                "lon": elon,
                                "distance_km": round(haversine_km(lat, lon, elat, elon), 2),
                                "product_basket": get_product_basket(type_key, st.session_state.products),
                            })

                        leads.sort(key=lambda x: x["distance_km"])
                        st.session_state.leads = leads
                        st.session_state.cnpj_data = {}
                        st.session_state.lead_status = {}
                        st.session_state.leads_page = 0

                        if leads:
                            status_widget.update(
                                label=f"✅ {len(leads)} leads encontrados em {neighborhood}!",
                                state="complete",
                            )
                        else:
                            status_widget.update(
                                label="⚠️ Nenhum estabelecimento encontrado. Tente aumentar o raio ou verificar o nome do bairro.",
                                state="error",
                            )

                    except requests.exceptions.Timeout:
                        status_widget.update(
                            label="❌ Timeout na API. Tente reduzir o raio ou aguarde e tente novamente.",
                            state="error",
                        )
                    except ValueError as e:
                        status_widget.update(label=f"❌ {e}", state="error")
                    except Exception as e:
                        status_widget.update(label=f"❌ Erro inesperado: {e}", state="error")

        with st.expander("ℹ️ Como funciona — APIs utilizadas"):
            st.markdown("""
| API | Função | Custo | API Key |
|-----|--------|-------|---------|
| **Nominatim (OpenStreetMap)** | Geocodifica bairro → coordenadas | Grátis | ❌ Não precisa |
| **Overpass API (OSM)** | Descobre estabelecimentos reais no raio | Grátis | ❌ Não precisa |
| **BrasilAPI / Receita Federal** | Enriquece CNPJ com dados completos | Grátis | ❌ Não precisa |

**Fluxo:**
1. O bairro informado é convertido em coordenadas (lat/lon)
2. A Overpass API retorna todos os estabelecimentos do OSM no raio indicado
3. Cada lead recebe uma **cesta de produtos sugerida** baseada no tipo de negócio
4. Nos Resultados, informe o CNPJ de qualquer lead para consultar dados reais na Receita Federal
5. Exporte tudo em CSV para usar no seu CRM ou planilha
            """)

    # ── Aba Resultados ────────────────────────────────────────────────────────
    with tab_results:
        leads = st.session_state.leads

        if not leads:
            st.info("Nenhum resultado ainda. Use a aba **🔍 Buscar Leads** para iniciar.")
            st.stop()

        c = st.session_state.center
        n_with_cnpj = sum(1 for l in leads if l["id"] in st.session_state.cnpj_data)
        avg_dist = sum(l["distance_km"] for l in leads) / len(leads)

        # Métricas
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Leads encontrados", len(leads))
        m2.metric("Com CNPJ verificado", n_with_cnpj)
        m3.metric("Distância média", f"{avg_dist:.2f} km")
        m4.metric("Produtos no catálogo", len(st.session_state.products))

        st.caption(f"📍 {c['neighborhood']}, {c['city']} — raio de {c['radius_km']} km")

        pending = [l for l in leads if l["id"] not in st.session_state.cnpj_data]
        if pending:
            col_enrich, _ = st.columns([2, 3])
            with col_enrich:
                if st.button(
                    f"🤖 Enriquecer automaticamente ({len(pending)} pendentes)",
                    type="primary",
                    use_container_width=True,
                ):
                    progress_bar = st.progress(0, text="Buscando CNPJs...")
                    found = 0
                    for i, lead in enumerate(pending):
                        progress_bar.progress(
                            (i + 1) / len(pending),
                            text=f"Consultando: {lead['name']} ({i + 1}/{len(pending)})",
                        )
                        result = search_cnpj_by_name(lead["name"], c["city"])
                        if result:
                            st.session_state.cnpj_data[lead["id"]] = result
                            found += 1
                        time.sleep(0.4)
                    progress_bar.empty()
                    st.success(f"✅ {found} de {len(pending)} leads enriquecidos com CNPJ.")
                    st.rerun()

        st.markdown("---")

        # ── Filtros ───────────────────────────────────────────────────────────
        col_f1, col_f2, col_f3, col_f4 = st.columns([2, 2, 2, 2])
        with col_f1:
            all_labels = sorted({l["type_label"] for l in leads})
            filter_types = st.multiselect("Filtrar por tipo", options=all_labels)
        with col_f2:
            max_possible = float(max(l["distance_km"] for l in leads))
            filter_dist = st.slider("Distância máxima (km)", 0.0, max_possible, max_possible, 0.1)
        with col_f3:
            filter_name = st.text_input("Buscar por nome", placeholder="ex: Restaurante Silva")
        with col_f4:
            filter_status = st.multiselect("Status do lead", options=LEAD_STATUS_OPTIONS)

        filtered = [
            l for l in leads
            if (not filter_types or l["type_label"] in filter_types)
            and l["distance_km"] <= filter_dist
            and (not filter_name or filter_name.lower() in l["name"].lower())
            and (not filter_status or st.session_state.lead_status.get(l["id"], "Sem contato") in filter_status)
        ]

        # ── Barra de ações ────────────────────────────────────────────────────
        row_count, row_export = st.columns([3, 2])
        with row_count:
            st.markdown(f"**{len(filtered)}** de **{len(leads)}** leads exibidos")
        with row_export:
            if st.button("📥 Exportar CSV", use_container_width=True):
                rows = []
                for l in filtered:
                    cd = st.session_state.cnpj_data.get(l["id"], {})
                    tel_rf = ""
                    if cd.get("ddd_telefone_1"):
                        tel_rf = f"({cd['ddd_telefone_1'][:2]}) {cd['ddd_telefone_1'][2:]}"
                    socios = "; ".join(
                        s.get("nome_socio", "") for s in (cd.get("qsa") or [])
                    )
                    rows.append({
                        "Status":           st.session_state.lead_status.get(l["id"], "Sem contato"),
                        "Nome":             l["name"],
                        "Tipo":             l["type_label"],
                        "Endereço OSM":     l["address"],
                        "Dist. (km)":       l["distance_km"],
                        "Tel. OSM":         l["phone"],
                        "Website":          l["website"],
                        "CNPJ":             cd.get("cnpj", ""),
                        "Razão Social":     cd.get("razao_social", ""),
                        "Situação":         cd.get("descricao_situacao_cadastral", ""),
                        "CNAE":             f"{cd.get('cnae_fiscal','')} – {cd.get('cnae_fiscal_descricao','')}" if cd else "",
                        "Endereço RF":      (f"{cd.get('logradouro','')}, {cd.get('numero','')}, "
                                             f"{cd.get('bairro','')}, {cd.get('municipio','')}-{cd.get('uf','')}") if cd else "",
                        "Tel. RF":          tel_rf,
                        "Email RF":         cd.get("email", ""),
                        "Sócios":           socios,
                        "Capital Social":   f"R$ {float(cd.get('capital_social',0)):,.2f}" if cd.get("capital_social") else "",
                        "Cesta Produtos":   " | ".join(l["product_basket"]),
                    })
                df_export = pd.DataFrame(rows)
                csv_bytes = df_export.to_csv(index=False, encoding="utf-8-sig").encode()
                st.download_button(
                    "⬇️ Download CSV",
                    data=csv_bytes,
                    file_name=f"leads_{c['neighborhood']}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                    mime="text/csv",
                )

        st.markdown("")

        # ── Paginação ─────────────────────────────────────────────────────────
        total_pages = max(1, math.ceil(len(filtered) / PAGE_SIZE))
        current_page = min(st.session_state.leads_page, total_pages - 1)
        st.session_state.leads_page = current_page

        page_start = current_page * PAGE_SIZE
        page_leads = filtered[page_start: page_start + PAGE_SIZE]

        pg_left, pg_center, pg_right = st.columns([1, 2, 1])
        with pg_left:
            if st.button("◀ Anterior", disabled=(current_page == 0), use_container_width=True):
                st.session_state.leads_page -= 1
                st.rerun()
        with pg_center:
            st.markdown(
                f"<p style='text-align:center;margin-top:6px'>Página <b>{current_page + 1}</b> de <b>{total_pages}</b></p>",
                unsafe_allow_html=True,
            )
        with pg_right:
            if st.button("Próxima ▶", disabled=(current_page >= total_pages - 1), use_container_width=True):
                st.session_state.leads_page += 1
                st.rerun()

        st.markdown("")

        # ── Cards de leads (página atual) ─────────────────────────────────────
        for lead in page_leads:
            cnpj_data = st.session_state.cnpj_data.get(lead["id"])
            status_atual = st.session_state.lead_status.get(lead["id"], "Sem contato")
            status_icon = LEAD_STATUS_COLOR[status_atual]

            header = (
                f"{lead['emoji']} **{lead['name']}** — "
                f"{lead['type_label']} — "
                f"📍 {lead['distance_km']} km"
                f"  {status_icon} {status_atual}"
                + ("  ✅ CNPJ" if cnpj_data else "")
            )
            with st.expander(header):
                col_osm, col_rf = st.columns([1, 1], gap="large")

                # ── Coluna esquerda: OSM + cesta + status ──────────────────
                with col_osm:
                    st.markdown("**Dados OpenStreetMap**")
                    st.write(f"📍 {lead['address']}")
                    if lead["phone"]:
                        st.write(f"📞 {lead['phone']}")
                    if lead["website"]:
                        st.write(f"🌐 {lead['website']}")

                    st.markdown("**Cesta de produtos sugerida**")
                    if lead["product_basket"]:
                        basket_df = st.session_state.products[
                            st.session_state.products["Produto"].isin(lead["product_basket"])
                        ][["Produto", "Categoria", "Unidade", "Preço (R$)"]].reset_index(drop=True)
                        st.dataframe(basket_df, use_container_width=True, hide_index=True, height=180)
                    else:
                        st.caption("Nenhum produto do catálogo se encaixa neste tipo de estabelecimento.")

                    st.markdown("**Status do lead**")
                    novo_status = st.selectbox(
                        "Status",
                        options=LEAD_STATUS_OPTIONS,
                        index=LEAD_STATUS_OPTIONS.index(status_atual),
                        key=f"status_{lead['id']}",
                        label_visibility="collapsed",
                    )
                    if novo_status != status_atual:
                        st.session_state.lead_status[lead["id"]] = novo_status
                        st.rerun()

                # ── Coluna direita: Receita Federal ────────────────────────
                with col_rf:
                    st.markdown("**Receita Federal — CNPJ**")
                    default_cnpj = cnpj_data.get("cnpj", "") if cnpj_data else ""
                    cnpj_val = st.text_input(
                        "CNPJ",
                        key=f"cnpj_{lead['id']}",
                        placeholder="00.000.000/0000-00",
                        value=default_cnpj,
                    )
                    if st.button("🔍 Buscar CNPJ", key=f"btn_{lead['id']}"):
                        digits = "".join(ch for ch in cnpj_val if ch.isdigit())
                        if len(digits) != 14:
                            st.error("CNPJ inválido — deve ter 14 dígitos.")
                        else:
                            with st.spinner("Consultando BrasilAPI / Receita Federal..."):
                                try:
                                    data = lookup_cnpj(digits)
                                    data["cnpj"] = cnpj_val
                                    st.session_state.cnpj_data[lead["id"]] = data
                                    st.rerun()
                                except requests.exceptions.HTTPError:
                                    st.error("CNPJ não encontrado na Receita Federal.")
                                except Exception as e:
                                    st.error(f"Erro: {e}")

                    if cnpj_data:
                        cd = cnpj_data
                        tel1 = ""
                        tel2 = ""
                        if cd.get("ddd_telefone_1"):
                            tel1 = f"({cd['ddd_telefone_1'][:2]}) {cd['ddd_telefone_1'][2:]}"
                        if cd.get("ddd_telefone_2"):
                            tel2 = f"({cd['ddd_telefone_2'][:2]}) {cd['ddd_telefone_2'][2:]}"

                        situacao = cd.get("descricao_situacao_cadastral", "—")
                        cor = "🟢" if situacao == "ATIVA" else "🔴"

                        st.success("✅ Dados encontrados na Receita Federal")

                        rf_info = {
                            "Razão Social":   cd.get("razao_social", "—"),
                            "Nome Fantasia":  cd.get("nome_fantasia") or "—",
                            "Situação":       f"{cor} {situacao}",
                            "CNAE":           f"{cd.get('cnae_fiscal','')} – {cd.get('cnae_fiscal_descricao','')}",
                            "Endereço":       (f"{cd.get('logradouro','')}, {cd.get('numero','')}"
                                               f"{', ' + cd.get('complemento','') if cd.get('complemento') else ''}, "
                                               f"{cd.get('bairro','')}, {cd.get('municipio','')}-{cd.get('uf','')}"),
                            "CEP":            cd.get("cep", "—"),
                            "Porte":          cd.get("descricao_porte") or "—",
                            "Capital Social": (f"R$ {float(cd.get('capital_social',0)):,.2f}"
                                               if cd.get("capital_social") else "—"),
                        }
                        for k, v in rf_info.items():
                            st.write(f"**{k}:** {v}")

                        # Contatos
                        st.markdown("**Contato**")
                        contatos = []
                        if tel1:
                            contatos.append(f"📞 {tel1}")
                        if tel2:
                            contatos.append(f"📞 {tel2}")
                        if cd.get("email"):
                            contatos.append(f"✉️ {cd['email']}")
                        if contatos:
                            for ct in contatos:
                                st.write(ct)
                        else:
                            st.caption("Nenhum contato disponível na base da Receita Federal.")

                        # Sócios / QSA
                        qsa = cd.get("qsa") or []
                        if qsa:
                            st.markdown("**Quadro de Sócios e Administradores**")
                            socios_rows = [
                                {
                                    "Nome": s.get("nome_socio", "—"),
                                    "Qualificação": s.get("qualificacao_socio", "—"),
                                    "Faixa etária": s.get("faixa_etaria") or "—",
                                }
                                for s in qsa
                            ]
                            st.dataframe(
                                pd.DataFrame(socios_rows),
                                use_container_width=True,
                                hide_index=True,
                                height=min(180, 38 + len(socios_rows) * 35),
                            )


if __name__ == "__main__":
    main()
