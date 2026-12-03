from __future__ import annotations

import hashlib

import pandas as pd
import streamlit as st

import server


st.set_page_config(
    page_title="Dashboard XTB",
    page_icon="📊",
    layout="wide",
)


@st.cache_resource
def initialize_backend():
    """Load persisted portfolio data once for this Streamlit process."""
    if not server._load_state():
        if server.HISTORY.exists():
            try:
                server.DATA["rows"] = server.load_history(server.HISTORY)
                server.DATA["cash_available"] = server.detect_available_cash(server.HISTORY)
                server.DATA["xtb_portfolio_metrics"] = server.extract_xtb_portfolio_metrics(
                    server.HISTORY
                )
            except Exception as exc:
                server.DATA["error"] = str(exc)
        else:
            server.DATA["rows"] = []
            server.DATA["cash_available"] = None
            server.DATA["xtb_portfolio_metrics"] = {"value": None, "pnl": None}
        server.DATA["file"] = server.HISTORY.name
        server._save_state()

    if not server._ledger_load() and server.HISTORY.exists():
        try:
            server.ledger_ingest(server.HISTORY)
            server._ledger_save()
        except Exception:
            pass
    return server


backend = initialize_backend()

st.title("📊 Dashboard XTB")
st.caption("Portofoliul tău XTB · Datele sunt încărcate din rapoartele exportate din XTB.")

with st.expander("Încarcă raport XTB", expanded=not bool(backend.DATA.get("rows"))):
    st.write(
        "Încarcă raportul complet XTB (.xlsx/.xlsm) sau arhiva ZIP cu rapoartele. "
        "Pentru operațiuni ulterioare, folosește raportul zilnic."
    )
    upload_mode = st.radio(
        "Tipul raportului",
        ("Raport complet", "Operațiuni zilnice"),
        horizontal=True,
        key="upload_mode",
    )
    uploaded = st.file_uploader(
        "Alege fișierul XTB",
        type=("xlsx", "xlsm", "zip"),
        key="xtb_report_upload",
    )
    if uploaded is not None and st.button("Importă raport", type="primary"):
        raw = uploaded.getvalue()
        if not raw or len(raw) > 30_000_000:
            st.error("Fișierul este gol sau depășește limita de 30 MB.")
        else:
            digest = hashlib.sha256(raw).hexdigest()
            try:
                with st.spinner("Se importă raportul XTB…"):
                    if upload_mode == "Raport complet":
                        backend.import_bytes(raw, uploaded.name)
                    else:
                        backend.import_daily_bytes(raw, uploaded.name)
                    # Try to populate current quotes immediately; imported Excel data
                    # remains available if an external quote provider is unavailable.
                    backend.refresh_data_safe()
                st.session_state["last_import_digest"] = digest
                st.success(f"Raportul {uploaded.name} a fost importat.")
                st.rerun()
            except Exception as exc:
                st.error(f"Importul nu a reușit: {exc}")

if st.session_state.pop("last_import_digest", None):
    st.toast("Portofoliul a fost actualizat.", icon="✅")

if st.button("↻ Actualizează cotațiile"):
    with st.spinner("Se actualizează cotațiile de piață…"):
        backend.refresh_data_safe()
    st.rerun()

payload = backend.payload()
rows = payload.get("rows") or []

if not rows:
    st.info(
        "Nu există încă un portofoliu încărcat. Deschide «Încarcă raport XTB» "
        "și importă raportul complet exportat din XTB."
    )
    if payload.get("error"):
        st.error(payload["error"])
    st.stop()

if payload.get("message"):
    st.caption(payload["message"])
if payload.get("error"):
    st.warning(f"Unele date nu au putut fi actualizate: {payload['error']}")

cash = payload.get("cash_available")
value = payload.get("portfolio_value_eur")
pnl = payload.get("portfolio_pnl_eur")
invested = payload.get("portfolio_invested_eur")

m1, m2, m3, m4 = st.columns(4)
m1.metric("Valoare portofoliu", f"{value:,.2f} €" if value is not None else "—")
m2.metric("P/G nerealizat", f"{pnl:,.2f} €" if pnl is not None else "—")
m3.metric("Capital investit", f"{invested:,.2f} €" if invested is not None else "—")
m4.metric("Numerar disponibil", f"{cash:,.2f} €" if cash is not None else "—")


def display_rows(source):
    result = []
    for row in source:
        result.append(
            {
                "Ticker": row.get("ticker", ""),
                "Companie": row.get("name", ""),
                "Tip": row.get("category", ""),
                "Preț": row.get("price"),
                "Monedă": row.get("currency", ""),
                "Schimbare zilnică (%)": row.get("daily_pct", row.get("pct")),
                "Cantitate": row.get("volume"),
                "Preț mediu": row.get("avg_price", row.get("open_price")),
                "Valoare poziție (€)": row.get("position_value_eur"),
                "P/G (€)": row.get("pnl_eur"),
                "P/G (%)": row.get("pnl_pct"),
                "RSI (14)": row.get("rsi"),
                "Sursă": row.get("source", ""),
            }
        )
    return pd.DataFrame(result)


st.subheader(f"Poziții ({len(rows)})")
search = st.text_input("Caută după ticker sau companie", placeholder="Ex.: AAPL")
visible_rows = rows
if search.strip():
    term = search.strip().casefold()
    visible_rows = [
        row for row in rows
        if term in str(row.get("ticker", "")).casefold()
        or term in str(row.get("name", "")).casefold()
    ]

frame = display_rows(visible_rows)
st.dataframe(frame, hide_index=True, use_container_width=True)

with st.expander("Evoluția istorică"):
    history = backend.evolution_payload()
    months = history.get("months") or []
    if months:
        history_frame = pd.DataFrame(months)
        columns = {
            "month": "Lună",
            "dep": "Depuneri nete",
            "buy": "Cumpărări",
            "sell": "Vânzări",
            "div": "Dividende nete",
            "real": "P/G realizat",
            "cum_dep": "Depuneri cumulate",
            "cum_real": "P/G realizat cumulat",
        }
        keep = [column for column in columns if column in history_frame.columns]
        st.dataframe(
            history_frame[keep].rename(columns=columns).iloc[::-1],
            hide_index=True,
            use_container_width=True,
        )
    else:
        st.caption("Istoricul apare după importarea rapoartelor XTB.")

st.caption(
    "Cotațiile sunt furnizate de servicii terțe și pot întârzia sau lipsi. "
    "Dashboard-ul este informativ și nu execută tranzacții."
)
