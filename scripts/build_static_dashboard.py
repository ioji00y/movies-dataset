import json
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import server

OUTPUT = ROOT / "docs"


def main() -> None:
    OUTPUT.mkdir(parents=True, exist_ok=True)

    include_history = os.getenv("BUILD_STATIC_WITH_HISTORY") == "1"
    if include_history and server.HISTORY.exists():
        server.DATA["rows"] = server.load_history(server.HISTORY)
        server.DATA["cash_available"] = server.detect_available_cash(server.HISTORY)
        server.DATA["xtb_portfolio_metrics"] = server.extract_xtb_portfolio_metrics(server.HISTORY)
        server.DATA["file"] = server.HISTORY.name
    else:
        server.DATA["rows"] = []
        server.DATA["cash_available"] = None
        server.DATA["xtb_portfolio_metrics"] = {"value": None, "pnl": None}
        server.DATA["file"] = ""

    payload = json.dumps(server.payload(), ensure_ascii=False)
    evolution = json.dumps(server.evolution_payload(), ensure_ascii=False)
    html = (ROOT / "dashboard.html").read_text(encoding="utf-8")

    bridge = f"""
<script>
window.__BOLSA_PAYLOAD__ = {payload};
window.__BOLSA_EVOLUTION__ = {evolution};
const originalFetch = window.fetch.bind(window);
window.fetch = function(input, init = {{}}) {{
  let url = typeof input === "string" ? input : (input && input.url ? input.url : "");
  const path = String(url).replace(/^https?:\\/\\/[^/]+/, "");
  let data;
  let status = 200;
  if (path === "/api/data" || path === "/api/refresh") {{
    data = window.__BOLSA_PAYLOAD__;
  }} else if (path === "/api/evolution") {{
    data = window.__BOLSA_EVOLUTION__;
  }} else if (path === "/api/scanner" || path === "/api/scanner/refresh") {{
    data = {{ok:true, scanner:window.__BOLSA_PAYLOAD__.scanner || {{rows:[],strict_count:0}}, refreshing:false, message:""}};
  }} else if (init && init.method === "POST") {{
    status = 400;
    data = {{ok:false, error:"Esta es una vista pública. Ejecuta Streamlit para importar archivos."}};
  }} else {{
    return originalFetch(input, init);
  }}
  return Promise.resolve(new Response(JSON.stringify(data), {{
    status,
    headers: {{"Content-Type": "application/json; charset=utf-8"}}
  }}));
}};
</script>
"""
    html = html.replace("</head>", bridge + "</head>", 1)
    (OUTPUT / "index.html").write_text(html, encoding="utf-8")
    (OUTPUT / ".nojekyll").write_text("", encoding="utf-8")


if __name__ == "__main__":
    main()
