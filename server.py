from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import html as html_lib
from pathlib import Path
from urllib.parse import urlparse, unquote, quote
from concurrent.futures import ThreadPoolExecutor
import json, re, threading, time, zipfile, tempfile, os
from html.parser import HTMLParser

try:
    import openpyxl
except ImportError:
    raise SystemExit("Falta openpyxl. Ejecuta: python -m pip install openpyxl")

try:
    import requests
except ImportError:
    raise SystemExit("Falta requests. Ejecuta: python -m pip install requests")

BASE=Path(__file__).resolve().parent
HTML=BASE/"dashboard.html"
HISTORY=BASE/"historial_xtb.xlsx"
STATE_FILE=BASE/"portfolio_state.json"
HOST,PORT="127.0.0.1",8787
UA="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/151.0 Safari/537.36"
REFRESH_SECONDS=20
CACHE_SECONDS=10
TECHNICAL_CACHE_SECONDS=600
SCANNER_CACHE_SECONDS=1800
SCANNER_MAX_CANDIDATES=650
SCANNER_TARGET=50
FUNDAMENTAL_CACHE_SECONDS=21600


def xtb_to_yahoo(ticker):
    """Convierte los tickers que aparecen en los informes de XTB a Yahoo Finance."""
    t=str(ticker or "").strip().upper()
    # Criptomonedas de XTB: BTC-USD.spot -> BTC-USD en Yahoo.
    if t.endswith(".SPOT"):
        return t[:-5]
    # Casos especiales conocidos.
    special={
        "BAM1.US":"BAM",
        # XTB/Frankfurt symbols whose Yahoo symbol is different.
        "BY6.DE":"BY6.F",
        # Medical Properties changed NYSE ticker from MPW to MPT on 2026-02-02.
        "MPW.US":"MPT",
        "MPT.US":"MPT",
    }
    if t in special:
        return special[t]
    # XTB usa .US para valores estadounidenses; Yahoo normalmente usa el ticker sin sufijo.
    if t.endswith(".US"):
        return t[:-3]
    # Londres: XTB .UK -> Yahoo .L
    if t.endswith(".UK"):
        return t[:-3]+".L"
    # Principales bolsas europeas en Yahoo Finance.
    suffix_map={
        ".ES":".MC", ".DE":".DE", ".FR":".PA", ".IT":".MI", ".NL":".AS",
        ".BE":".BR", ".PT":".LS", ".CH":".SW", ".AT":".VI", ".DK":".CO",
        ".SE":".ST", ".NO":".OL", ".FI":".HE", ".IE":".IR", ".GR":".AT",
    }
    for suffix, ysuffix in suffix_map.items():
        if t.endswith(suffix):
            return t[:-len(suffix)]+ysuffix
    return t


def normalize_quote_units(q):
    """Normaliza unidades de Yahoo para que coincidan con las del Excel de XTB.

    En Londres Yahoo suele devolver GBp/GBX (peniques), mientras que el Excel
    de XTB registra la compra en GBP. Para evitar falsas variaciones x100,
    convertimos GBp/GBX a GBP.
    """
    if not q:
        return q
    raw_cur=str(q.get("currency") or "").strip()
    cur=raw_cur.upper()
    # Yahoo suele devolver "GBp" para peniques y "GBP" para libras.
    if raw_cur in ("GBp", "GBX", "GBx", "GBPENCE", "GBPX"):
        for key in ("price", "prev", "change", "bid", "ask"):
            val=q.get(key)
            if val is not None:
                q[key]=float(val)/100.0
        q["currency"]="GBP"
    return q


class Yahoo:
    """Obtiene cotizaciones actuales de Yahoo Finance.

    Primero usa el endpoint de cotizaciones en lote (mucho más rápido para 71 activos).
    Si Yahoo no permite ese endpoint, cae al endpoint Chart por símbolo.
    """
    def __init__(self):
        self.s=requests.Session()
        self.s.headers.update({
            "User-Agent":UA,
            "Accept":"application/json,text/plain,*/*",
            "Accept-Language":"es-ES,es;q=0.9,en;q=0.8",
            "Connection":"keep-alive",
        })
        self.lock=threading.Lock()
        self.crumb=None
        self.crumb_at=0.0
        self.last=0.0
        self.cache={}
        self.technical_cache={}
        self.screener_cache={}
        self.fundamental_cache={}

    def _wait(self, seconds=0.08):
        with self.lock:
            wait=seconds-(time.time()-self.last)
            if wait>0:
                time.sleep(wait)
            self.last=time.time()

    def _bootstrap(self, force=False):
        now=time.time()
        if self.crumb and not force and now-self.crumb_at < 1800:
            return self.crumb
        last=None
        for host in ("query1.finance.yahoo.com","query2.finance.yahoo.com"):
            try:
                self._wait()
                # Yahoo establece la cookie A3 aquí. Un 404 es normal; lo importante es la cookie.
                self.s.get("https://fc.yahoo.com",timeout=4)
                self._wait()
                r=self.s.get(f"https://{host}/v1/test/getcrumb",timeout=4)
                r.raise_for_status()
                crumb=r.text.strip()
                if crumb:
                    self.crumb=crumb
                    self.crumb_at=time.time()
                    return crumb
            except Exception as e:
                last=e
        raise last or RuntimeError("No se pudo obtener el identificador de Yahoo")

    @staticmethod
    def _quote_from_item(item):
        if not item:
            return None
        price=item.get("regularMarketPrice")
        if price is None:
            price=item.get("postMarketPrice") or item.get("preMarketPrice")
        if price is None:
            return None
        prev=item.get("regularMarketPreviousClose") or item.get("previousClose")
        return normalize_quote_units({
            "price":float(price),
            "prev":float(prev) if prev is not None else None,
            "change":float(item.get("regularMarketChange")) if item.get("regularMarketChange") is not None else None,
            "pct":float(item.get("regularMarketChangePercent")) if item.get("regularMarketChangePercent") is not None else None,
            "updated":float(item.get("regularMarketTime") or item.get("postMarketTime") or item.get("preMarketTime") or time.time()),
            "fetched":time.time(),
            "source":"Yahoo Finance",
            "currency":item.get("currency") or "",
            "market_state":item.get("marketState") or "",
            "symbol":item.get("symbol") or "",
            "bid":item.get("bid"),
            "ask":item.get("ask"),
            "fiftyTwoWeekLow":item.get("fiftyTwoWeekLow"),
            "fiftyTwoWeekHigh":item.get("fiftyTwoWeekHigh"),
            "twoHundredDayAverage":item.get("twoHundredDayAverage"),
            "fiftyDayAverage":item.get("fiftyDayAverage"),
            "trailingPE":item.get("trailingPE"),
            "forwardPE":item.get("forwardPE"),
            "dividendYield":item.get("dividendYield"),
            "dividendRate":item.get("dividendRate"),
            "trailingAnnualDividendRate":item.get("trailingAnnualDividendRate"),
            "trailingAnnualDividendYield":item.get("trailingAnnualDividendYield"),
        })

    def get_many(self,symbols):
        """Devuelve {symbol: quote}. Hace 1-3 peticiones para todo el Excel."""
        symbols=[str(x).upper().strip() for x in symbols if x]
        out={}
        if not symbols:
            return out
        # Reutiliza caché breve para evitar golpear Yahoo innecesariamente.
        now=time.time()
        missing=[]
        with self.lock:
            for s in symbols:
                c=self.cache.get(s)
                if c and now-c[1] < CACHE_SECONDS:
                    out[s]=c[0]
                else:
                    missing.append(s)
        if not missing:
            return out

        # Yahoo admite múltiples símbolos en el endpoint de quote.
        for attempt in range(2):
            try:
                crumb=self._bootstrap(force=(attempt==1))
                for i in range(0,len(missing),40):
                    batch=missing[i:i+40]
                    self._wait()
                    r=self.s.get(
                        "https://query1.finance.yahoo.com/v7/finance/quote",
                        params={"symbols":",".join(batch),"crumb":crumb},
                        timeout=7,
                    )
                    if r.status_code in (401,403):
                        raise RuntimeError(f"Yahoo HTTP {r.status_code} al consultar cotizaciones")
                    r.raise_for_status()
                    data=r.json()
                    items=(data.get("quoteResponse") or {}).get("result") or []
                    for item in items:
                        q=self._quote_from_item(item)
                        if q:
                            sym=str(item.get("symbol") or "").upper()
                            out[sym]=q
                            with self.lock:
                                self.cache[sym]=(q,time.time())
                if out:
                    return out
            except Exception:
                if attempt==1:
                    break
                continue
        # Fallback: Chart por símbolo, concurrente y con timeout corto.
        def one(symbol):
            try:
                return symbol,self.get_chart(symbol),None
            except Exception as e:
                return symbol,None,str(e)
        with ThreadPoolExecutor(max_workers=16) as ex:
            for sym,q,err in ex.map(one,missing):
                if q:
                    out[sym]=q
        return out

    def get_daily_changes(self, symbols):
        """Obtiene la variación diaria de Yahoo sin depender del endpoint de quote/crumb.

        Usa el endpoint Chart público de Yahoo: precio actual (regularMarketPrice)
        frente al cierre previo (previousClose/chartPreviousClose). Para Londres
        normaliza GBp/GBX a GBP. Se usa específicamente para SUBIDAS/BAJADAS.
        """
        symbols=[str(x).upper().strip() for x in symbols if x]
        if not symbols:
            return {}
        out={}
        now=time.time()
        # Caché propia para que la pantalla pueda actualizarse cada 20 s sin
        # repetir 64 peticiones en cada ciclo.
        if not hasattr(self,'daily_change_cache'):
            self.daily_change_cache={}
        pending=[]
        for sym in symbols:
            c=self.daily_change_cache.get(sym)
            if c and now-c[1] < 20:
                out[sym]=c[0]
            else:
                pending.append(sym)
        def one(symbol):
            try:
                self._wait(0.04)
                url=f"https://query1.finance.yahoo.com/v8/finance/chart/{quote(symbol, safe='.-_')}"
                r=self.s.get(url,params={"range":"5d","interval":"1d","includePrePost":"true","events":"div,splits"},timeout=6)
                r.raise_for_status()
                result=(r.json().get("chart",{}).get("result") or [None])[0]
                if not result:
                    return symbol,None
                meta=result.get("meta") or {}
                price=meta.get("regularMarketPrice")
                prev=meta.get("previousClose") or meta.get("chartPreviousClose")
                # Si Yahoo no entrega alguno de los dos en meta, usamos las dos
                # últimas velas diarias disponibles.
                quote_data=(result.get("indicators",{}).get("quote") or [None])[0] or {}
                closes=[x for x in (quote_data.get("close") or []) if x is not None]
                if price is None and closes:
                    price=closes[-1]
                if prev is None and len(closes)>=2:
                    prev=closes[-2]
                if price is None or prev in (None,0):
                    return symbol,None
                q=normalize_quote_units({
                    "price":float(price),
                    "prev":float(prev),
                    "change":float(price)-float(prev),
                    "pct":(float(price)/float(prev)-1.0)*100.0,
                    "currency":meta.get("currency") or "",
                    "updated":float(meta.get("regularMarketTime") or time.time()),
                    "fetched":time.time(),
                    "source":"Yahoo Finance",
                })
                return symbol,q
            except Exception:
                return symbol,None
        if pending:
            with ThreadPoolExecutor(max_workers=10) as ex:
                for sym,q in ex.map(one,pending):
                    if q:
                        out[sym]=q
                        self.daily_change_cache[sym]=(q,time.time())
        return out

    def get_chart(self,symbol):
        symbol=symbol.upper().strip()
        now=time.time()
        with self.lock:
            cached=self.cache.get(symbol)
            if cached and now-cached[1] < CACHE_SECONDS:
                return cached[0]
        last_error=None
        # Un solo host por intento: si está caído no hacemos 71 x 2 esperas.
        for host in ("query1.finance.yahoo.com","query2.finance.yahoo.com"):
            try:
                self._wait()
                url=f"https://{host}/v8/finance/chart/{quote(symbol, safe='.-_') }"
                r=self.s.get(url,params={
                    "range":"1d","interval":"1m","includePrePost":"true","events":"div,splits"
                },timeout=5)
                if r.status_code in (401,403,429):
                    last_error=RuntimeError(f"Yahoo HTTP {r.status_code}")
                    continue
                r.raise_for_status()
                data=r.json()
                result=(data.get("chart",{}).get("result") or [None])[0]
                if not result:
                    raise ValueError("Yahoo no devolvió datos")
                meta=result.get("meta") or {}
                price=meta.get("regularMarketPrice")
                regular_time=meta.get("regularMarketTime")
                if price is None:
                    quote_data=(result.get("indicators",{}).get("quote") or [None])[0] or {}
                    closes=quote_data.get("close") or []
                    timestamps=result.get("timestamp") or []
                    pairs=[(ts,p) for ts,p in zip(timestamps,closes) if p is not None]
                    if pairs:
                        regular_time,price=pairs[-1]
                if price is None:
                    raise ValueError("Yahoo no devolvió precio")
                prev=meta.get("previousClose") or meta.get("chartPreviousClose")
                q=normalize_quote_units({
                    "price":float(price),"prev":float(prev) if prev is not None else None,
                    "change":(float(price)-float(prev)) if prev is not None else None,
                    "pct":((float(price)/float(prev)-1)*100) if prev else None,
                    "updated":float(regular_time) if regular_time else time.time(),
                    "fetched":time.time(),"source":"Yahoo Finance","currency":meta.get("currency") or "",
                    "market_state":meta.get("marketState") or "","symbol":symbol,
                    "bid":meta.get("bid"),"ask":meta.get("ask"),
                })
                with self.lock:
                    self.cache[symbol]=(q,time.time())
                return q
            except Exception as e:
                last_error=e
        raise last_error or RuntimeError("No se pudo consultar Yahoo Finance")

    @staticmethod
    def _rsi(closes, period=14):
        vals=[float(x) for x in closes if x is not None]
        if len(vals) < period + 1:
            return None
        gains=[]; losses=[]
        for a,b in zip(vals[-(period+1):], vals[-period:]):
            d=b-a
            gains.append(max(d,0.0))
            losses.append(max(-d,0.0))
        avg_gain=sum(gains)/period
        avg_loss=sum(losses)/period
        if avg_loss == 0:
            return 100.0 if avg_gain > 0 else 50.0
        rs=avg_gain/avg_loss
        return 100-(100/(1+rs))

    def get_technicals(self,symbols):
        """Calcula RSI(14) con cierres diarios. Se cachea 10 minutos para no sobrecargar Yahoo."""
        symbols=[str(x).upper().strip() for x in symbols if x]
        out={}
        now=time.time(); missing=[]
        with self.lock:
            for s in symbols:
                c=self.technical_cache.get(s)
                if c and now-c[1] < TECHNICAL_CACHE_SECONDS:
                    out[s]=c[0]
                else:
                    missing.append(s)
        if not missing:
            return out

        def one(symbol):
            last_error=None
            for host in ("query1.finance.yahoo.com","query2.finance.yahoo.com"):
                try:
                    self._wait(0.05)
                    url=f"https://{host}/v8/finance/chart/{quote(symbol, safe='.-_')}"
                    r=self.s.get(url,params={"range":"1y","interval":"1d","events":"div,splits"},timeout=7)
                    if r.status_code in (401,403,429):
                        last_error=RuntimeError(f"Yahoo HTTP {r.status_code}")
                        continue
                    r.raise_for_status()
                    result=((r.json().get("chart") or {}).get("result") or [None])[0]
                    if not result:
                        raise ValueError("Sin histórico")
                    q=((result.get("indicators") or {}).get("quote") or [None])[0] or {}
                    closes=q.get("close") or []
                    return symbol,{"rsi":self._rsi(closes)},None
                except Exception as e:
                    last_error=e
            return symbol,None,str(last_error or "Sin histórico")

        with ThreadPoolExecutor(max_workers=8) as ex:
            for sym,data,err in ex.map(one,missing):
                if data is not None:
                    out[sym]=data
                    with self.lock:
                        self.technical_cache[sym]=(data,time.time())
        return out

    def get_fundamentals(self,symbols):
        """Obtiene sector, próxima fecha de resultados y fecha de dividendo desde Yahoo.
        Se cachea varias horas porque estas fechas no cambian cada minuto.
        """
        symbols=[str(x).upper().strip() for x in symbols if x]
        out={}; now=time.time(); missing=[]
        with self.lock:
            for sym in symbols:
                c=self.fundamental_cache.get(sym)
                if c and now-c[1] < FUNDAMENTAL_CACHE_SECONDS:
                    out[sym]=c[0]
                else:
                    missing.append(sym)

        def one(symbol):
            last_error=None
            for host in ("query1.finance.yahoo.com","query2.finance.yahoo.com"):
                try:
                    self._wait(0.06)
                    crumb=self._bootstrap()
                    url=f"https://{host}/v10/finance/quoteSummary/{quote(symbol,safe='.-_')}"
                    modules="assetProfile,calendarEvents,summaryDetail"
                    r=self.s.get(url,params={"modules":modules,"crumb":crumb},timeout=7)
                    if r.status_code in (401,403,429):
                        last_error=RuntimeError(f"Yahoo HTTP {r.status_code}")
                        continue
                    r.raise_for_status()
                    result=((r.json().get("quoteSummary") or {}).get("result") or [None])[0] or {}
                    profile=result.get("assetProfile") or {}
                    cal=result.get("calendarEvents") or {}
                    detail=result.get("summaryDetail") or {}

                    def tsval(obj):
                        if isinstance(obj,dict):
                            v=obj.get("raw")
                            if v is not None:
                                try:return int(v)
                                except:return None
                        return None

                    earnings=None
                    ed=cal.get("earningsDate")
                    if isinstance(ed,list) and ed:
                        earnings=tsval(ed[0]) or (tsval(ed[1]) if len(ed)>1 else None)
                    elif isinstance(ed,dict):
                        earnings=tsval(ed)

                    exdiv=tsval(cal.get("exDividendDate"))
                    paydiv=tsval(cal.get("dividendDate"))
                    data={
                        "sector":profile.get("sector") or "",
                        "industry":profile.get("industry") or "",
                        "website":profile.get("website") or "",
                        "earnings_date":earnings,
                        "ex_dividend_date":exdiv,
                        "dividend_date":paydiv,
                        "five_year_avg_dividend_yield":tsval(detail.get("fiveYearAvgDividendYield")),
                    }
                    return symbol,data,None
                except Exception as e:
                    last_error=e
            return symbol,None,str(last_error or "Sin fundamentales")

        with ThreadPoolExecutor(max_workers=8) as ex:
            for sym,data,err in ex.map(one,missing):
                if data is not None:
                    out[sym]=data
                    with self.lock:
                        self.fundamental_cache[sym]=(data,time.time())
        return out

    def get_screener_symbols(self, screen_ids=None, count=250):
        """Obtiene candidatos de varios screeners públicos de Yahoo Finance."""
        screen_ids=screen_ids or ["undervalued_growth_stocks","undervalued_large_caps","most_actives","day_losers","recent_52_week_lows","aggressive_small_caps"]
        out={}
        for sid in screen_ids:
            now=time.time(); cached=self.screener_cache.get(sid)
            if cached and now-cached[1] < SCANNER_CACHE_SECONDS:
                items=cached[0]
            else:
                items=[]
                try:
                    self._wait(0.05)
                    r=self.s.get("https://query1.finance.yahoo.com/v1/finance/screener/predefined/saved",params={"scrIds":sid,"count":count},timeout=8)
                    if r.status_code in (401,403,429): raise RuntimeError(f"Yahoo HTTP {r.status_code}")
                    r.raise_for_status()
                    data=r.json(); result=((data.get("finance") or {}).get("result") or [None])[0] or {}
                    for item in result.get("quotes") or []:
                        sym=str(item.get("symbol") or "").upper().strip()
                        if not sym or "^" in sym: continue
                        items.append({"symbol":sym,"name":item.get("longName") or item.get("shortName") or sym,"exchange":item.get("exchange") or item.get("fullExchangeName") or "","pe":item.get("trailingPE")})
                    self.screener_cache[sid]=(items,time.time())
                except Exception:
                    items=[]
            for item in items: out[item["symbol"]]=item
        return list(out.values())

    def scan_low_pe_oversold(self, force=False):
        """Escáner: PER <=20, RSI 25-35 y precio < SMA200. Devuelve hasta 50."""
        now=time.time(); cached=DATA.get("scanner") or {}
        if not force and cached.get("updated") and now-cached["updated"] < SCANNER_CACHE_SECONDS: return cached
        candidates=self.get_screener_symbols(count=250)
        portfolio={str(r.get("yahoo_symbol") or xtb_to_yahoo(r.get("ticker"))).upper() for r in (DATA.get("rows") or [])}
        candidates=[x for x in candidates if x["symbol"].upper() not in portfolio]
        syms=[x["symbol"] for x in candidates]; quotes=self.get_many(syms); filtered=[]
        for x in candidates:
            q=quotes.get(x["symbol"])
            if not q: continue
            pe=q.get("trailingPE")
            if pe is None or pe<=0 or pe>20: continue
            item=dict(x); item.update({"price":q.get("price"),"pct":q.get("pct"),"currency":q.get("currency") or "","pe":pe,"forward_pe":q.get("forwardPE"),"sma200":q.get("twoHundredDayAverage"),"min_52w":q.get("fiftyTwoWeekLow"),"max_52w":q.get("fiftyTwoWeekHigh"),"dividend_yield":q.get("dividendYield")}); filtered.append(item)
        filtered=filtered[:SCANNER_MAX_CANDIDATES]
        def one(item):
            sym=item["symbol"]
            for host in ("query1.finance.yahoo.com","query2.finance.yahoo.com"):
                try:
                    self._wait(0.04); url=f"https://{host}/v8/finance/chart/{quote(sym,safe='.-_')}"
                    r=self.s.get(url,params={"range":"1y","interval":"1d","events":"div,splits"},timeout=6)
                    if r.status_code in (401,403,429): continue
                    r.raise_for_status(); result=((r.json().get("chart") or {}).get("result") or [None])[0]
                    if not result: continue
                    q=((result.get("indicators") or {}).get("quote") or [None])[0] or {}; vals=[float(v) for v in (q.get("close") or []) if v is not None]
                    if len(vals)<200: return None
                    out=dict(item); out["rsi"]=self._rsi(vals); out["sma200_calc"]=sum(vals[-200:])/200; return out
                except Exception: pass
            return None
        results=[]
        with ThreadPoolExecutor(max_workers=12) as ex:
            for r in ex.map(one,filtered):
                if not r: continue
                price=r.get("price"); sma=r.get("sma200_calc") or r.get("sma200"); rsi=r.get("rsi"); pe=r.get("pe")
                if price is None or sma is None or rsi is None or pe is None: continue
                below=price<sma; strict=(pe<=20 and 25<=rsi<=35 and below)
                r.update({"below_sma200":below,"match":strict,"distance":abs(rsi-30)+max(0,pe-12)*0.25+(0 if below else 20)})
                results.append(r)
        strict=sorted([r for r in results if r["match"]],key=lambda r:(r["distance"],r["pe"],abs(r["rsi"]-30)))
        near=sorted(results,key=lambda r:(r["distance"],r["pe"],abs(r["rsi"]-30)))
        chosen=[]; seen=set()
        for r in strict+near:
            if r["symbol"] in seen: continue
            chosen.append(r); seen.add(r["symbol"])
            if len(chosen)>=SCANNER_TARGET: break
        return {"updated":time.time(),"rows":chosen,"strict_count":len(strict),"target":SCANNER_TARGET,"criteria":{"pe_max":20,"rsi_min":25,"rsi_max":35,"below_sma200":True},"source":"Yahoo Finance"}

    def get(self,symbol):
        return self.get_many([symbol]).get(symbol) or self.get_chart(symbol)




# ============================================================================
# TRADINGVIEW — precios, CAMBIO, RSI(14) y SMA 200 de la cartera
# ============================================================================
TV_QUOTE_CACHE_SECONDS=15
TV_SYMBOL_CACHE_SECONDS=86400

class TradingView:
    US_EXCHANGES={'NASDAQ','NYSE','AMEX','BATS','CBOE','IEX','NYSEARCA','NYSEMKT'}
    DIRECT_SYMBOLS={
        'BAM1.US':'NYSE:BAM',
        'MPW.US':'NYSE:MPT',
        'MPT.US':'NYSE:MPT',
    }
    """Lee datos del screener público de TradingView.

    TradingView no ofrece una API general de market-data para webs externas,
    por lo que aquí se usa su endpoint público del screener para los símbolos
    de la cartera. Se resuelve primero EXCHANGE:TICKER y después se consulta
    precio, cambio, RSI y SMA200 en lote por mercado.
    """
    EXCHANGE_HINTS={
        '.UK':'LSE', '.ES':'BME', '.DE':'XETRA', '.FR':'EURONEXT', '.IT':'MIL',
        '.NL':'EURONEXT', '.BE':'EURONEXT', '.PT':'EURONEXT', '.CH':'SIX',
        '.AT':'VIE', '.DK':'OMXCOP', '.SE':'OMXSTO', '.NO':'OSL', '.FI':'OMXHEX',
        '.IE':'EURONEXT', '.GR':'ATHEX',
    }
    MARKET_BY_EXCHANGE={
        'NASDAQ':'america','NYSE':'america','AMEX':'america','NYSEARCA':'america',
        'BATS':'america','CBOE':'america','IEX':'america','LSE':'uk',
        'XETRA':'europe','FWB':'europe','BME':'europe','MIL':'europe',
        'EURONEXT':'europe','SIX':'europe','VIE':'europe','OMXCOP':'europe',
        'OMXSTO':'europe','OSL':'europe','OMXHEX':'europe','IRISH':'europe',
        'ATHEX':'europe','GETTEX':'europe','TRADEGATE':'europe',
    }
    def __init__(self):
        self.s=requests.Session()
        self.s.headers.update({
            'User-Agent':UA,
            'Accept':'application/json,text/plain,*/*',
            'Accept-Language':'en-US,en;q=0.9',
            'Origin':'https://www.tradingview.com',
            'Referer':'https://www.tradingview.com/',
            'Content-Type':'application/json',
        })
        self.lock=threading.Lock()
        self.symbol_cache={}
        self.quote_cache={}

    @staticmethod
    def _root_for_search(ticker):
        t=str(ticker or '').strip().upper()
        if '.' in t:
            return t.split('.')[0]
        return t

    @classmethod
    def _market_for(cls, exchange, ticker=''):
        ex=str(exchange or '').upper().strip().split()[0]
        if ex in cls.MARKET_BY_EXCHANGE:
            return cls.MARKET_BY_EXCHANGE[ex]
        t=str(ticker or '').upper()
        if t.endswith('.US'):
            return 'america'
        if t.endswith('.UK'):
            return 'uk'
        return 'europe'

    @staticmethod
    def _score_symbol(item, root, hint=''):
        sym=str(item.get('symbol') or '').upper().strip()
        desc=str(item.get('description') or '').upper()
        exchange=str(item.get('exchange') or '').upper().split()[0]
        score=0
        if sym == root: score += 100
        if str(item.get('full_name') or '').upper().endswith(':'+root): score += 95
        if hint and exchange == hint: score += 50
        if item.get('is_primary_listing'): score += 15
        typ=str(item.get('type') or '').lower()
        if typ in ('stock','fund','dr','etf'): score += 5
        if sym == '': score -= 100
        if root in desc: score += 2
        return score

    def _search_symbol(self, ticker):
        now=time.time(); key=str(ticker or '').upper().strip()
        direct=self.DIRECT_SYMBOLS.get(key)
        if direct:
            ex,sym=direct.split(':',1)
            resolved={'full_name':direct,'exchange':ex,'symbol':sym,'description':'','currency':'','market':self._market_for(ex,key),'logoid':''}
            with self.lock: self.symbol_cache[key]=(resolved,time.time())
            return resolved
        with self.lock:
            cached=self.symbol_cache.get(key)
            if cached and now-cached[1] < TV_SYMBOL_CACHE_SECONDS:
                return cached[0]
        root=self._root_for_search(key)
        hint=self.EXCHANGE_HINTS.get('.'+key.split('.')[-1]) if '.' in key else ''
        params={
            'text':root,'hl':'0','exchange':hint or '','lang':'en',
            'search_type':'undefined','domain':'production','enable_grouping':'true'
        }
        try:
            r=self.s.get('https://symbol-search.tradingview.com/symbol_search/v3/',params=params,timeout=8)
            r.raise_for_status()
            data=r.json() or {}
            items=data.get('symbols') or []
            if not items:
                # Segundo intento: sin filtro de bolsa para captar ETFs/ETPs.
                params['exchange']=''
                r=self.s.get('https://symbol-search.tradingview.com/symbol_search/v3/',params=params,timeout=8)
                r.raise_for_status(); items=(r.json() or {}).get('symbols') or []
            if not items:
                raise ValueError('TradingView no encontró el símbolo')
            # XTB .US debe resolverse preferentemente a listados de EE. UU.;
            # evita seleccionar por accidente ADR/OTC/derivados con el mismo root.
            if key.endswith('.US'):
                us_items=[x for x in items if str(x.get('exchange') or '').upper().split()[0] in self.US_EXCHANGES]
                if us_items: items=us_items
            if key.endswith('.UK'):
                uk_items=[x for x in items if str(x.get('exchange') or '').upper().split()[0] in ('LSE','LSIN')]
                if uk_items: items=uk_items
            best=max(items,key=lambda x:self._score_symbol(x,root,hint))
            ex=str(best.get('exchange') or '').upper().split()[0]
            symbol=str(best.get('symbol') or root).upper().strip()
            full_name=str(best.get('full_name') or best.get('prefix') or '').strip()
            if ':' not in full_name:
                full_name=f'{ex}:{symbol}' if ex else symbol
            resolved={
                'full_name':full_name,
                'exchange':ex,
                'symbol':symbol,
                'description':best.get('description') or '',
                'currency':best.get('currency_code') or '',
                'market':self._market_for(ex,key),
                'logoid':best.get('logoid') or '',
            }
            with self.lock:
                self.symbol_cache[key]=(resolved,time.time())
            return resolved
        except Exception as e:
            with self.lock:
                self.symbol_cache[key]=(None,time.time())
            return None

    def resolve_many(self,tickers):
        out={}; tickers=[str(x).upper().strip() for x in tickers if x]
        missing=[]
        now=time.time()
        with self.lock:
            for t in tickers:
                c=self.symbol_cache.get(t)
                if c and now-c[1] < TV_SYMBOL_CACHE_SECONDS:
                    out[t]=c[0]
                else:
                    missing.append(t)
        if missing:
            def one(t): return t,self._search_symbol(t)
            with ThreadPoolExecutor(max_workers=8) as ex:
                for t,item in ex.map(one,missing):
                    out[t]=item
        return out

    def _scan(self, market, tickers):
        if not tickers:
            return {}
        cols=['name','description','logoid','close','change','change_abs','RSI','SMA200','RSI[1]']
        payload={
            'filter':[],
            'options':{'lang':'en'},
            'symbols':{'tickers':tickers,'query':{'types':[]}},
            'columns':cols,
            'interval':'1d',
            'range':[0,len(tickers)]
        }
        url=f'https://scanner.tradingview.com/{market}/scan'
        try:
            last=None
            for _ in range(2):
                try:
                    r=self.s.post(url,json=payload,timeout=12)
                    r.raise_for_status(); data=r.json() or {}; break
                except Exception as e:
                    last=e; data={}
                    time.sleep(0.25)
            out={}
            for item in data.get('data') or []:
                full=str(item.get('s') or '').upper().strip()
                vals=item.get('d') or []
                row=dict(zip(cols,vals))
                if full: out[full]=row
            return out
        except Exception:
            return {}

    def _one_symbol(self, full_name, market):
        try:
            return self._scan(market, [full_name]).get(str(full_name).upper())
        except Exception:
            return None

    def get_full_many(self, items):
        """Obtiene datos de TradingView para símbolos completos EXCHANGE:TICKER."""
        out={}
        groups={}
        for key, full_name in items.items():
            full=str(full_name or '').upper().strip()
            if not full or ':' not in full:
                continue
            ex=full.split(':',1)[0]
            market={
                'NASDAQ':'america','NYSE':'america','AMEX':'america','BATS':'america','CBOE':'america',
                'IEX':'america','NYSEARCA':'america','NYSEMKT':'america','SP':'america','TVC':'america',
                'LSE':'uk','XETRA':'europe','FWB':'europe','BME':'europe','MIL':'europe','EURONEXT':'europe',
                'SIX':'europe','VIE':'europe','OMXCOP':'europe','OMXSTO':'europe','OSL':'europe','OMXHEX':'europe',
                'IRISH':'europe','ATHEX':'europe','COINBASE':'crypto','BINANCE':'crypto','BITSTAMP':'crypto',
                'FX':'forex','FX_IDC':'forex','OANDA':'forex','FOREXCOM':'forex'
            }.get(ex,'america')
            groups.setdefault(market,[]).append((key,full))
        for market,pairs in groups.items():
            names=[full for _,full in pairs]
            batch=self._scan(market,names)
            for key,full in pairs:
                raw=batch.get(full) or self._one_symbol(full,market)
                if not raw:
                    continue
                try:
                    price=raw.get('close')
                    if price is None: continue
                    out[key]={
                        'price':float(price),
                        'pct':float(raw.get('change')) if raw.get('change') is not None else None,
                        'change':float(raw.get('change_abs')) if raw.get('change_abs') is not None else None,
                        'name':raw.get('description') or raw.get('name') or full.split(':',1)[-1],
                        'rsi':float(raw.get('RSI')) if raw.get('RSI') is not None else None,
                        'rsi_prev':float(raw.get('RSI[1]')) if raw.get('RSI[1]') is not None else None,
                        'sma200':float(raw.get('SMA200')) if raw.get('SMA200') is not None else None,
                        'tv_symbol':full,
                        'tv_exchange':full.split(':',1)[0],
                        'tv_market':market,
                        'logoid':raw.get('logoid'),
                        'source':'TradingView',
                        'fetched':time.time(),
                    }
                except Exception:
                    continue
        return out

    def get_many(self, tickers):
        tickers=[str(x).upper().strip() for x in tickers if x]
        out={}
        if not tickers: return out
        now=time.time(); missing=[]
        with self.lock:
            for t in tickers:
                c=self.quote_cache.get(t)
                if c and now-c[1] < TV_QUOTE_CACHE_SECONDS:
                    out[t]=c[0]
                else:
                    missing.append(t)
        if not missing: return out

        resolved=self.resolve_many(missing)
        groups={}
        for t in missing:
            item=resolved.get(t)
            if item:
                groups.setdefault(item.get('market') or 'europe',[]).append((t,item))

        for market,pairs in groups.items():
            tv_tickers=[p[1]['full_name'] for p in pairs]
            batch=self._scan(market,tv_tickers)
            for t,item in pairs:
                raw=batch.get(item['full_name'].upper())
                if raw is None:
                    raw=self._one_symbol(item['full_name'],market)
                if not raw:
                    continue
                try:
                    price=raw.get('close')
                    if price is None:
                        continue
                    logoid=raw.get('logoid') or item.get('logoid') or ''
                    q={
                        'price':float(price),
                        'pct':float(raw.get('change')) if raw.get('change') is not None else None,
                        'change':float(raw.get('change_abs')) if raw.get('change_abs') is not None else None,
                        'rsi':float(raw.get('RSI')) if raw.get('RSI') is not None else None,
                        'rsi_prev':float(raw.get('RSI[1]')) if raw.get('RSI[1]') is not None else None,
                        'sma200':float(raw.get('SMA200')) if raw.get('SMA200') is not None else None,
                        'tv_symbol':item['full_name'],
                        'tv_exchange':item.get('exchange') or '',
                        'tv_market':market,
                        'logoid':logoid,
                        'source':'TradingView',
                        'rsi_period':14,
                        'rsi_timeframe':'1D',
                        'sma200_timeframe':'1D',
                        'fetched':time.time(),
                    }
                    if logoid:
                        q['logo_url']='https://s3-symbol-logo.tradingview.com/'+str(logoid).lstrip('/')+'.svg'
                    out[t]=q
                    with self.lock:
                        self.quote_cache[t]=(q,time.time())
                except Exception:
                    continue
        return out

TV=TradingView()

# ============================================================================
# GOOGLE FINANCE — precios de la primera línea
# ============================================================================
GF_CACHE_SECONDS=20

class GoogleFinance:
    # Símbolos que Google Finance reconoce realmente en sus páginas públicas.
    SYMBOLS={
        'btc':'BTC-USD',
        'sp500':'.INX:INDEXSP',
        'nasdaq':'.IXIC:INDEXNASDAQ',
        'vix':'VIX:INDEXCBOE',
        'eurusd':'USD-EUR',
    }
    LABELS={
        'btc':'Bitcoin / United States Dollar',
        'sp500':'.INX:INDEXSP',
        'nasdaq':'.IXIC:INDEXNASDAQ',
        'vix':'VIX:INDEXCBOE',
        'eurusd':'USD / EUR',
    }
    def __init__(self):
        self.s=requests.Session()
        self.s.headers.update({'User-Agent':UA,'Accept-Language':'en-US,en;q=0.9'})
        self.cache={}
        self.lock=threading.Lock()

    @staticmethod
    def _num(txt):
        if txt is None: return None
        x=str(txt).strip().replace('$','').replace('€','').replace('£','').replace('%','').replace('−','-').replace(' ','')
        # Google puede devolver 85,698.60 o 85.698,60 según idioma.
        if ',' in x and '.' in x:
            if x.rfind(',') > x.rfind('.'): x=x.replace('.','').replace(',','.')
            else: x=x.replace(',','')
        elif ',' in x:
            tail=x.rsplit(',',1)[-1]
            x=x.replace(',','.') if len(tail) in (1,2) else x.replace(',','')
        try: return float(x)
        except Exception: return None

    @staticmethod
    def _plain(html):
        # Quitamos etiquetas/script/style y normalizamos espacios. Esto evita
        # depender de las clases CSS internas de Google Finance, que cambian.
        html=re.sub(r'<script\b[^>]*>.*?</script>', ' ', html, flags=re.I|re.S)
        html=re.sub(r'<style\b[^>]*>.*?</style>', ' ', html, flags=re.I|re.S)
        txt=re.sub(r'<[^>]+>', ' ', html)
        txt=html_lib.unescape(txt)
        return re.sub(r'\s+',' ',txt).strip()

    def get_one(self,key):
        now=time.time()
        with self.lock:
            c=self.cache.get(key)
            if c and now-c[1] < GF_CACHE_SECONDS: return c[0]
        sym=self.SYMBOLS.get(key)
        if not sym: return None
        try:
            url='https://www.google.com/finance/beta/quote/'+quote(sym,safe=':.-_')+'?hl=en'
            r=self.s.get(url,timeout=12)
            r.raise_for_status()
            plain=self._plain(r.text)
            label=self.LABELS[key]
            pos=plain.find(label)
            window=plain[pos:pos+900] if pos>=0 else plain[:2000]

            # El formato visible de Google es: nombre/símbolo, PRECIO,
            # flecha, CAMBIO %, (CAMBIO ABS), Today.
            nums=re.findall(r'(?<![A-Za-z])[-+]?\d[\d,.]*(?:\d)?',window)
            price=None; pct=None; change=None
            for raw in nums:
                n=self._num(raw)
                if n is None: continue
                # Ignorar años/horas/52-week values; el primer número después
                # del identificador es el precio actual.
                if price is None and not (1900 <= n <= 2100):
                    price=n
                    continue
                if price is not None and pct is None:
                    # El % suele aparecer después del precio y antes del cambio.
                    m=re.search(re.escape(raw)+r'\s*%|[+-]?[\d,.]+\s*%',window)
                    if m and abs(n) <= 100: pct=n
                    elif pct is None and abs(n) <= 100 and '%' in window[max(0,window.find(raw)-20):window.find(raw)+30]: pct=n
                    if pct is not None: break
            # Regex específico para porcentaje visible tras el precio.
            if price is not None:
                tail=window[window.find(str(price).replace('.',',')):] if str(price).replace('.',',') in window else window
                pm=re.search(r'([+-]?\d[\d,.]*)\s*%',tail)
                if pm: pct=self._num(pm.group(1))
            if price is None:
                return None
            q={'price':price,'pct':pct,'change':change,'updated':time.time(),'source':'Google Finance','symbol':sym}
            with self.lock: self.cache[key]=(q,time.time())
            return q
        except Exception:
            return None

    def get_many(self):
        return {k:q for k in self.SYMBOLS if (q:=self.get_one(k))}

GF=GoogleFinance()

Y=Yahoo()
DATA={"rows":[],"updated":0,"file":HISTORY.name,"error":None,"busy":False,"refreshing":False,"technical_refreshing":False,"scanner_refreshing":False,"scanner_message":"","message":"","market":{},"scanner":{"updated":0,"rows":[],"strict_count":0,"target":SCANNER_TARGET},"cash_available":None,"xtb_portfolio_metrics":{"value":None,"pnl":None},"sectors":[]}

# ============================================================================
# SECTORES WALL STREET — ETFs SPDR sectoriales + S&P 500 + VIX
# ============================================================================
SECTOR_ETFS=[
    ("Comunicación","XLC"),
    ("Discrecional","XLY"),
    ("Ciclico","XLP"),
    ("Energía","XLE"),
    ("Financieros","XLF"),
    ("Salud","XLV"),
    ("Industriales","XLI"),
    ("Materiales","XLB"),
    ("Bienes Raíces","XLRE"),
    ("Tecnología","XLK"),
    ("Utilities","XLU"),
]

def fetch_sector_rows(market):
    """Devuelve la lista de filas para la tabla de sectores del dashboard:
    los 11 ETF sectoriales SPDR + S&P 500 + VIX, TODOS con precio y
    variación diaria en vivo desde TradingView (misma fuente exacta que
    BAJADAS/SUBIDAS), para evitar valores incorrectos como los que a
    veces devolvía Google Finance para el S&P 500."""
    tv_keys={t+'.US':t for _,t in SECTOR_ETFS}
    try:
        quotes=TV.get_many(list(tv_keys.keys()))
    except Exception:
        quotes={}
    try:
        idx=TV.get_full_many({"sp500":"SP:SPX","vix":"CBOE:VIX"})
    except Exception:
        idx={}
    rows=[]
    for name,t in SECTOR_ETFS:
        q=quotes.get(t+'.US') or {}
        rows.append({
            "sector":name,
            "ticker":t,
            "price":q.get("price"),
            "pct":q.get("pct"),
            "kind":"sector",
        })
    sp=idx.get("sp500") or market.get("sp500") or {}
    vix=idx.get("vix") or market.get("vix") or {}
    rows.append({"sector":"SP 500","ticker":".INX","price":sp.get("price"),"pct":sp.get("pct"),"kind":"index"})
    rows.append({"sector":"VOLATILITY","ticker":"VIX","price":vix.get("price"),"pct":vix.get("pct"),"kind":"vix"})
    return rows


def parse_price(comment):
    if comment is None:
        return None
    m=re.search(r"@\s*([0-9]+(?:[.,][0-9]+)?)",str(comment))
    if not m:
        return None
    return float(m.group(1).replace(",","."))


def _norm_header(v):
    """Normaliza encabezados de XTB para aceptar pequeñas variaciones."""
    import re
    s='' if v is None else str(v).strip().lower()
    s=re.sub(r'\s+', ' ', s)
    return s


def _find_col(headers, aliases):
    """Devuelve el nombre real de una columna buscando aliases normalizados."""
    m={_norm_header(h):h for h in headers if h is not None and str(h).strip()}
    for a in aliases:
        aa=_norm_header(a)
        if aa in m:
            return m[aa]
    # fallback: coincidencia por fragmento
    for h in headers:
        nh=_norm_header(h)
        for a in aliases:
            aa=_norm_header(a)
            if aa and (aa in nh or nh in aa):
                return h
    return None


def _find_header_row(df, required_alias_groups, max_rows=100):
    """Encuentra una fila de cabecera aunque XTB añada títulos antes de la tabla."""
    import pandas as pd
    best=None
    for i in range(min(max_rows, len(df))):
        vals=[x for x in df.iloc[i].tolist() if not pd.isna(x)]
        score=0
        for aliases in required_alias_groups:
            if _find_col(vals, aliases) is not None:
                score+=1
        if best is None or score>best[0]:
            best=(score,i,[str(x).strip() if not pd.isna(x) else '' for x in df.iloc[i].tolist()])
    return best if best and best[0]>=len(required_alias_groups)-1 else None


def _parse_trade_comment(comment):
    """Devuelve (cantidad, precio, signo) de comentarios OPEN/CLOSE BUY de XTB."""
    if not isinstance(comment, str):
        return None
    txt=comment.strip()
    m=re.search(r'\bOPEN\s+BUY\s+(?:[A-Za-z0-9._\-]+\s+)?([0-9]+(?:\.[0-9]+)?)(?:\s*/\s*[0-9]+(?:\.[0-9]+)?)?\s*@\s*([0-9]+(?:\.[0-9]+)?)', txt, re.I)
    if m:
        return float(m.group(1)), float(m.group(2)), 1
    m=re.search(r'\bCLOSE\s+BUY\s+(?:[A-Za-z0-9._\-]+\s+)?([0-9]+(?:\.[0-9]+)?)(?:\s*/\s*[0-9]+(?:\.[0-9]+)?)?\s*@\s*([0-9]+(?:\.[0-9]+)?)', txt, re.I)
    if m:
        return float(m.group(1)), float(m.group(2)), -1
    return None


def _load_from_cash_operations(xl):
    """Reconstruye posiciones abiertas cuando XTB exporta Open Positions como resumen.
    Usa las operaciones OPEN BUY/CLOSE BUY y calcula cantidad y precio medio.
    """
    import pandas as pd
    sheet=None
    for name in xl.sheet_names:
        n=_norm_header(name).replace('_',' ')
        if 'cash operation' in n or 'cash operations' in n or 'operaciones de efectivo' in n:
            sheet=name
            break
    if not sheet:
        return []

    raw=xl.parse(sheet, header=None)
    hit=_find_header_row(raw, [
        ['type', 'tipo'],
        ['ticker', 'symbol', 'símbolo'],
        ['time', 'date', 'fecha', 'hora'],
        ['comment', 'comentario', 'description', 'descripción']
    ])
    if not hit:
        return []

    _, hi, cols=hit
    data=raw.iloc[hi+1:].copy()
    data.columns=cols
    ticker_col=_find_col(cols, ['ticker','symbol','símbolo'])
    type_col=_find_col(cols, ['type','tipo'])
    time_col=_find_col(cols, ['time','date','fecha','hora'])
    comment_col=_find_col(cols, ['comment','comentario','description','descripción'])
    instrument_col=_find_col(cols, ['instrument','instrumento','product','producto'])
    category_col=_find_col(cols, ['category','categoría'])

    books={}
    for _,row in data.iterrows():
        typ='' if not type_col or pd.isna(row.get(type_col)) else str(row.get(type_col)).strip().lower()
        if typ not in ('stock purchase','stock sell','etf purchase','etf sell','purchase','sell'):
            continue
        t=row.get(ticker_col) if ticker_col else None
        parsed=_parse_trade_comment(row.get(comment_col) if comment_col else None)
        if pd.isna(t) or not parsed:
            continue
        ticker=str(t).strip().upper()
        qty,price,sign=parsed
        # Si XTB exporta una venta como "Stock sell", el comentario CLOSE BUY ya
        # lleva el signo correcto. Evitamos procesar operaciones que no sean BUY/CLOSE BUY.
        if sign == 1 and typ not in ('stock purchase','etf purchase','purchase'):
            continue
        if sign == -1 and typ not in ('stock sell','etf sell','sell'):
            continue

        d=books.setdefault(ticker,{
            'qty':0.0,'cost':0.0,'name':'','category':'','currency':''
        })
        d['qty'] += sign*qty
        d['cost'] += sign*qty*price
        if not d['name'] and instrument_col and not pd.isna(row.get(instrument_col)):
            d['name']=str(row.get(instrument_col)).strip()
        if not d['category'] and category_col and not pd.isna(row.get(category_col)):
            d['category']=str(row.get(category_col)).strip().upper()

    out=[]
    for ticker,d in books.items():
        qty=float(d['qty'])
        if qty <= 1e-9:
            continue
        avg=d['cost']/qty if qty else None
        if avg is None or avg <= 0:
            continue
        out.append({
            'ticker':ticker,
            'name':d['name'] or ticker,
            'category':('ETF' if any(k in str(d['category'] or '').upper() for k in ('ETF','ETN','ETC','EXCHANGE TRADED','UCITS','FUND')) else 'STOCK'),
            'volume':qty,
            'open_price':avg,
            'last_buy':avg,
            'last_buy_time':'Precio medio reconstruido desde Cash Operations',
            'ts':0,
            'yahoo_symbol':xtb_to_yahoo(ticker),
            'currency':d['currency'],
            'open':True
        })
    return out


def load_history(path=HISTORY):
    """Carga TODAS las posiciones abiertas declaradas por XTB en Open Positions.

    En este formato de informe de XTB cada posición tiene una fila resumen
    (Type vacío) seguida de sus operaciones BUY. La fila resumen es la fuente
    principal porque ya contiene el volumen, valor actual y P/G que XTB calcula.
    """
    import pandas as pd

    with pd.ExcelFile(path, engine=None) as xl:
        sheets=xl.sheet_names
        candidates=[name for name in sheets
                    if 'open position' in _norm_header(name).replace('_',' ')
                    or 'posiciones abiertas' in _norm_header(name)]
        if not candidates:
            raise ValueError("No he encontrado la hoja 'Open Positions' del informe de XTB.")

        # El informe actual solo tiene una hoja Open Positions; si hubiera varias,
        # usamos la que aparece al final.
        open_sheet=candidates[-1]
        raw=xl.parse(open_sheet, header=None)

        # En el formato actual la cabecera es la fila que contiene Product,
        # Instrument/Position, Ticker, Category, Type, Volume, Value...
        hit=_find_header_row(raw, [
            ['ticker','symbol','símbolo'],
            ['volume','quantity','amount','volumen','cantidad'],
            ['open price','opening price','precio de apertura','openprice']
        ])
        if not hit:
            raise ValueError("La hoja 'Open Positions' no contiene la estructura esperada.")

        _,hi,cols=hit
        data=raw.iloc[hi+1:].copy()
        data.columns=cols

        ticker_col=_find_col(cols,['ticker','symbol','símbolo'])
        volume_col=_find_col(cols,['volume','quantity','amount','volumen','cantidad'])
        open_price_col=_find_col(cols,['open price','opening price','precio de apertura','openprice'])
        category_col=_find_col(cols,['category','categoría','instrument type','type of instrument'])
        type_col=_find_col(cols,['type','tipo'])
        name_col=_find_col(cols,['instrument/position','instrument / position','instrument','position','product','producto'])
        value_col=_find_col(cols,['value','valor','market value','valor de mercado'])
        pnl_col=_find_col(cols,['net profit','net p/l','profit/loss','profit loss','p/l','p&l','p/g'])
        pct_col=_find_col(cols,['net profit %','profit %','p/l %','p/g %'])

        if not ticker_col or not volume_col or not open_price_col:
            raise ValueError("No se encuentran Ticker, Volume y Open Price en Open Positions.")

        # Solo las filas resumen de cada posición: Type vacío.
        out=[]
        for _,row in data.iterrows():
            t=row.get(ticker_col)
            if pd.isna(t) or not str(t).strip():
                continue
            typ='' if not type_col or pd.isna(row.get(type_col)) else str(row.get(type_col)).strip().upper()
            if typ:
                continue

            cat='' if not category_col or pd.isna(row.get(category_col)) else str(row.get(category_col)).strip().upper()
            if 'OPTION' in cat:
                continue

            ticker=str(t).strip().upper()
            # Este CVR de Walgreens ya no es una posición que deba mostrarse
            # en la cartera: se excluye del Excel al cargarlo y no se vuelve a
            # introducir desde el estado anterior.
            if ticker == 'US931CVR0133':
                continue
            try:
                volume=float(row.get(volume_col))
            except Exception:
                continue
            try:
                open_price=float(row.get(open_price_col))
            except Exception:
                continue
            if not pd.notna(volume) or volume<=0 or not pd.notna(open_price) or open_price<=0:
                continue

            name=''
            if name_col and not pd.isna(row.get(name_col)):
                name=str(row.get(name_col)).strip()
            if not name:
                name=ticker

            category='ETF' if any(k in cat for k in ('ETF','ETN','ETC','EXCHANGE TRADED','UCITS','FUND')) else 'STOCK'

            def num(col):
                if not col or pd.isna(row.get(col)): return None
                try: return float(row.get(col))
                except Exception: return None

            excel_value=num(value_col)
            excel_pnl=num(pnl_col)
            excel_pct=num(pct_col)

            out.append({
                'ticker':ticker,
                'name':name,
                'category':category,
                'volume':volume,
                'avg_price':open_price,
                'last_buy':open_price,
                'last_buy_time':'Precio de apertura XTB',
                'ts':0,
                'yahoo_symbol':xtb_to_yahoo(ticker),
                'currency':'',
                'open':True,
                # Estos importes son los que declara XTB en el propio Excel
                # y están expresados en EUR en este informe.
                'excel_value_eur':excel_value,
                'excel_pnl_eur':excel_pnl,
                'excel_pnl_pct':excel_pct,
                # Para DGE.UK/BATS.UK el informe no rellena 'Current price' en
                # la fila resumen, pero el valor EUR y el volumen sí.
                # Por tanto reconstruimos el precio directamente desde el Excel.
                'excel_current_price':((excel_value / volume) if (ticker in ('DGE.UK','BATS.UK') and excel_value is not None and volume > 0) else None),
                'position_value_eur':excel_value,
                'pnl_eur':excel_pnl,
                'pnl_pct':excel_pct,
                'source':'XTB Excel'
            })

        if not out:
            raise ValueError("No he encontrado posiciones abiertas en el Excel de XTB.")

        # ÚLT. COMPRA debe reflejar el precio de la operación de compra MÁS
        # RECIENTE (hoja Cash Operations), no la media ponderada de XTB (MEDIA).
        # Antes 'last_buy' se dejaba igual que 'avg_price' (open_price) y las
        # dos columnas salían idénticas. Aquí lo sobreescribimos cuando
        # encontramos una compra real en Cash Operations.
        try:
            tickers={o['ticker'] for o in out}
            last_buys=_load_last_buys(xl, tickers)
        except Exception:
            last_buys={}
        for o in out:
            lb=last_buys.get(o['ticker'])
            if lb and lb.get('last_buy'):
                o['last_buy']=lb['last_buy']
                o['last_buy_time']=lb['last_buy_time']

        # Orden alfabético como en la aplicación anterior.
        out.sort(key=lambda x:x['name'].lower())
        return out


def _load_last_buys(xl, tickers):
    import pandas as pd
    sheet=None
    for name in xl.sheet_names:
        n=_norm_header(name).replace('_',' ')
        if 'cash operation' in n or 'cash operations' in n or 'operaciones de efectivo' in n:
            sheet=name; break
    if not sheet:return {}
    raw=xl.parse(sheet,header=None)
    hit=_find_header_row(raw,[['ticker','symbol','símbolo'],['type','tipo'],['time','date','fecha','hora'],['comment','comentario','description','descripción']])
    if not hit:return {}
    _,hi,cols=hit; data=raw.iloc[hi+1:].copy(); data.columns=cols
    tc=_find_col(cols,['ticker','symbol','símbolo']); ty=_find_col(cols,['type','tipo'])
    tm=_find_col(cols,['time','date','fecha','hora']); cc=_find_col(cols,['comment','comentario','description','descripción'])
    out={}
    for _,row in data.iterrows():
        t=row.get(tc) if tc else None
        if pd.isna(t):continue
        t=str(t).strip().upper()
        if t not in tickers:continue
        typ='' if not ty or pd.isna(row.get(ty)) else str(row.get(ty)).strip().lower()
        if typ not in ('stock purchase','etf purchase','purchase'):continue
        parsed=_parse_trade_comment(row.get(cc) if cc else None)
        if not parsed:continue
        q,p,sign=parsed
        try:
            d=pd.to_datetime(row.get(tm)); ts=d.timestamp(); dt=d.strftime('%Y-%m-%d %H:%M')
        except Exception:continue
        old=out.get(t)
        if old is None or ts>old['ts']:
            out[t]={'last_buy':p,'last_buy_time':dt,'ts':ts}
    return out

def detect_available_cash(path):
    """Busca saldo disponible declarado por XTB.
    Si el informe no trae una línea de saldo, usa el Total de Cash Operations
    como respaldo, que en estos informes representa el saldo neto del extracto.
    """
    import openpyxl
    try:
        wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
        keys=(
            "available cash","cash available","free cash","available funds",
            "available margin","free margin","free funds","cash balance",
            "balance","fondos disponibles","efectivo disponible","saldo disponible",
            "saldo libre","fondos libres","margen libre"
        )
        for ws in wb.worksheets:
            # read_only puede no exponer correctamente todas las filas en algunos
            # informes de XTB; por eso la búsqueda explícita es solo el primer paso.
            for row in ws.iter_rows():
                vals=list(row)
                for i,cell in enumerate(vals):
                    txt=str(cell.value or "").strip().lower()
                    if not txt or not any(k in txt for k in keys):
                        continue
                    for cand in vals[i+1:i+6]:
                        v=cand.value
                        if isinstance(v,(int,float)) and not isinstance(v,bool):
                            return float(v)
        try:
            wb.close()
        except Exception:
            pass

        # Fallback robusto para el formato XTB actual.
        import pandas as pd
        with pd.ExcelFile(path,engine=None) as xl:
            for name in xl.sheet_names:
                n=str(name).strip().lower().replace('_',' ')
                if 'cash operation' not in n and 'operaciones de efectivo' not in n:
                    continue
                raw=xl.parse(name,header=None)
                hit=_find_header_row(raw,[
                    ['type','tipo'],['ticker','symbol','símbolo'],
                    ['amount','importe','cantidad'],['time','date','fecha','hora']
                ])
                if not hit:
                    continue
                _,hi,cols=hit
                data=raw.iloc[hi+1:].copy(); data.columns=cols
                type_col=_find_col(cols,['type','tipo'])
                amount_col=_find_col(cols,['amount','importe','cantidad'])
                if not type_col or not amount_col:
                    continue
                for _,row in data.iterrows():
                    typ='' if pd.isna(row.get(type_col)) else str(row.get(type_col)).strip().lower()
                    if typ=='total':
                        try:
                            v=float(row.get(amount_col))
                            if pd.notna(v):
                                return v
                        except Exception:
                            pass
        return None
    except Exception:
        return None
    finally:
        try: wb.close()
        except Exception: pass

def _number_from_cell(value):
    """Convierte valores numéricos de XTB a float sin inventar conversiones."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        try:
            return float(value)
        except Exception:
            return None
    txt=str(value).strip()
    if not txt:
        return None
    # Elimina símbolos de moneda/porcentaje y espacios; acepta 1.234,56 y 1234.56.
    txt=txt.replace('\u00a0',' ').strip()
    cleaned=re.sub(r'[^0-9,.-]','',txt)
    if not cleaned or cleaned in ('-','.',','):
        return None
    try:
        if ',' in cleaned and '.' in cleaned:
            # Decide por la última marca decimal.
            if cleaned.rfind(',') > cleaned.rfind('.'):
                cleaned=cleaned.replace('.','').replace(',','.')
            else:
                cleaned=cleaned.replace(',','')
        elif ',' in cleaned:
            # XTB/Excel europeo: 1.234,56 o 123,45.
            parts=cleaned.split(',')
            if len(parts[-1]) in (1,2):
                cleaned=''.join(parts[:-1]).replace('.','')+'.'+parts[-1]
            else:
                cleaned=cleaned.replace(',','')
        return float(cleaned)
    except Exception:
        return None


def _metric_label(text, kind):
    n=_norm_header(text)
    if kind=='value':
        return n in {
            'value','valor','portfolio value','valor cartera','account value',
            'valor de cartera','market value total','total value','valor total'
        } or ('portfolio' in n and 'value' in n)
    if kind=='pnl':
        # XTB tiene también 'Net Profit %'; ese campo NO es el importe P/G.
        if '%' in n or 'percent' in n:
            return False
        return n in {
            'net profit','net p/l','profit/loss','profit loss','p/l','p&l',
            'p&g','p/g','portfolio p/l','portfolio profit/loss','net p&l',
            'ganancia neta','beneficio neto','resultado','resultado neto'
        } or ('net profit' in n) or ('profit/loss' in n)
    return False


def extract_xtb_portfolio_metrics(path):
    """Lee los totales declarados por XTB en el Excel, sin recalcularlos.

    Busca primero filas de resumen/Total en Open Positions y, después, pares
    etiqueta-valor como 'Portfolio Value' / 'Net Profit' presentes en el informe.
    Si XTB no incluye esos totales en el archivo, devuelve None para ese campo.
    """
    import openpyxl
    out={'value':None,'pnl':None}
    try:
        wb=openpyxl.load_workbook(path,data_only=True,read_only=True)
    except Exception:
        return out
    try:
        for ws in wb.worksheets:
            # 1) Fila de cabecera de Open Positions + fila Total.
            rows_iter=ws.iter_rows(values_only=True)
            cached=[]
            for row in rows_iter:
                cached.append(tuple(row))
                if len(cached)>180:
                    cached.pop(0)
            # Para este informe, releemos de forma limitada si el nombre sugiere posiciones.
            is_open='open position' in _norm_header(ws.title).replace('_',' ') or 'posiciones abiertas' in _norm_header(ws.title)
            if is_open:
                all_rows=list(ws.iter_rows(values_only=True))
                for hi,row in enumerate(all_rows[:120]):
                    headers=list(row)
                    value_col=None; pnl_col=None; ticker_col=None
                    for idx,h in enumerate(headers):
                        nh=_norm_header(h)
                        if value_col is None and nh in ('value','valor','market value','valor de mercado','portfolio value'):
                            value_col=idx
                        if pnl_col is None and nh in ('net profit','net p/l','profit/loss','profit loss','p/l','p&l','p/g'):
                            pnl_col=idx
                        if ticker_col is None and nh in ('ticker','symbol','símbolo'):
                            ticker_col=idx
                    if value_col is None or pnl_col is None:
                        continue
                    for data_row in all_rows[hi+1:]:
                        texts=[_norm_header(v) for v in data_row if v is not None]
                        is_total=any(t in ('total','totals','total value','portfolio total','grand total','total portfolio','summary') or 'total' in t for t in texts)
                        if not is_total:
                            # A summary row may have blank ticker and a textual label in another column.
                            if ticker_col is not None and (data_row[ticker_col] is None or str(data_row[ticker_col]).strip()==''):
                                is_total=any('portfolio' in t or 'account' in t for t in texts)
                        if not is_total:
                            continue
                        if out['value'] is None and value_col < len(data_row):
                            out['value']=_number_from_cell(data_row[value_col])
                        if out['pnl'] is None and pnl_col < len(data_row):
                            out['pnl']=_number_from_cell(data_row[pnl_col])
                        if out['value'] is not None and out['pnl'] is not None:
                            return out

            # 2) Etiqueta + valor en la misma fila (resumen del informe).
            for row in ws.iter_rows(values_only=True):
                vals=list(row)
                for i,v in enumerate(vals):
                    if out['value'] is None and _metric_label(v,'value'):
                        for cand in vals[i+1:min(len(vals),i+5)]:
                            n=_number_from_cell(cand)
                            if n is not None:
                                out['value']=n; break
                    if out['pnl'] is None and _metric_label(v,'pnl'):
                        for cand in vals[i+1:min(len(vals),i+5)]:
                            n=_number_from_cell(cand)
                            if n is not None:
                                out['pnl']=n; break
                if out['value'] is not None and out['pnl'] is not None:
                    return out
        return out
    finally:
        try: wb.close()
        except Exception: pass

def fetch_gold_spot():
    response=requests.get(
        "https://api.gold-api.com/price/XAU",
        headers={"User-Agent":UA},
        timeout=8,
    )
    response.raise_for_status()
    data=response.json()
    if data.get("currency")!="USD":
        raise ValueError("Gold API returned a non-USD XAU quote.")
    price=float(data["price"])
    if price<=0:
        raise ValueError("Gold API returned an invalid XAU price.")
    return {
        "price":price,
        "pct":None,
        "change":None,
        "updated":data.get("updatedAt"),
        "source":"Gold API",
        "symbol":"XAU/USD",
    }


MARKET_REFRESH_LOCK=threading.Lock()


def refresh_market_quotes(only_missing=False):
    with MARKET_REFRESH_LOCK:
        previous=DATA.get("market") or {}
        required=("btc","sp500","vix","gold")
        if only_missing and all(
            quote and quote.get("price") is not None
            for quote in (previous.get(key) for key in required)
        ):
            return previous

        tv_symbols={
            "btc":"COINBASE:BTCUSD",
            "sp500":"SP:SPX",
            "nasdaq":"NASDAQ:NDX",
            "vix":"CBOE:VIX",
        }
        yahoo_symbols={
            "btc":"BTC-USD",
            "sp500":"^GSPC",
            "nasdaq":"^IXIC",
            "vix":"^VIX",
        }
        try:
            tv_market=TV.get_full_many(tv_symbols)
        except Exception:
            tv_market={}

        market={}
        for key,symbol in yahoo_symbols.items():
            try:
                quote=Y.get_chart(symbol)
            except Exception:
                quote=tv_market.get(key)
            if not quote and key!="sp500":
                quote=GF.get_one(key)
            if quote and quote.get("price") is not None:
                market[key]={
                    "price":quote.get("price"),
                    "pct":quote.get("pct"),
                    "change":quote.get("change"),
                    "updated":quote.get("updated") or quote.get("fetched"),
                    "source":quote.get("source") or "Yahoo Finance",
                    "symbol":quote.get("symbol") or symbol,
                }
            elif previous.get(key):
                market[key]={**previous[key],"stale":True}

        try:
            quote=fetch_gold_spot()
        except Exception:
            try:
                quote=Y.get_chart("GC=F")
            except Exception:
                quote=None
        if quote and quote.get("price") is not None:
            market["gold"]=quote
        elif previous.get("gold"):
            market["gold"]={**previous["gold"],"stale":True}

        DATA["market"]=market
        return market


def refresh_data():
    rows=DATA.get("rows")
    if rows is None:
        rows=load_history()
    try:
        cash=ledger_cash()
        if cash is None:
            cash=detect_available_cash(HISTORY)
        if cash is not None:
            DATA["cash_available"]=cash
    except Exception:
        pass

    symbols=[r["ticker"] for r in rows if r.get("category")!="CRYPTO"]
    DATA["message"]=f"Consultando TradingView para {len(symbols)} activos…"
    tv_quotes=TV.get_many(symbols)

    # Diageo y BAT: para estas dos posiciones NO usamos el precio de Yahoo ni
    # el de TradingView para valorar la cartera. El precio, valor y P/G salen
    # directamente del Excel de XTB que está dentro de la aplicación.
    excel_price_symbols={
        "DGE.UK",
        "BATS.UK",
    }

    market=refresh_market_quotes()

    # Tabla de sectores Wall Street (11 ETF SPDR + S&P 500 + VIX).
    try:
        DATA["sectors"]=fetch_sector_rows(market)
    except Exception:
        pass

    # Fundamentales (SECTOR, PER, dividendos, fechas) se mantienen de Yahoo.
    yahoo_symbols={t:xtb_to_yahoo(t) for t in symbols}
    yahoo_list=list(yahoo_symbols.values())
    fundamentals=Y.get_fundamentals(yahoo_list)
    # Variación diaria de SUBIDAS/BAJADAS: Yahoo Finance, independiente de
    # TradingView. Esto evita que el panel quede vacío cuando TradingView no
    # entrega change/pct para algún mercado.
    yahoo_daily=Y.get_daily_changes(yahoo_list)
    now=time.time(); ok=0; errors=0; error_examples=[]
    for r in rows:
        if r.get("category")=="CRYPTO":
            _refresh_crypto_row(r)
            ok+=1 if r.get("price") is not None and not r.get("error") else 0
            continue
        t=r["ticker"]
        ys=yahoo_symbols[t]
        threshold=float(r["last_buy"])*0.85
        q=tv_quotes.get(t)
        # Para Diageo y BAT, el precio de referencia sale DIRECTAMENTE del Excel.
        # TradingView/Yahoo no puede sobrescribirlo. RSI/SMA y otros datos técnicos
        # pueden seguir llegando de sus fuentes habituales.
        if t in excel_price_symbols:
            excel_price=r.get("excel_current_price")
            if excel_price is not None:
                q=dict(q or {})
                q.update({
                    "price":float(excel_price),
                    "currency":"GBP",
                    "source":"XTB Excel",
                    "fetched":time.time(),
                })
        if q:
            ok+=1
            price=float(q["price"])
            drop=(price/float(r["last_buy"])-1)*100
            distance=(price/threshold-1)*100
            r.update({
                "price":price,
                "prev":None,
                "change":q.get("change"),
                "pct":q.get("pct"),
                "threshold":threshold,
                "drop_pct":drop,
                "distance_pct":distance,
                "hit":price<=threshold,
                "tv_symbol":q.get("tv_symbol"),
                "tv_exchange":q.get("tv_exchange"),
                "tv_market":q.get("tv_market"),
                "yahoo_symbol":ys,
                "currency":q.get("currency") or r.get("currency") or "",
                "quote_updated":q.get("fetched"),
                "fetched":q.get("fetched"),
                "source":q.get("source") or "TradingView",
                "market_state":q.get("market_state") or "",
                "bid":q.get("bid"),
                "ask":q.get("ask"),
                "min_52w":None,
                "max_52w":None,
                "sma200":q.get("sma200"),
                "sma50":None,
                "rsi":q.get("rsi"),
                "rsi_prev":q.get("rsi_prev"),
                "rsi_period":14,
                "rsi_timeframe":"1D",
                "sma200_timeframe":"1D",
                "logoid":q.get("logoid") or r.get("logoid") or "",
                "logo_url":q.get("logo_url") or r.get("logo_url") or "",
                "per":None,
                "forward_per":None,
                "dividend_yield":None,
                "dividend_rate":None,
                "error":None,
            })
            # Complementamos 52W/PER/Yield/sector desde Yahoo; NO sustituye
            # precio/valor/P&G de DGE y BAT, que quedan fijados al Excel.
            try:
                yq=Y.get(ys)
            except Exception:
                yq=None
            if yq:
                r.update({
                    "min_52w":yq.get("fiftyTwoWeekLow"),
                    "max_52w":yq.get("fiftyTwoWeekHigh"),
                    "per":yq.get("trailingPE"),
                    "forward_per":yq.get("forwardPE"),
                    "dividend_yield":yq.get("dividendYield"),
                    "dividend_rate":yq.get("dividendRate") if yq.get("dividendRate") is not None else yq.get("trailingAnnualDividendRate"),
                    "currency":r.get("currency") or yq.get("currency") or "",
                })
                # SUBIDAS/BAJADAS: usamos siempre la variación diaria de Yahoo
                # cuando está disponible. Esto evita que TradingView devuelva
                # None/una escala distinta y deje los paneles vacíos.
                if yq.get("pct") is not None:
                    r["pct"] = float(yq.get("pct"))
                if yq.get("change") is not None:
                    r["change"] = float(yq.get("change"))
                # Blindaje contra cotizaciones de Londres en peniques: para
                # DGE/BAT el precio mostrado es exactamente valor Excel / acciones.
                if t in excel_price_symbols and r.get("excel_current_price") is not None:
                    r["price"] = float(r["excel_current_price"])
                    r["currency"] = "GBP"
            # Para el panel SUBIDAS/BAJADAS mandan los datos diarios de Yahoo.
            # No tocamos el precio de DGE/BAT, que debe seguir siendo el del Excel.
            yd=yahoo_daily.get(ys) or {}
            if yd.get("pct") is not None:
                r["pct"] = float(yd["pct"])
                r["daily_pct"] = float(yd["pct"])
            if yd.get("change") is not None:
                r["change"] = float(yd["change"])
                r["daily_change"] = float(yd["change"])
            if yd.get("currency"):
                r["daily_currency"] = yd.get("currency")
            # Datos de Movimientos de hoy: TradingView.
            r["tv_name"] = q.get("name") or r.get("name") or r.get("ticker")
            r["tv_pct"] = q.get("pct")
            r["tv_change"] = q.get("change")
            r["tv_price"] = q.get("price")
            f=fundamentals.get(ys) or {}
            r.update(f)
        else:
            errors+=1
            # Conserva el último valor conocido para que el dashboard nunca quede vacío
            # por una caída temporal de TradingView. La fila se marca como no actualizada.
            r.update({
                "threshold":threshold,
                "source":r.get("source") or "TradingView",
                "error":"TradingView no devolvió una actualización en este ciclo",
            })
            yd=yahoo_daily.get(ys) or {}
            if yd.get("pct") is not None:
                r["pct"] = float(yd["pct"]); r["daily_pct"] = float(yd["pct"])
            if yd.get("change") is not None:
                r["change"] = float(yd["change"]); r["daily_change"] = float(yd["change"])
            if yd.get("currency"):
                r["daily_currency"] = yd.get("currency")
            old_price=r.get("price")
            if old_price is not None:
                drop=(float(old_price)/float(r["last_buy"])-1)*100
                distance=(float(old_price)/threshold-1)*100
                r.update({"drop_pct":drop,"distance_pct":distance,"hit":float(old_price)<=threshold})
            if len(error_examples)<3:
                error_examples.append(t)

    # Valor de posiciones y ponderaciones en EUR.
    eurusd=((market.get("eurusd") or {}).get("price") or 1.0)
    fx_usd_eur=(1.0/eurusd) if eurusd else 1.0
    fx_usd={"USD":fx_usd_eur,"EUR":1.0}
    gbp_eur_quote=None
    if gbp_eur_quote and gbp_eur_quote.get("price"):
        # Yahoo devuelve GBPEUR=X directamente en EUR por GBP.
        fx_usd["GBP"]=float(gbp_eur_quote["price"])
    for k in ("gbpusd","chfusd","cadusd","jpyusd"):
        q=market.get(k)
        if q and q.get("price"):
            cur={"gbpusd":"GBP","chfusd":"CHF","cadusd":"CAD","jpyusd":"JPY"}[k]
            fx_usd[cur]=float(q["price"])*fx_usd_eur
    total_eur=0.0
    for r in rows:
        # El PESO debe seguir calculándose aunque una cotización de mercado
        # no esté disponible. El Excel de XTB ya contiene el valor EUR de la
        # posición, por lo que ese importe se usa como respaldo.
        if r.get("excel_value_eur") is not None:
            r["position_value_eur"]=float(r["excel_value_eur"])
            if r.get("excel_pnl_eur") is not None:
                r["pnl_eur"]=float(r.get("excel_pnl_eur") or 0)
            if r.get("excel_pnl_pct") is not None:
                r["pnl_pct"]=float(r.get("excel_pnl_pct"))
            total_eur+=r["position_value_eur"]
            # Si hay precio vivo, conservamos el cálculo vivo de P/G; el valor
            # de posición declarado por XTB sigue siendo la base del PESO.
            if r.get("price") is None:
                continue
        else:
            cur=str(r.get("currency") or "").upper()
            rate=fx_usd.get(cur,1.0)
            avg=float(r.get("avg_price") or 0)
            vol=float(r.get("volume") or 0)
            if r.get("price") is not None:
                price=float(r.get("price") or 0)
                r["position_value_eur"]=price*vol*rate
                r["pnl_eur"]=(price-avg)*vol*rate if avg>0 else None
                r["pnl_pct"]=((price/avg)-1)*100 if avg>0 else None
            elif avg>0 and vol>0:
                # Sin cotización viva ni valor del Excel: usamos MEDIA×ACCIONES
                # como respaldo para que PESO nunca se quede vacío.
                r["position_value_eur"]=avg*vol*rate
            else:
                continue
            total_eur+=r["position_value_eur"]
    # PESO = proporția fiecărei acțiuni din totalul pozițiilor din portofoliu.
    # Se bazează pe valoarea actuală a poziției în EUR (sau pe valoarea XTB
    # din Excel când prețul live nu este disponibil). Astfel, toate acțiunile
    # primesc un procent, iar suma PESO a pozițiilor este 100%.
    total_pnl_eur=sum(float(r.get('pnl_eur') or 0) for r in rows if r.get('pnl_eur') is not None)
    invested_eur=total_eur-total_pnl_eur
    for r in rows:
        v=r.get("position_value_eur")
        r["portfolio_weight"]=(float(v)/total_eur*100.0) if v is not None and total_eur > 0 else None

    # Métricas de cartera en tiempo real: valor de posiciones + cash y P/G
    # latente calculado con las cotizaciones actuales de TradingView.
    cash_now=float(DATA.get("cash_available") or 0)
    live_portfolio_value_eur=total_eur+cash_now
    live_portfolio_pnl_eur=total_pnl_eur
    for r in rows:
        # Variación diaria expresada también en EUR para el panel SUBIDAS/BAJADAS.
        ch=r.get("daily_change") if r.get("daily_change") is not None else r.get("change")
        cur=str(r.get("daily_currency") or r.get("currency") or "").upper()
        rate=fx_usd.get(cur,1.0)
        if ch is not None:
            try: r["change_eur"]=float(ch)*rate
            except Exception: r["change_eur"]=None
        else:
            r["change_eur"]=None
    _save_state()
    DATA.update({
        "rows":rows,"updated":now,"market":market,
        "error":None if ok else "No se ha podido obtener ningún precio desde TradingView.",
        "message":f"TradingView: {ok}/{len(rows)} activos." + (f" Sin precio: {', '.join(error_examples)}" if errors else ""),
        "portfolio_value_eur":live_portfolio_value_eur,
        "portfolio_pnl_eur":live_portfolio_pnl_eur,
        "portfolio_invested_eur":invested_eur,
    })


def refresh_technicals_safe(rows_snapshot):
    # Compatibilidad con versiones anteriores: RSI y SMA200 ya llegan de TradingView.
    DATA["technical_refreshing"]=False


def refresh_scanner_safe(force=False):
    if DATA.get("scanner_refreshing"): return
    DATA["scanner_refreshing"]=True
    try:
        DATA["scanner_message"]="Buscando acciones con PER bajo, RSI≈30 y precio bajo SMA 200…"
        DATA["scanner"]=Y.scan_low_pe_oversold(force=force)
        DATA["scanner_message"]=f"Escáner actualizado: {DATA['scanner'].get('strict_count',0)} coincidencias exactas."
    except Exception as e:
        DATA["scanner_message"]="No se pudo actualizar el escáner: "+str(e)
    finally: DATA["scanner_refreshing"]=False

def refresh_data_safe():
    if DATA.get("refreshing"):
        return
    DATA["refreshing"]=True
    try:
        refresh_data()
    except Exception as e:
        DATA["error"]=str(e)
        DATA["message"]="Error actualizando precios: "+str(e)
    finally:
        DATA["refreshing"]=False



def _cash_operations_from_file(path):
    """Lee solo operaciones de compra/venta del informe XTB y devuelve IDs únicos."""
    import pandas as pd
    with pd.ExcelFile(path, engine=None) as xl:
        sheet=None
        for name in xl.sheet_names:
            n=_norm_header(name).replace('_',' ')
            if 'cash operation' in n or 'cash operations' in n or 'operaciones de efectivo' in n:
                sheet=name; break
        if not sheet:
            return []
        raw=xl.parse(sheet, header=None)
        hit=_find_header_row(raw, [
            ['type','tipo'],['ticker','symbol','símbolo'],
            ['time','date','fecha','hora'],['comment','comentario','description','descripción'],
            ['id','identificador']
        ])
        if not hit:
            return []
        _,hi,cols=hit
        data=raw.iloc[hi+1:].copy(); data.columns=cols
        tc=_find_col(cols,['ticker','symbol','símbolo'])
        ty=_find_col(cols,['type','tipo'])
        tm=_find_col(cols,['time','date','fecha','hora'])
        cc=_find_col(cols,['comment','comentario','description','descripción'])
        ac=_find_col(cols,['amount','importe','cantidad'])
        ic=_find_col(cols,['id','identificador'])
        nc=_find_col(cols,['instrument','instrumento','product','producto'])
        gc=_find_col(cols,['category','categoría'])
        out=[]
        for _,row in data.iterrows():
            typ='' if not ty or pd.isna(row.get(ty)) else str(row.get(ty)).strip().lower()
            if typ not in ('stock purchase','stock sell','etf purchase','etf sell','purchase','sell'):
                continue
            parsed=_parse_trade_comment(row.get(cc) if cc else None)
            if not parsed:
                continue
            ticker='' if not tc or pd.isna(row.get(tc)) else str(row.get(tc)).strip().upper()
            if not ticker:
                continue
            qty,price,sign=parsed
            if sign==1 and typ not in ('stock purchase','etf purchase','purchase'):
                continue
            if sign==-1 and typ not in ('stock sell','etf sell','sell'):
                continue
            rid='' if not ic or pd.isna(row.get(ic)) else str(row.get(ic)).strip()
            # El ID de XTB es la clave de idempotencia; si falta, usamos un hash estable.
            if not rid:
                import hashlib
                rawkey='|'.join(str(row.get(c,'')) for c in (ty,tc,tm,cc,ac))
                rid='fallback-'+hashlib.sha1(rawkey.encode('utf-8')).hexdigest()
            amount=0.0
            if ac:
                try: amount=float(row.get(ac))
                except Exception: amount=0.0
            name=''
            if nc and not pd.isna(row.get(nc)): name=str(row.get(nc)).strip()
            category=''
            if gc and not pd.isna(row.get(gc)): category=str(row.get(gc)).strip().upper()
            out.append({
                'id':rid,'ticker':ticker,'qty':float(qty),'price':float(price),
                'sign':int(sign),'amount':amount,'type':typ,'name':name,'category':category
            })
        return out


def _save_state():
    try:
        STATE_FILE.write_text(json.dumps({
            'rows':DATA.get('rows') or [],
            'cash_available':DATA.get('cash_available'),
            'processed_ids':sorted(list(DATA.get('processed_trade_ids') or [])),
            'xtb_portfolio_metrics':DATA.get('xtb_portfolio_metrics') or {'value':None,'pnl':None},
            'file':DATA.get('file') or HISTORY.name
        },ensure_ascii=False,indent=2),encoding='utf-8')
    except Exception:
        pass


def _load_state():
    if not STATE_FILE.exists():
        return False
    try:
        st=json.loads(STATE_FILE.read_text(encoding='utf-8'))
        rows=st.get('rows')
        if not isinstance(rows,list) or not rows:
            return False
        # Elimina definitivamente el CVR de Walgreens también si venía de un
        # portfolio_state.json de una versión anterior.
        rows=[r for r in rows if str(r.get('ticker','')).upper()!='US931CVR0133']
        if not rows:
            return False
        DATA['rows']=rows
        DATA['cash_available']=st.get('cash_available')
        DATA['processed_trade_ids']=set(str(x) for x in (st.get('processed_ids') or []))
        DATA['xtb_portfolio_metrics']=st.get('xtb_portfolio_metrics') or {'value':None,'pnl':None}
        if DATA['xtb_portfolio_metrics'].get('value') is None or DATA['xtb_portfolio_metrics'].get('pnl') is None:
            try:
                DATA['xtb_portfolio_metrics']=extract_xtb_portfolio_metrics(HISTORY)
            except Exception:
                pass
        DATA['file']=st.get('file') or HISTORY.name
        DATA['message']=f"Cartera guardada cargada: {len(rows)} activos."
        return True
    except Exception:
        return False


def apply_daily_operations(path, filename):
    """Suma/resta operaciones nuevas al libro actual, sin volver a importar toda la cartera."""
    ops=_cash_operations_from_file(path)
    if not ops:
        raise ValueError("No he encontrado compras o ventas en 'Cash Operations' del informe diario.")
    processed=DATA.setdefault('processed_trade_ids',set())
    rows=DATA.get('rows') or []
    by={str(r.get('ticker','')).upper():r for r in rows}
    applied=0; skipped=0; cash_delta=0.0; buy_count=0; sell_count=0
    for op in ops:
        oid=str(op['id'])
        if oid in processed:
            skipped+=1
            continue
        t=op['ticker']; q=float(op['qty']); p=float(op['price']); sign=int(op['sign'])
        if q<=0 or p<=0:
            processed.add(oid); skipped+=1; continue
        r=by.get(t)
        if sign>0:
            if r is None:
                r={
                    'ticker':t,'name':op.get('name') or t,
                    'category':('ETF' if any(k in op.get('category','') for k in ('ETF','ETN','ETC','UCITS','FUND')) else 'STOCK'),
                    'volume':0.0,'avg_price':0.0,'last_buy':p,
                    'last_buy_time':'Operación diaria','ts':0,'yahoo_symbol':xtb_to_yahoo(t),
                    'currency':'','open':True
                }
                rows.append(r); by[t]=r
            oldq=float(r.get('volume') or 0)
            oldavg=float(r.get('avg_price') or r.get('open_price') or 0)
            newq=oldq+q
            r['avg_price']=((oldq*oldavg)+(q*p))/newq if newq else p
            r['open_price']=r['avg_price']
            r['volume']=newq
            r['last_buy']=p
            r['last_buy_time']=str(op.get('type','')).title()
            r['ts']=time.time()
            if not r.get('name') or r.get('name')==t: r['name']=op.get('name') or t
            buy_count+=1
        else:
            if r is None:
                processed.add(oid); skipped+=1; continue
            oldq=float(r.get('volume') or 0)
            newq=max(0.0,oldq-q)
            r['volume']=newq
            # El coste restante mantiene el mismo precio medio: venta no cambia el coste unitario.
            if newq<=1e-9:
                rows.remove(r); by.pop(t,None)
            sell_count+=1
        cash_delta += float(op.get('amount') or 0.0)
        processed.add(oid); applied+=1

    # El importe de Cash Operations está expresado en la divisa de la cuenta.
    if DATA.get('cash_available') is not None:
        DATA['cash_available']=float(DATA['cash_available'])+cash_delta
    DATA['rows']=rows
    DATA['file']=filename
    DATA['updated']=0
    DATA['error']=None
    DATA['scanner']={"updated":0,"rows":[],"strict_count":0,"target":SCANNER_TARGET}
    DATA['scanner_message']=""
    _save_state()
    return applied, skipped, buy_count, sell_count, cash_delta


def ensure_portfolio_metrics():
    """Recalcula los totales con los precios actuales y el efectivo disponible."""
    rows=DATA.get("rows") or []
    position_value=sum(float(r.get("position_value_eur") or 0) for r in rows if r.get("position_value_eur") is not None)
    pnl=sum(float(r.get("pnl_eur") or 0) for r in rows if r.get("pnl_eur") is not None)
    invested=sum(float(r.get("position_value_eur") or 0)-float(r.get("pnl_eur") or 0) for r in rows if r.get("position_value_eur") is not None and r.get("pnl_eur") is not None)
    cash=float(DATA.get("cash_available") or 0)
    value=position_value+cash
    DATA["portfolio_value_eur"]=value
    DATA["portfolio_pnl_eur"]=pnl
    DATA["portfolio_invested_eur"]=invested
    return value,pnl,invested

def payload():
    # Estos son los totales que debe ver la pantalla: precios actuales + efectivo.
    value,pnl,invested=ensure_portfolio_metrics()
    return {
        "ok":True,
        "rows":DATA["rows"],
        "updated":DATA["updated"],
        "file":DATA["file"],
        "error":DATA["error"],
        "busy":DATA.get("busy",False),
        "refreshing":DATA.get("refreshing",False),
        "technical_refreshing":DATA.get("technical_refreshing",False),
        "scanner_refreshing":DATA.get("scanner_refreshing",False),
        "scanner_message":DATA.get("scanner_message","") ,
        "scanner":DATA.get("scanner",{}),
        "message":DATA.get("message",""),
        "refresh_seconds":REFRESH_SECONDS,
        "market":DATA.get("market",{}),
        "sectors":DATA.get("sectors",[]),
        "cash_available":DATA.get("cash_available"),
        "portfolio_value_eur":value,
        "portfolio_pnl_eur":pnl,
        "portfolio_invested_eur":invested,
        "xtb_portfolio_metrics":DATA.get("xtb_portfolio_metrics") or {"value":None,"pnl":None},
    }


def import_bytes(raw, filename):
    with tempfile.TemporaryDirectory() as td:
        paths=_unpack_reports(raw,filename,td)
        led=_ledger_ingest_paths(paths)
        stock,crypto_rows=_classify_reports(paths)
        if not crypto_rows:
            # Si el archivo no trae crypto, conservamos las posiciones crypto actuales.
            crypto_rows=[r for r in (DATA.get("rows") or []) if r.get("category")=="CRYPTO"]
        led_msg=" Libro histórico: "+", ".join(f"{n} (+{c} operaciones, +{x} cerradas)" for n,a,c,x in led)+"."
        if not stock:
            _merge_crypto_rows(crypto_rows)
            _save_state()
            DATA["updated"]=0; DATA["error"]=None
            DATA["message"]=f"Crypto actualizado: {len(crypto_rows)} posiciones."+led_msg
            return DATA["rows"]
        preferred=[p for n,p in stock if n.lower().startswith("eur_")]
        hp=preferred[0] if preferred else stock[0][1]
        rows=load_history(hp)
        rows=rows+crypto_rows
        detected_cash=detect_available_cash(hp)
        _lc=ledger_cash()
        if _lc is not None:
            detected_cash=_lc
        extracted_metrics=extract_xtb_portfolio_metrics(hp)
        if not rows:
            raise ValueError("No he encontrado compras de acciones/ETF en 'Cash Operations'. Comprueba que el ZIP contiene el informe de XTB correcto.")
        HISTORY.write_bytes(hp.read_bytes())
    DATA["rows"]=rows
    DATA["cash_available"]=detected_cash
    DATA["xtb_portfolio_metrics"]=extracted_metrics
    DATA["file"]=filename
    # Una importación completa establece una nueva base; todas las operaciones
    # que ya contiene el Excel quedan marcadas para no volver a sumarlas.
    try:
        base_ops=_cash_operations_from_file(HISTORY)
        DATA["processed_trade_ids"]=set(str(o["id"]) for o in base_ops)
    except Exception:
        DATA["processed_trade_ids"]=set()
    _save_state()
    DATA["updated"]=0
    DATA["error"]=None
    DATA["scanner"]={"updated":0,"rows":[],"strict_count":0,"target":SCANNER_TARGET}
    DATA["scanner_message"]=""
    DATA["message"]=f"Importado correctamente: {len(rows)} activos ({len(crypto_rows)} crypto). Obteniendo precios actuales…"+led_msg
    return rows


# ---------------------------------------------------------------------------
# Libro histórico (ledger.json): guarda TODAS las operaciones de efectivo y
# posiciones cerradas de todos los Excel importados (acciones y crypto), sin
# duplicados. De aquí sale la pantalla EVOLUCIÓN.
# ---------------------------------------------------------------------------
LEDGER_FILE=BASE/"ledger.json"
LEDGER={"cash":{},"closed":{}}
LEDGER_LOCK=threading.Lock()


def _ledger_load():
    try:
        d=json.loads(LEDGER_FILE.read_text(encoding="utf-8"))
        LEDGER["cash"]=d.get("cash") or {}
        LEDGER["closed"]=d.get("closed") or {}
        return bool(LEDGER["cash"] or LEDGER["closed"])
    except Exception:
        return False


def _ledger_save():
    with LEDGER_LOCK:
        tmp=LEDGER_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps(LEDGER,ensure_ascii=False,separators=(",",":")),encoding="utf-8")
        tmp.replace(LEDGER_FILE)


def _iso_dt(v):
    try:
        return v.strftime("%Y-%m-%dT%H:%M:%SZ")
    except Exception:
        return None


def _num(v):
    try:
        if v is None or v=="" or isinstance(v,bool):
            return None
        return float(v)
    except Exception:
        return None


def ledger_ingest(path):
    """Añade al libro histórico las operaciones del Excel. Devuelve (cuenta, ops nuevas, cerradas nuevas)."""
    wb=openpyxl.load_workbook(path,data_only=True)
    added_c=added_x=0
    try:
        def sheet(key):
            for ws in wb.worksheets:
                if key in str(ws.title).lower().replace("_"," "):
                    return ws
            return None
        cws=sheet("cash operation"); xws=sheet("closed position")
        acct=None
        for ws in (cws,xws):
            if ws is not None and acct is None:
                v=ws.cell(row=1,column=2).value
                if v not in (None,""):
                    acct=str(v).strip()
        acct=acct or "?"
        if cws is not None:
            rows=list(cws.iter_rows(values_only=True))
            hi=next((i for i,r in enumerate(rows) if r and str(r[0] or "").strip()=="Type"),None)
            if hi is not None:
                h={str(x).strip():i for i,x in enumerate(rows[hi]) if x is not None}
                need=("Type","Time","Amount","ID")
                if all(k in h for k in need):
                    for r in rows[hi+1:]:
                        if not r or not r[h["Type"]] or str(r[h["Type"]]).strip()=="Total":
                            continue
                        rid=r[h["ID"]]
                        t=_iso_dt(r[h["Time"]])
                        amt=_num(r[h["Amount"]])
                        if rid in (None,"") or not t or amt is None:
                            continue
                        def g(k):
                            i=h.get(k); v=r[i] if i is not None and i<len(r) else None
                            return "" if v is None else str(v)
                        key=f"{acct}|{str(rid).strip()}"
                        if key not in LEDGER["cash"]:
                            added_c+=1
                        LEDGER["cash"][key]={"a":acct,"id":str(rid).strip(),"t":str(r[h["Type"]]).strip(),
                            "n":g("Instrument"),"k":g("Ticker"),"c":g("Category"),"d":t,"m":amt,"x":g("Comment")[:90]}
        if xws is not None:
            rows=list(xws.iter_rows(values_only=True))
            hi=next((i for i,r in enumerate(rows) if r and str(r[0] or "").strip()=="Instrument"),None)
            if hi is not None:
                h={str(x).strip():i for i,x in enumerate(rows[hi]) if x is not None}
                need=("Close Time (UTC)","Profit/Loss")
                if all(k in h for k in need):
                    for r in rows[hi+1:]:
                        if not r or not r[0] or str(r[0]).strip().lower()=="profit/loss":
                            continue
                        ct=_iso_dt(r[h["Close Time (UTC)"]]); pl=_num(r[h["Profit/Loss"]])
                        if not ct or pl is None:
                            continue
                        def g(k):
                            i=h.get(k); v=r[i] if i is not None and i<len(r) else None
                            return v
                        pid=g("Position ID")
                        pid="" if pid in (None,"") else str(int(float(pid)))
                        key=f"{acct}|{pid}|{g('Close Price')}|{g('Volume')}"
                        if key not in LEDGER["closed"]:
                            added_x+=1
                        LEDGER["closed"][key]={"a":acct,"p":pid,"n":str(g("Instrument") or ""),"k":str(g("Ticker") or ""),
                            "c":str(g("Category") or ""),"v":_num(g("Volume")),"op":_num(g("Open Price")),
                            "ot":_iso_dt(g("Open Time (UTC)")),"cp":_num(g("Close Price")),"ct":ct,"pl":pl}
        return acct,added_c,added_x
    finally:
        try: wb.close()
        except Exception: pass


def _open_summary(path):
    """Filas resumen de 'Open Positions' (una por instrumento)."""
    wb=openpyxl.load_workbook(path,data_only=True)
    try:
        ws=next((w for w in wb.worksheets if "open position" in str(w.title).lower().replace("_"," ")),None)
        if ws is None:
            return []
        rows=list(ws.iter_rows(values_only=True))
        hi=next((i for i,r in enumerate(rows) if r and r[0]=="Product" and r[1]=="Instrument/Position"),None)
        if hi is None:
            return []
        h={str(x).strip().lower():i for i,x in enumerate(rows[hi]) if x is not None}
        out=[]
        for r in rows[hi+1:]:
            if not r or not r[0]:
                continue
            typ=r[h.get("type",4)]
            if typ not in (None,""):
                # Lote individual: acumulamos precio medio ponderado del instrumento anterior.
                if out:
                    lv=_num(r[h["volume"]]) if "volume" in h else None
                    lp=_num(r[h["open price"]]) if "open price" in h else None
                    if lv and lp:
                        out[-1]["_cv"]=out[-1].get("_cv",0.0)+lv*lp; out[-1]["_lv"]=out[-1].get("_lv",0.0)+lv
                continue
            def g(k):
                i=h.get(k)
                return r[i] if i is not None and i<len(r) else None
            out.append({"cat":str(g("category") or "").upper(),"name":str(g("instrument/position") or ""),
                        "ticker":str(g("ticker") or "").strip().upper(),"vol":_num(g("volume")),
                        "value":_num(g("value")),"avg":_num(g("open price")),
                        "pnl":_num(g("net profit")),"pct":_num(g("net profit %"))})
        return out
    finally:
        try: wb.close()
        except Exception: pass


def _crypto_rows_from_summary(summary):
    out=[]
    for x in summary:
        if x["cat"]!="CRYPTO" or not x["vol"] or not x["ticker"]:
            continue
        value=x["value"] or 0.0; pnl=x["pnl"] or 0.0
        avg=x["avg"] or ((x.get("_cv",0.0)/x["_lv"]) if x.get("_lv") else 0.0)
        out.append({
            "ticker":x["ticker"],"name":x["name"].title(),"category":"CRYPTO",
            "volume":float(x["vol"]),"avg_price":avg,"last_buy":avg,
            "last_buy_time":"Precio de apertura XTB","ts":0,
            "yahoo_symbol":xtb_to_yahoo(x["ticker"]),"currency":"USD","open":True,
            "excel_value_eur":value,"excel_pnl_eur":pnl,"excel_pnl_pct":x["pct"],
            "cost_eur":value-pnl,"position_value_eur":value,"pnl_eur":pnl,"pnl_pct":x["pct"],
            "source":"XTB Excel"})
    return out


def _unpack_reports(raw, filename, td):
    """Devuelve [(nombre, ruta)] con TODOS los Excel (un .xlsx suelto o los de un ZIP)."""
    out=[]
    if Path(filename).suffix.lower()==".zip":
        zp=Path(td)/"upload.zip"; zp.write_bytes(raw)
        with zipfile.ZipFile(zp) as z:
            for i,n in enumerate(z.namelist()):
                if n.endswith("/") or "__MACOSX" in n or not n.lower().endswith((".xlsx",".xlsm")):
                    continue
                p=Path(td)/f"r{i}_{Path(n).name}"; p.write_bytes(z.read(n))
                out.append((Path(n).name,p))
        if not out:
            raise ValueError("El ZIP no contiene ningún Excel (.xlsx/.xlsm).")
    else:
        p=Path(td)/(Path(filename).name or "xtb.xlsx"); p.write_bytes(raw)
        out.append((Path(filename).name,p))
    return out


def _classify_reports(paths):
    """Separa los informes de acciones/ETF de los de crypto y lee las posiciones crypto."""
    stock=[]; crypto_rows=[]
    for nm,p in paths:
        try:
            summ=_open_summary(p)
        except Exception:
            summ=[]
        is_crypto=bool(summ) and all(x["cat"]=="CRYPTO" for x in summ)
        crypto_rows+=_crypto_rows_from_summary(summ)
        if not is_crypto:
            stock.append((nm,p))
    return stock,crypto_rows


def _ledger_ingest_paths(paths):
    res=[]
    for nm,p in paths:
        try:
            a,c,x=ledger_ingest(p); res.append((nm,a,c,x))
        except Exception:
            res.append((nm,"?",0,0))
    _ledger_save()
    return res


def ledger_cash():
    """Efectivo disponible = suma de todas las operaciones de efectivo de la(s) cuenta(s) de acciones/ETF
    (la cuenta crypto es independiente). None si aún no hay libro histórico."""
    if not LEDGER["cash"]:
        return None
    crypto_accts={v["a"] for v in LEDGER["cash"].values() if str(v.get("t","")).lower().startswith("crypto")}
    total=sum(float(v.get("m") or 0.0) for v in LEDGER["cash"].values() if v["a"] not in crypto_accts)
    return round(total,2)


def _merge_crypto_rows(new_rows):
    DATA["rows"]=[r for r in (DATA.get("rows") or []) if r.get("category")!="CRYPTO"]+list(new_rows)


def _refresh_crypto_row(r):
    """Precio crypto en vivo desde Yahoo (BTC-USD, ETH-USD...) convertido a EUR."""
    ys=r.get("yahoo_symbol") or xtb_to_yahoo(r["ticker"])
    try: q=Y.get(ys)
    except Exception: q=None
    try: fx=Y.get("EURUSD=X")
    except Exception: fx=None
    eurusd=float(fx["price"]) if fx and fx.get("price") else None
    if not q or not q.get("price") or not eurusd:
        r["error"]="Yahoo no devolvió precio en este ciclo"
        return
    price=float(q["price"]); vol=float(r["volume"])
    val=price*vol/eurusd
    cost=r.get("cost_eur")
    if cost is None:
        cost=(r.get("excel_value_eur") or val)-(r.get("excel_pnl_eur") or 0.0); r["cost_eur"]=cost
    pnl=val-cost
    last_buy=float(r.get("last_buy") or r.get("avg_price") or price)
    thr=last_buy*0.85
    now=time.time()
    r.update({"price":price,"pct":q.get("pct"),"change":q.get("change"),
              "daily_pct":q.get("pct"),"daily_change":q.get("change"),
              "currency":"USD","daily_currency":"USD","source":"Yahoo Finance",
              "fetched":now,"quote_updated":now,"threshold":thr,
              "drop_pct":(price/last_buy-1)*100,"distance_pct":(price/thr-1)*100,"hit":price<=thr,
              "excel_value_eur":val,"excel_pnl_eur":pnl,
              "excel_pnl_pct":(pnl/cost*100.0 if cost else None),"error":None})


def evolution_payload():
    """Tabla mensual desde el primer movimiento hasta hoy, calculada con el libro histórico."""
    from collections import defaultdict
    M=defaultdict(lambda:{"dep":0.0,"buy":0.0,"sell":0.0,"div":0.0,"real":0.0,"other":0.0,"flow":0.0,"n":0,"nc":0})
    accts=defaultdict(lambda:{"cash":0,"closed":0})
    dates=[]
    for v in LEDGER["cash"].values():
        m=v["d"][:7]; o=M[m]; t=str(v.get("t") or "").lower(); a=float(v.get("m") or 0.0)
        o["flow"]+=a; o["n"]+=1; accts[v["a"]]["cash"]+=1; dates.append(v["d"])
        if "deposit" in t or "withdraw" in t: o["dep"]+=a
        elif "purchase" in t: o["buy"]+=a
        elif t.endswith("sell"): o["sell"]+=a
        elif t in ("dividend","withholding tax"): o["div"]+=a
        else: o["other"]+=a
    for v in LEDGER["closed"].values():
        M[v["ct"][:7]]["real"]+=float(v.get("pl") or 0.0); M[v["ct"][:7]]["nc"]+=1
        accts[v["a"]]["closed"]+=1; dates.append(v["ct"])
    if not M:
        return {"ok":True,"months":[],"accounts":{},"now":{},"ledger":{"cash":0,"closed":0}}
    keys=sorted(M)
    end=max(keys[-1],time.strftime("%Y-%m"))
    y=int(keys[0][:4]); mo=int(keys[0][5:7]); months=[]
    while True:
        k=f"{y}-{mo:02d}"; months.append(k)
        if k>=end: break
        mo+=1
        if mo>12: mo=1; y+=1
    cd=cr=cdv=cflow=cbuy=csell=0.0; out=[]
    for k in months:
        o=M.get(k) or {"dep":0.0,"buy":0.0,"sell":0.0,"div":0.0,"real":0.0,"other":0.0,"flow":0.0,"n":0,"nc":0}
        cd+=o["dep"]; cr+=o["real"]; cdv+=o["div"]; cflow+=o["flow"]; cbuy+=o["buy"]; csell+=o["sell"]
        out.append({"month":k,"dep":o["dep"],"buy":o["buy"],"sell":o["sell"],"div":o["div"],"real":o["real"],
                    "other":o["other"],"ops":o["n"],"closed":o["nc"],
                    "cum_dep":cd,"cum_real":cr,"cum_div":cdv,"cash":cflow,"in_market":-(cbuy+csell)})
    cmap={}
    for src,kk,cc in [(LEDGER["cash"],"k","c"),(LEDGER["closed"],"k","c")]:
        for v in src.values():
            c=v.get(cc)
            if v.get(kk) and c in ("STOCK","ETF","ETN","ETC","CRYPTO"): cmap[v[kk]]=c
    by={}
    pls=[]
    for v in LEDGER["closed"].values():
        p=float(v.get("pl") or 0.0); pls.append(p)
        e=by.setdefault(v.get("n") or v.get("k") or "?",{"name":v.get("n") or v.get("k") or "?","pl":0.0,"n":0}); e["pl"]+=p; e["n"]+=1
    ranked=sorted(by.values(),key=lambda e:-e["pl"])
    best=ranked[:6]; worst=[e for e in ranked[6:]][-6:]
    wins=[p for p in pls if p>0]; loss=[p for p in pls if p<0]
    wl={"total":len(pls),"wins":len(wins),"losses":len(loss),"zero":len(pls)-len(wins)-len(loss),
        "sum_win":sum(wins),"sum_loss":sum(loss),"max_win":max(wins) if wins else 0,"max_loss":min(loss) if loss else 0}
    rows=DATA.get("rows") or []
    pos=sum(float(r.get("position_value_eur") or 0) for r in rows if r.get("position_value_eur") is not None)
    pnl=sum(float(r.get("pnl_eur") or 0) for r in rows if r.get("pnl_eur") is not None)
    cash=DATA.get("cash_available")
    return {"ok":True,"months":out,"best_worst":best+worst,"cat_map":cmap,"wl":wl,"accounts":dict(accts),
            "now":{"positions":pos,"pnl":pnl,"cash":cash,"total":pos+float(cash or 0),"updated":DATA.get("updated")},
            "ledger":{"cash":len(LEDGER["cash"]),"closed":len(LEDGER["closed"]),"from":min(dates),"to":max(dates)}}


def import_daily_bytes(raw, filename):
    if not raw or len(raw) > 30_000_000:
        raise ValueError("Archivo vacío o demasiado grande.")
    if DATA.get("busy"):
        raise ValueError("Ya hay una importación en curso. Espera unos segundos.")

    DATA["busy"] = True
    try:
        with tempfile.TemporaryDirectory() as td:
            paths = _unpack_reports(raw, filename, td)
            led = _ledger_ingest_paths(paths)
            stock, crypto_rows = _classify_reports(paths)
            if crypto_rows:
                _merge_crypto_rows(crypto_rows)
                _save_state()

            applied = skipped = buy_count = sell_count = 0
            cash_delta = 0.0
            for _, history_path in stock:
                try:
                    result = apply_daily_operations(history_path, filename)
                except ValueError:
                    continue
                ap, sk, bc, sc, cd = result
                applied += ap
                skipped += sk
                buy_count += bc
                sell_count += sc
                cash_delta += cd
                daily_metrics = extract_xtb_portfolio_metrics(history_path)
                if daily_metrics.get("value") is not None or daily_metrics.get("pnl") is not None:
                    current = DATA.get("xtb_portfolio_metrics") or {"value": None, "pnl": None}
                    if daily_metrics.get("value") is not None:
                        current["value"] = daily_metrics["value"]
                    if daily_metrics.get("pnl") is not None:
                        current["pnl"] = daily_metrics["pnl"]
                    DATA["xtb_portfolio_metrics"] = current
                    _save_state()

            if not stock and not crypto_rows:
                raise ValueError("No he encontrado datos en el archivo.")
            cash_ledger = ledger_cash()
            if cash_ledger is not None:
                DATA["cash_available"] = cash_ledger
                _save_state()

        DATA["busy"] = False
        if not DATA.get("refreshing"):
            threading.Thread(target=refresh_data_safe, daemon=True).start()
        return {
            "ok": True,
            "started": True,
            "applied": applied,
            "skipped": skipped,
            "buys": buy_count,
            "sells": sell_count,
            "cash_delta": cash_delta,
            "message": (
                f"Operaciones aplicadas: {applied} ({buy_count} compras, {sell_count} ventas). "
                f"Repetidas ignoradas: {skipped}. Crypto: {len(crypto_rows)} posiciones. "
                "Libro histórico: "
                + ", ".join(
                    f"{name} (+{count} operaciones, +{closed} cerradas)"
                    for name, _, count, closed in led
                )
                + "."
            ),
        }
    except Exception as exc:
        DATA["busy"] = False
        DATA["error"] = str(exc)
        raise


class Handler(BaseHTTPRequestHandler):
    def json(self,obj,code=200):
        b=json.dumps(obj,ensure_ascii=False).encode()
        self.send_response(code)
        self.send_header("Content-Type","application/json; charset=utf-8")
        self.send_header("Cache-Control","no-store")
        self.send_header("Access-Control-Allow-Origin","*")
        self.end_headers(); self.wfile.write(b)

    def do_OPTIONS(self):
        self.send_response(204)
        self.send_header("Access-Control-Allow-Origin","*")
        self.send_header("Access-Control-Allow-Headers","Content-Type")
        self.send_header("Access-Control-Allow-Methods","GET,POST,OPTIONS")
        self.end_headers()

    def do_GET(self):
        p=urlparse(self.path).path
        if p=="/sw.js":
            b=(BASE/"sw.js").read_bytes()
            self.send_response(200); self.send_header("Content-Type","application/javascript; charset=utf-8"); self.send_header("Cache-Control","no-store"); self.end_headers(); self.wfile.write(b)
        elif p in ("/","/dashboard.html"):
            b=HTML.read_bytes()
            self.send_response(200); self.send_header("Content-Type","text/html; charset=utf-8"); self.end_headers(); self.wfile.write(b)
        elif p=="/api/data":
            self.json(payload())
        elif p=="/api/evolution":
            self.json(evolution_payload())
        elif p=="/api/scanner":
            sc=DATA.get("scanner") or {}
            if not sc.get("updated") and not DATA.get("scanner_refreshing"):
                threading.Thread(target=refresh_scanner_safe,daemon=True).start()
            self.json({"ok":True,"scanner":sc,"refreshing":DATA.get("scanner_refreshing",False),"message":DATA.get("scanner_message","")})
        elif p=="/api/scanner/refresh":
            if not DATA.get("scanner_refreshing"):
                threading.Thread(target=refresh_scanner_safe,args=(True,),daemon=True).start()
            self.json({"ok":True,"refreshing":True,"message":"Actualizando escáner…"})
        elif p=="/api/refresh":
            if not DATA.get("refreshing"):
                threading.Thread(target=refresh_data_safe, daemon=True).start()
            self.json(payload())
        else:
            self.send_error(404)

    def do_POST(self):
        p=urlparse(self.path).path
        if p=="/api/daily-import":
            try:
                n=int(self.headers.get("Content-Length","0"))
                if n<=0 or n>30_000_000:
                    raise ValueError("Archivo vacío o demasiado grande.")
                raw=self.rfile.read(n)
                filename=unquote(self.headers.get("X-Filename","xtb-dia.xlsx"))
                self.json(import_daily_bytes(raw,filename))
            except Exception as e:
                DATA["error"]=str(e)
                self.json({"ok":False,"error":str(e)},400)
            return
        if p!="/api/import":
            self.send_error(404); return
        try:
            n=int(self.headers.get("Content-Length","0"))
            if n<=0 or n>30_000_000:
                raise ValueError("Archivo vacío o demasiado grande.")
            raw=self.rfile.read(n)
            if DATA.get("busy"):
                raise ValueError("Ya hay una importación en curso. Espera unos segundos.")
            filename=unquote(self.headers.get("X-Filename","xtb.xlsx"))
            DATA["busy"]=True
            DATA["message"]="Leyendo el historial de XTB…"
            rows=import_bytes(raw,filename)
            DATA["busy"]=False
            if not DATA.get("refreshing"):
                threading.Thread(target=refresh_data_safe,daemon=True).start()
            self.json({"ok":True,"started":True,"rows":len(rows),"message":DATA["message"]})
        except Exception as e:
            DATA["busy"]=False; DATA["error"]=str(e); DATA["message"]="No se pudo importar el archivo."
            self.json({"ok":False,"error":str(e)},400)

    def log_message(self,fmt,*args):
        pass


if __name__=="__main__":
    import webbrowser
    try:
        # Si existe cartera incremental guardada, la usamos. Así las operaciones
        # diarias sobreviven al cierre del programa.
        if not _load_state():
            DATA["rows"]=load_history(HISTORY)
            DATA["cash_available"]=detect_available_cash(HISTORY)
            DATA["xtb_portfolio_metrics"]=extract_xtb_portfolio_metrics(HISTORY)
            DATA["file"]=HISTORY.name
            try:
                DATA["processed_trade_ids"]=set(str(o["id"]) for o in _cash_operations_from_file(HISTORY))
            except Exception:
                DATA["processed_trade_ids"]=set()
            _save_state()
        DATA["message"]=f"Historial cargado: {len(DATA['rows'])} activos. Obteniendo precios…"
    except Exception as e:
        DATA["error"]=str(e)
        DATA["message"]="No se pudo cargar el Excel: "+str(e)

    if not _ledger_load():
        try:
            if HISTORY.exists():
                ledger_ingest(HISTORY); _ledger_save()
        except Exception as e:
            print("No se pudo crear el libro histórico:",e)
    try:
        httpd=ThreadingHTTPServer((HOST,PORT),Handler)
    except OSError as e:
        if getattr(e,"winerror",None)==10048 or getattr(e,"errno",None)==98:
            raise SystemExit(f"El puerto {PORT} ya está en uso. Cierra otra instancia del XTB Tracker y vuelve a ejecutar run.bat.")
        raise

    print(f"XTB -15% Tracker: http://{HOST}:{PORT}")
    print("Servidor iniciado correctamente.")
    print(f"Actualización automática cada {REFRESH_SECONDS} segundos.")
    print("Ctrl+C para cerrar.")
    threading.Thread(target=refresh_data_safe,daemon=True).start()
    def backend_loop():
        while True:
            time.sleep(REFRESH_SECONDS)
            refresh_data_safe()
    threading.Thread(target=backend_loop,daemon=True).start()
    threading.Timer(0.5,lambda:webbrowser.open(f"http://{HOST}:{PORT}")).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\nXTB Tracker cerrado.")
    finally:
        httpd.server_close()
