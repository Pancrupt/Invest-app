"""Виртуальный счёт: исполнение по рыночной цене с комиссией и проскальзыванием,
стоп-лоссы и тейк-профиты по максимумам/минимумам свечей, учёт расходов на ИИ."""
import json
import os
import time

FEE = 0.001        # 0.1% комиссия за сделку (от объёма позиции, с плечом — от полного объёма)
SLIPPAGE = 0.0005  # 0.05% проскальзывание
START_CASH = float(os.environ.get("START_CASH", "1000"))
# Контрольный бот без ИИ живёт по старым лимитам, чтобы сравнение оставалось честным.
MAX_POSITIONS = 3
MAX_POSITION_PCT = 30.0
# ИИ-счёт: больше позиций и крупнее доля (доля = маржа, то есть собственные деньги в сделке).
AI_MAX_POSITIONS = 5
AI_MAX_POSITION_PCT = 50.0
MAX_LEVERAGE = {"stocks": float(os.environ.get("MAX_LEVERAGE_STOCKS", "2")),
                "crypto": float(os.environ.get("MAX_LEVERAGE_CRYPTO", "2"))}
# Принудительное закрытие, когда маржа позиции падает до 50% (правило ESMA для розничных CFD).
MARGIN_CLOSEOUT = 0.5
# Плата за перенос CFD, % годовых, база 360 дней, по тарифам IG (ig.com, «Why is overnight funding charged»).
# Акции и ETF: лонг 3% + SOFR, шорт 3% − SOFR плюс 0,5% за заём бумаги. SOFR движок берёт у ФРБ Нью-Йорка.
# Крипта: фиксированные ставки IG. Лонг без плеча — обычная покупка, платы нет; шорт и лонг с плечом — CFD.
CRYPTO_FUNDING_PCT = {"long": {"BTC": 16.0, "ETH": 15.5, "SOL": 17.0, "XRP": 17.0, "*": 16.5},
                      "short": {"BTC": 4.0, "ETH": 4.5, "SOL": 8.0, "XRP": 8.0, "*": 7.0}}
STOCK_MARKUP_PCT = 3.0
STOCK_BORROW_PCT = 0.5
STATE_ROOT = os.environ.get("STATE_DIR", os.path.join(os.path.dirname(os.path.abspath(__file__)), "state"))


def load_json(path, default):
    try:
        with open(path) as f:
            return json.load(f)
    except FileNotFoundError:
        return default


def save_json(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


class Book:
    """Один виртуальный счёт: state/<рынок>/<стратегия>/"""

    def __init__(self, market, strategy):
        self.market = market
        self.dir = os.path.join(STATE_ROOT, market, strategy)
        self.state = load_json(self._p("state.json"), None)
        self.trades = load_json(self._p("trades.json"), [])
        self.equity = load_json(self._p("equity.json"), [])

    def _p(self, name):
        return os.path.join(self.dir, name)

    @property
    def started(self):
        return self.state is not None

    def start(self, prices, benchmark, now):
        self.state = {
            "started_at": now, "start_cash": START_CASH, "cash": START_CASH,
            "positions": {}, "fees_usd": 0.0, "last_check": now, "executed_orders": [],
            # ориентиры для сравнения: «купил и держу» индекс/BTC и корзину всех тикеров поровну
            "benchmark": benchmark,
            "bench_qty": START_CASH * (1 - FEE) / prices[benchmark],
            "basket_qty": {s: START_CASH / len(prices) * (1 - FEE) / p for s, p in prices.items()},
        }

    # ---- исполнение ----
    def funding_rate(self, side, symbol):
        """Годовая ставка (в %), положительная — списание, отрицательная — начисление."""
        if self.market == "crypto":
            r = CRYPTO_FUNDING_PCT[side]
            return r.get(symbol, r["*"])
        sofr = self.state.get("sofr_pct") or 0.0
        if side == "long":
            return STOCK_MARKUP_PCT + sofr
        return STOCK_MARKUP_PCT - sofr + STOCK_BORROW_PCT

    def open(self, side, symbol, price, usd, leverage, stop, tp, max_hold_h, reason, now):
        """usd — маржа (свои деньги), объём позиции = usd × плечо. Для шорта стоп выше входа, цель ниже."""
        usd = min(usd, self.state["cash"])
        if usd < 10:
            return None
        lev = max(1.0, float(leverage))
        fill = price * (1 + SLIPPAGE) if side == "long" else price * (1 - SLIPPAGE)
        notional = usd * lev
        fee = notional * FEE
        qty = (notional - fee) / fill
        self.state["cash"] -= usd
        self.state["fees_usd"] += fee
        cfd = side == "short" or lev > 1
        pos = {"side": side, "qty": qty, "entry": fill, "cost": usd, "margin": usd - fee, "leverage": lev,
               "cfd": cfd, "opened_at": now, "stop": stop, "tp": tp, "max_hold_h": max_hold_h, "reason": reason}
        if cfd:
            pos.update({"funding_usd": 0.0, "funding_ts": now})
        self.state["positions"][symbol] = pos
        t = {"ts": now, "side": "buy" if side == "long" else "short", "symbol": symbol, "price": fill, "qty": qty,
             "usd": usd, "notional": notional, "leverage": lev, "fee": fee, "reason": reason}
        self.trades.append(t)
        return t

    def buy(self, symbol, price, usd, stop, tp, max_hold_h, reason, now, leverage=1):
        return self.open("long", symbol, price, usd, leverage, stop, tp, max_hold_h, reason, now)

    def short(self, symbol, price, usd, stop, tp, max_hold_h, reason, now, leverage=1):
        return self.open("short", symbol, price, usd, leverage, stop, tp, max_hold_h, reason, now)

    @staticmethod
    def _is_cfd(pos):
        return pos.get("cfd", pos.get("side") == "short")

    def accrue_funding(self, now):
        """Плата за перенос CFD, по часам пропорционально (годовая ставка / 360 дней), от полного объёма."""
        for sym, pos in self.state["positions"].items():
            if not self._is_cfd(pos):
                continue
            hours = max(0, now - pos.get("funding_ts", pos["opened_at"])) / 3600
            rate = self.funding_rate(pos.get("side", "long"), sym)
            fee = pos["qty"] * pos["entry"] * rate / 100 * hours / (360 * 24)
            self.state["cash"] -= fee
            self.state["funding_usd"] = self.state.get("funding_usd", 0.0) + fee
            pos["funding_usd"] = pos.get("funding_usd", 0.0) + fee
            pos["funding_ts"] = now

    def sell(self, symbol, price, why, now, slip=True):
        """Закрыть позицию любого направления (для шорта — откупить)."""
        if symbol in self.state["positions"]:
            self.accrue_funding(now)
        pos = self.state["positions"].pop(symbol, None)
        if not pos:
            return None
        short = pos.get("side") == "short"
        if short:
            fill = price * (1 + SLIPPAGE) if slip else price
        else:
            fill = price * (1 - SLIPPAGE) if slip else price
        fee = pos["qty"] * fill * FEE
        gross = self.pos_value(pos, fill)
        self.state["cash"] += gross - fee
        self.state["fees_usd"] += fee
        funding = pos.get("funding_usd", 0.0)
        pnl = gross - fee - pos["cost"] - funding
        t = {"ts": now, "side": "cover" if short else "sell", "symbol": symbol, "price": fill, "qty": pos["qty"],
             "usd": gross, "fee": fee, "pnl": pnl, "pnl_pct": pnl / pos["cost"] * 100, "reason": why,
             "held_h": round((now - pos["opened_at"]) / 3600, 1), "leverage": pos.get("leverage", 1)}
        if self._is_cfd(pos):
            t["funding"] = round(funding, 4)
        self.trades.append(t)
        return t

    @classmethod
    def liq_price(cls, pos):
        """Цена, при которой маржа позиции падает до MARGIN_CLOSEOUT. Без плеча — не бывает."""
        if pos.get("leverage", 1) <= 1:
            return None
        m = cls._margin(pos) * (1 - MARGIN_CLOSEOUT) / pos["qty"]
        return pos["entry"] + m if pos.get("side") == "short" else pos["entry"] - m

    def check_exits(self, candles_by_symbol, now):
        """Проходим по свечам с прошлой проверки. Если в одной свече задеты и стоп, и цель,
        пессимистично считаем, что сработал стоп (или ликвидация). Гэп исполняется по цене открытия."""
        done = []
        for sym in list(self.state["positions"]):
            pos = self.state["positions"][sym]
            short = pos.get("side") == "short"
            liq = self.liq_price(pos)
            for c in candles_by_symbol.get(sym, []):
                if c["t"] + 3600 <= max(pos["opened_at"], self.state["last_check"]):
                    continue
                if short:
                    if liq is not None and c["h"] >= liq and liq < pos["stop"]:
                        done.append(self.sell(sym, max(c["o"], liq), "ликвидация: маржа упала до 50%", now))
                        break
                    if c["h"] >= pos["stop"]:
                        done.append(self.sell(sym, max(c["o"], pos["stop"]), "стоп-лосс", now))
                        break
                    if c["l"] <= pos["tp"]:
                        done.append(self.sell(sym, min(c["o"], pos["tp"]), "тейк-профит", now, slip=False))
                        break
                    continue
                if liq is not None and c["l"] <= liq and liq > pos["stop"]:
                    done.append(self.sell(sym, min(c["o"], liq), "ликвидация: маржа упала до 50%", now))
                    break
                if c["l"] <= pos["stop"]:
                    done.append(self.sell(sym, min(c["o"], pos["stop"]), "стоп-лосс", now))
                    break
                if c["h"] >= pos["tp"]:
                    done.append(self.sell(sym, max(c["o"], pos["tp"]), "тейк-профит", now, slip=False))
                    break
            else:
                if (now - pos["opened_at"]) / 3600 >= pos["max_hold_h"]:
                    if not candles_by_symbol.get(sym):
                        continue
                    last = candles_by_symbol[sym][-1]["c"]
                    done.append(self.sell(sym, last, "вышел срок удержания", now))
        self.accrue_funding(now)
        self.state["last_check"] = now
        return [d for d in done if d]

    # ---- оценка ----
    @staticmethod
    def _margin(p):
        return p.get("margin", p["qty"] * p["entry"])

    @classmethod
    def pos_value(cls, p, price):
        """Сколько вернётся на счёт при закрытии по price (без комиссии выхода): маржа ± изменение цены × кол-во."""
        sign = -1 if p.get("side") == "short" else 1
        return max(cls._margin(p) + sign * p["qty"] * (price - p["entry"]), 0.0)

    @classmethod
    def pos_pnl_pct(cls, p, price):
        """Результат в % от маржи (с плечом 2× движение цены на 1% даёт 2%)."""
        return (cls.pos_value(p, price) / cls._margin(p) - 1) * 100

    def value(self, prices):
        return self.state["cash"] + sum(self.pos_value(p, prices[s]) for s, p in self.state["positions"].items())

    def mark(self, prices, now):
        eq = self.value(prices)
        bench = self.state["bench_qty"] * prices[self.state["benchmark"]]
        basket = sum(q * prices[s] for s, q in self.state["basket_qty"].items() if s in prices)
        point = {"ts": now, "equity": round(eq, 2), "bench_hold": round(bench, 2), "basket_hold": round(basket, 2)}
        if self.equity and now - self.equity[-1]["ts"] < 1800:
            self.equity[-1] = point  # не плодим точки при ручных перезапусках
        else:
            self.equity.append(point)
        return point

    def snapshot(self, prices):
        return {
            "cash": round(self.state["cash"], 2),
            "equity": round(self.value(prices), 2),
            "positions": [
                {"symbol": s, "side": p.get("side", "long"), "leverage": p.get("leverage", 1),
                 "liquidation": self.liq_price(p), "entry": p["entry"], "now": prices[s],
                 "pnl_pct": round(self.pos_pnl_pct(p, prices[s]), 2),
                 "weight_pct": round(self.pos_value(p, prices[s]) / self.value(prices) * 100, 1),
                 "stop": p["stop"], "tp": p["tp"], "held_h": round((time.time() - p["opened_at"]) / 3600, 1)}
                for s, p in self.state["positions"].items()
            ],
            "max_positions": AI_MAX_POSITIONS, "max_position_pct": AI_MAX_POSITION_PCT,
            "max_leverage": MAX_LEVERAGE[self.market],
            "cfd_funding_pct_year": {"long_leveraged": self._rates("long"), "short": self._rates("short")},
            "sofr_pct": self.state.get("sofr_pct"),
        }

    def _rates(self, side):
        if self.market == "crypto":
            return CRYPTO_FUNDING_PCT[side]
        return {"*": round(self.funding_rate(side, "*"), 3)}

    def save(self):
        save_json(self._p("state.json"), self.state)
        save_json(self._p("trades.json"), self.trades)
        save_json(self._p("equity.json"), self.equity)
