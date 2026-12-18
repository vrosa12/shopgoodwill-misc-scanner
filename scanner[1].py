#!/usr/bin/env python3
"""Read-only ShopGoodwill Misc (113), Binoculars & Optics (447), and Pocket Knives (379) scanner.

Outputs a formula-driven Excel workbook ranked primarily by estimated
net dollar ($) profit after fees, shipping by weight, and risk haircuts.
Never places bids or buys anything.
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import json
import os
import re
import statistics
import sys
import time
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote_plus

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests

SHOPGOODWILL_ORIGIN = "https://shopgoodwill.com"
DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Content-Type": "application/json",
    "Origin": SHOPGOODWILL_ORIGIN,
    "Referer": f"{SHOPGOODWILL_ORIGIN}/categories/miscellaneous?p=1",
}

STATE_ABBR_SET = {
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA", "HI", "ID",
    "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD", "MA", "MI", "MN", "MS",
    "MO", "MT", "NE", "NV", "NH", "NJ", "NM", "NY", "NC", "ND", "OH", "OK",
    "OR", "PA", "RI", "SC", "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV",
    "WI", "WY", "DC",
}

TAG_RE = re.compile(r"<[^>]+>")


def strip_html(value: Any) -> str:
    if not value:
        return ""
    return re.sub(r"\s+", " ", TAG_RE.sub(" ", str(value))).strip()


def to_float(value: Any, default: Optional[float] = None) -> Optional[float]:
    if value is None or value == "":
        return default
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"-?\d+(?:\.\d+)?", str(value).replace(",", ""))
    if match:
        try:
            return float(match.group(0))
        except ValueError:
            return default
    return default


def to_int(value: Any, default: int = 0) -> int:
    f = to_float(value, None)
    return int(round(f)) if f is not None else default


def to_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return value != 0
    if isinstance(value, str):
        return value.strip().lower() in {"true", "1", "yes", "y"}
    return False


def get_nested(data: Dict[str, Any], *paths: Tuple[str, ...]) -> Any:
    for path in paths:
        cur: Any = data
        ok = True
        for key in path:
            if isinstance(cur, dict) and key in cur:
                cur = cur[key]
            else:
                ok = False
                break
        if ok and cur not in (None, "", []):
            return cur
    return None


def parse_end_time_hours(raw_end: Any, now_utc: Optional[dt.datetime] = None) -> Optional[float]:
    if not raw_end:
        return None
    s = str(raw_end).strip()
    if now_utc is None:
        now_utc = dt.datetime.now(dt.timezone.utc)
    try:
        if s.endswith("Z"):
            parsed = dt.datetime.fromisoformat(s[:-1] + "+00:00")
        else:
            parsed = dt.datetime.fromisoformat(s)
        if parsed.tzinfo is None:
            parsed = parsed.replace(tzinfo=dt.timezone(dt.timedelta(hours=-7)))
        return round((parsed.astimezone(dt.timezone.utc) - now_utc).total_seconds() / 3600.0, 2)
    except ValueError:
        return None


def load_config(path: str) -> Dict[str, Any]:
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def request_json_with_retry(
    session: requests.Session,
    method: str,
    url: str,
    retries: int = 3,
    backoff: float = 1.5,
    **kwargs: Any,
) -> Optional[Dict[str, Any]]:
    for attempt in range(1, retries + 1):
        try:
            resp = session.request(method, url, timeout=25, **kwargs)
            if resp.status_code == 404:
                return None
            if resp.status_code in (429, 500, 502, 503, 504):
                if attempt < retries:
                    time.sleep(backoff * attempt)
                    continue
                resp.raise_for_status()
            resp.raise_for_status()
            return resp.json()
        except Exception as exc:
            if attempt >= retries:
                print(f"[WARN] {method} {url} failed after {retries} attempts: {exc}", file=sys.stderr)
                return None
            time.sleep(backoff * attempt)
    return None


def extract_search_items(payload: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
    if not payload or not isinstance(payload, dict):
        return []
    for path in (
        ("searchResults", "items"),
        ("searchResults", "itemList"),
        ("items",),
        ("results",),
        ("data", "items"),
    ):
        found = get_nested(payload, path)
        if isinstance(found, list):
            return found
    return []


def fetch_listings_multi_category(
    session: requests.Session,
    config: Dict[str, Any],
) -> List[Dict[str, Any]]:
    source = config["source"]
    url = source["api_search_endpoint"]
    cat_ids = [int(c) for c in source["category_ids"]]
    cat_names = source.get("category_names", {})
    pages = int(source.get("pages_per_category", 5))
    page_size = int(source.get("page_size", 40))
    delay = float(source.get("request_delay_seconds", 0.45))

    all_items: List[Dict[str, Any]] = []
    seen_ids = set()

    for cat_id in cat_ids:
        cat_label = cat_names.get(str(cat_id), str(cat_id))
        for page in range(1, pages + 1):
            body = {
                "isSize": False,
                "isWeddingCatagory": "false",
                "isMultipleCategoryIds": False,
                "isFromHeaderMenuTab": False,
                "layout": "grid",
                "isFromHomePage": False,
                "searchText": "",
                "selectedGroup": "",
                "selectedCategoryIds": str(cat_id),
                "selectedSellerIds": "",
                "lowPrice": "0",
                "highPrice": "999999",
                "searchBuyNowOnly": "",
                "searchPickupOnly": "false",
                "searchNoPickupOnly": "false",
                "searchOneCentShippingOnly": "false",
                "searchDescriptions": "false",
                "searchClosedAuctions": "false",
                "closedAuctionEndingDate": "1/1/0001",
                "closedAuctionDaysBack": "7",
                "searchCanadaShipping": "false",
                "searchInternationalShippingOnly": "false",
                "sortColumn": str(source.get("sort_column", 1)),
                "page": str(page),
                "pageSize": str(page_size),
                "sortDescending": str(source.get("sort_descending", False)).lower(),
                "savedSearchId": 0,
                "useBuyerPrefs": "true",
                "searchUSOnlyShipping": "false",
                "categoryLevelNo": "1",
                "catIds": str(cat_id),
                "categoryId": cat_id,
                "partNumber": "",
            }
            data = request_json_with_retry(session, "POST", url, json=body)
            items = extract_search_items(data)
            if not items:
                break
            added = 0
            for row in items:
                item_id = row.get("itemId") or row.get("id")
                if item_id is None or item_id in seen_ids:
                    continue
                seen_ids.add(item_id)
                row["_source_category_id"] = cat_id
                row["_source_category_name"] = cat_label
                all_items.append(row)
                added += 1
            print(f"[INFO] Cat {cat_id} ({cat_label}) p{page}: {len(items)} fetched, {added} new (total {len(all_items)})")
            if len(items) < page_size:
                break
            time.sleep(delay)

    return all_items


def parse_detail_fields(detail: Dict[str, Any]) -> Dict[str, Any]:
    city = get_nested(
        detail,
        ("sellerCity",),
        ("city",),
        ("pickupCity",),
        ("storeCity",),
        ("seller", "city"),
        ("sellerInfo", "city"),
        ("location", "city"),
        ("sellerLocation", "city"),
    )
    state = get_nested(
        detail,
        ("sellerState",),
        ("state",),
        ("pickupState",),
        ("storeState",),
        ("seller", "state"),
        ("sellerInfo", "state"),
        ("location", "state"),
        ("sellerLocation", "state"),
    )
    seller_name = get_nested(
        detail,
        ("sellerCompanyName",),
        ("sellerName",),
        ("seller", "companyName"),
        ("seller", "name"),
        ("sellerInfo", "name"),
    )
    raw_loc = get_nested(detail, ("sellerLocation",), ("location",))
    if (not city or not state) and isinstance(raw_loc, str):
        m = re.search(r"([A-Za-z\s.'-]+),\s*([A-Z]{2})\b", raw_loc)
        if m:
            city = city or m.group(1).strip()
            state = state or m.group(2).strip().upper()
    if isinstance(state, str):
        state = state.strip().upper()
        if "PENNSYLVANIA" in state:
            state = "PA"
        elif "MARYLAND" in state:
            state = "MD"
        if state not in STATE_ABBR_SET and len(state) != 2:
            state = ""

    weight_lbs = to_float(
        get_nested(
            detail,
            ("weight",),
            ("shippingWeight",),
            ("packageWeight",),
            ("itemWeight",),
            ("actualWeight",),
            ("shippingInfo", "weight"),
        ),
        None,
    )
    handling_fee = to_float(
        get_nested(
            detail,
            ("handlingPrice",),
            ("handlingFee",),
            ("shippingInfo", "handlingPrice"),
            ("shippingInfo", "handlingFee"),
        ),
        0.0,
    )
    shipping_price = to_float(
        get_nested(
            detail,
            ("shippingPrice",),
            ("displayShippingPrice",),
            ("estimatedShipping",),
            ("shippingCost",),
            ("shippingInfo", "shippingPrice"),
        ),
        None,
    )
    description = strip_html(
        get_nested(
            detail,
            ("description",),
            ("itemDescription",),
            ("additionalInfo",),
            ("sellerDescription",),
        )
    )
    condition = strip_html(
        get_nested(
            detail,
            ("condition",),
            ("conditionName",),
            ("itemCondition",),
        )
    )
    pickup_only = to_bool(
        get_nested(
            detail,
            ("pickupOnly",),
            ("isLocalPickupOnly",),
            ("inStorePickupOnly",),
            ("localPickupOnly",),
        )
    )
    shipping_opts = detail.get("shippingOptions")
    if not pickup_only and isinstance(shipping_opts, list):
        joined = " ".join(str(x).lower() for x in shipping_opts)
        if "pickup only" in joined or ("pick up" in joined and "shipping" not in joined):
            pickup_only = True

    return {
        "seller_name": strip_html(seller_name),
        "seller_city": strip_html(city),
        "seller_state": state or "",
        "weight_lbs": weight_lbs,
        "handling_fee": float(handling_fee or 0.0),
        "shipping_price": shipping_price,
        "description": description,
        "condition": condition,
        "pickup_only_flag": pickup_only,
    }


def fetch_item_detail(session: requests.Session, config: Dict[str, Any], item_id: Any) -> Dict[str, Any]:
    url = config["source"]["api_item_detail_endpoint"].format(item_id=item_id)
    data = request_json_with_retry(session, "GET", url, retries=2, backoff=1.0)
    return parse_detail_fields(data) if data else {}


def get_ebay_oauth_token(session: requests.Session) -> Optional[str]:
    client_id = os.environ.get("EBAY_CLIENT_ID", "").strip()
    client_secret = os.environ.get("EBAY_CLIENT_SECRET", "").strip()
    if not client_id or not client_secret:
        return None
    creds = base64.b64encode(f"{client_id}:{client_secret}".encode("utf-8")).decode("ascii")
    try:
        resp = session.post(
            "https://api.ebay.com/identity/v1/oauth2/token",
            headers={
                "Authorization": f"Basic {creds}",
                "Content-Type": "application/x-www-form-urlencoded",
            },
            data={
                "grant_type": "client_credentials",
                "scope": "https://api.ebay.com/oauth/api_scope",
            },
            timeout=20,
        )
        resp.raise_for_status()
        return resp.json().get("access_token")
    except Exception as exc:
        print(f"[WARN] eBay OAuth failed; falling back to config benchmarks: {exc}", file=sys.stderr)
        return None


def query_ebay_comp(
    session: requests.Session,
    token: str,
    title: str,
    discount_factor: float = 0.72,
    min_sample_size: int = 3,
) -> Optional[float]:
    clean_words = [
        w for w in re.sub(r"[^A-Za-z0-9\s]", " ", title).split()
        if len(w) > 2 and w.lower() not in {"vintage", "antique", "vtg", "lot", "with", "for", "and", "the", "set"}
    ]
    query = " ".join(clean_words[:6]).strip()
    if not query:
        return None
    url = f"https://api.ebay.com/buy/browse/v1/item_summary/search?q={quote_plus(query)}&limit=15"
    try:
        resp = session.get(
            url,
            headers={"Authorization": f"Bearer {token}", "X-EBAY-C-MARKETPLACE-ID": "EBAY_US"},
            timeout=15,
        )
        resp.raise_for_status()
        prices = [
            p for s in resp.json().get("itemSummaries", [])
            if (p := to_float(get_nested(s, ("price", "value")), None)) is not None and 5.0 <= p <= 5000.0
        ]
        if len(prices) < min_sample_size:
            return None
        return round(statistics.median(prices) * discount_factor, 2)
    except Exception:
        return None


def contains_any_keyword(text_lower: str, keywords: List[str]) -> List[str]:
    hits = []
    for kw in keywords:
        kw_l = kw.lower()
        if " " in kw_l or "-" in kw_l or "." in kw_l:
            if kw_l in text_lower:
                hits.append(kw)
        else:
            if re.search(rf"\b{re.escape(kw_l)}\b", text_lower):
                hits.append(kw)
    return hits


def match_sub_lane(text_lower: str, config: Dict[str, Any]) -> Tuple[Optional[Dict[str, Any]], List[str]]:
    best_lane = None
    best_hits: List[str] = []
    for lane in config["sub_lanes"]:
        hits = contains_any_keyword(text_lower, lane.get("maker_keywords", []))
        if hits and len(hits) > len(best_hits):
            best_lane = lane
            best_hits = hits
    return best_lane, best_hits


def estimate_benchmark_resale(text_lower: str, lane: Dict[str, Any]) -> float:
    benchmarks = lane.get("conservative_resale_benchmarks_usd", {})
    default_val = float(lane.get("default_resale_usd", 75.0))
    for k, v in benchmarks.items():
        if k in ("default", "single"):
            continue
        if k.lower() in text_lower:
            return float(v)
    if "single" in benchmarks:
        return float(benchmarks["single"])
    return default_val


def outbound_shipping_for_weight(weight_lbs: float, config: Dict[str, Any]) -> float:
    tiers = config["channels"]["ebay"].get("weight_shipping_tiers_usd", [])
    for t in tiers:
        if weight_lbs <= float(t["max_lbs"]):
            return float(t["cost_usd"])
    return float(config["channels"]["ebay"].get("default_outbound_shipping_usd", 12.0))


def is_local_seller(city: str, state: str, config: Dict[str, Any]) -> bool:
    allow_states = {s.upper() for s in config["buyer_profile"].get("local_pickup_allowlist_states", ["PA", "MD"])}
    return (state or "").strip().upper() in allow_states


def evaluate_candidate(
    raw_item: Dict[str, Any],
    detail: Dict[str, Any],
    config: Dict[str, Any],
    ebay_comp: Optional[float] = None,
    now_utc: Optional[dt.datetime] = None,
) -> Optional[Dict[str, Any]]:
    item_id = raw_item.get("itemId") or raw_item.get("id")
    title = strip_html(raw_item.get("title") or "")
    if not item_id or not title:
        return None

    hours_left = parse_end_time_hours(raw_item.get("endTime"), now_utc=now_utc)
    if hours_left is not None and hours_left < float(config["source"].get("min_hours_remaining", 1.0)):
        return None

    desc = detail.get("description", "")
    cond = detail.get("condition", "")
    combined_lower = f"{title} {cond} {desc}".lower()
    title_lower = title.lower()

    # 1) Hard decoy/trap exclusions
    if contains_any_keyword(combined_lower, config["exclusions"]["hard_exclude_keywords"]):
        return None

    # 2) Sub-lane match (18 target lanes)
    lane, matched_kw = match_sub_lane(combined_lower, config)

    current_price = to_float(raw_item.get("currentPrice") or raw_item.get("minimumBid"), 0.0) or 0.0
    bids = to_int(raw_item.get("numBids"), 0)
    raw_ship = detail.get("shipping_price")
    handling_fee = float(detail.get("handling_fee") or 0.0)
    weight_lbs = detail.get("weight_lbs")

    # 3) $49.99 / 1¢-shipping bait filter unless brand is on target shortlist
    bait = config.get("bait_filter", {})
    if bait.get("enabled", True):
        is_bait_price = float(bait.get("bait_price_min_usd", 48.0)) <= current_price <= float(bait.get("bait_price_max_usd", 52.0))
        is_one_cent_ship = raw_ship is not None and float(raw_ship) <= float(bait.get("one_cent_shipping_max_usd", 0.05))
        if (is_bait_price or is_one_cent_ship) and not lane:
            return None

    if not lane:
        return None

    # 4) 15+ lb mixed binocular bulk trap unless premium optics brand matched
    bulk = config.get("bulk_traps", {})
    max_bino_w = float(bulk.get("mixed_binocular_max_weight_lbs", 15.0))
    if (
        weight_lbs is not None
        and weight_lbs >= max_bino_w
        and ("binocular" in combined_lower or "optics" in combined_lower)
        and not contains_any_keyword(combined_lower, bulk.get("premium_optics_override_keywords", []))
    ):
        return None

    inbound_ship = float(raw_ship) if raw_ship is not None else float(lane.get("default_inbound_shipping_usd", 12.0))
    eff_weight = float(weight_lbs) if weight_lbs is not None else float(lane.get("default_weight_lbs", 1.5))
    seller_city = detail.get("seller_city", "")
    seller_state = detail.get("seller_state", "")

    # 5) Risk flags & haircuts (capped at 65%)
    risk_flags: List[str] = []
    haircut_pct = 0.0
    severity_rank = 0

    for rf in config.get("risk_flags", []):
        flag_name = rf["flag"]
        hits = contains_any_keyword(combined_lower, rf.get("keywords", []))
        if flag_name == "LOCAL_PICKUP_ONLY":
            if hits or detail.get("pickup_only_flag"):
                if is_local_seller(seller_city, seller_state, config):
                    risk_flags.append("LOCAL_PICKUP_PA_MD_OK")
                    inbound_ship = 0.0
                    handling_fee = 0.0
                    severity_rank = max(severity_rank, 1)
                else:
                    risk_flags.append("LOCAL_PICKUP_OUT_OF_AREA")
                    severity_rank = max(severity_rank, 3)
            continue
        if hits:
            risk_flags.append(flag_name)
            haircut_pct += float(rf.get("resale_haircut_pct", 0.0))
            if rf.get("severity") == "high":
                severity_rank = max(severity_rank, 3)
            elif rf.get("severity") == "medium":
                severity_rank = max(severity_rank, 2)

    haircut_pct = min(haircut_pct, float(config["ranking"].get("risk_haircut_cap", 0.65)))

    # 6) Channel routing (eBay default; local pickup flagged for heavy microscopes when practical)
    channel = lane.get("preferred_channel", "ebay")
    if (
        lane.get("heavy_local_channel")
        and lane.get("heavy_weight_threshold_lbs")
        and eff_weight >= float(lane["heavy_weight_threshold_lbs"])
        and is_local_seller(seller_city, seller_state, config)
    ):
        channel = lane["heavy_local_channel"]

    ch_cfg = config["channels"][channel]
    fee_pct = float(ch_cfg["fee_pct"])
    per_order_fee = float(ch_cfg["per_order_fee_usd"])
    outbound_ship = outbound_shipping_for_weight(eff_weight, config) if channel == "ebay" else 0.0

    # 7) Resale estimate
    base_resale = float(ebay_comp) if ebay_comp else estimate_benchmark_resale(title_lower, lane)
    comp_source = "eBay Browse API (72% active)" if ebay_comp else "Config Benchmark"
    adj_resale = round(base_resale * (1.0 - haircut_pct), 2)

    total_landed = current_price + inbound_ship + handling_fee
    selling_fees = round(adj_resale * fee_pct + per_order_fee, 2) if channel == "ebay" else 0.0
    net_profit = round(adj_resale - total_landed - selling_fees - outbound_ship, 2)
    margin_pct = round(net_profit / adj_resale, 4) if adj_resale > 0 else 0.0

    risk_level = "HIGH" if severity_rank >= 3 else ("MEDIUM" if severity_rank == 2 else "LOW")
    cat_name = raw_item.get("_source_category_name") or str(raw_item.get("_source_category_id") or "")
    seller_loc_str = ", ".join(x for x in (seller_city, seller_state) if x) or "Unknown"

    rationale_parts = [f"Matched {lane['label']} ({', '.join(matched_kw[:3])})"]
    rationale_parts.append(f"Est. outbound ${outbound_ship:.2f} ({eff_weight:.1f} lb)" if channel == "ebay" else "Local PA/MD pickup ($0 fee/$0 ship)")
    if haircut_pct > 0:
        rationale_parts.append(f"-{haircut_pct*100:.0f}% risk haircut")
    if "LOCAL_PICKUP_OUT_OF_AREA" in risk_flags:
        rationale_parts.append("WARNING: pickup outside PA/MD")

    return {
        "item_id": item_id,
        "category": cat_name,
        "title": title,
        "url": f"{SHOPGOODWILL_ORIGIN}/item/{item_id}",
        "sub_lane": lane["label"],
        "channel": "FB Marketplace (Local)" if channel == "fb_marketplace_local" else "eBay",
        "current_bid": round(current_price, 2),
        "bids": bids,
        "hours_left": hours_left if hours_left is not None else "",
        "weight_lbs": round(eff_weight, 2),
        "inbound_ship": round(inbound_ship, 2),
        "handling_fee": round(handling_fee, 2),
        "outbound_ship": round(outbound_ship, 2),
        "fee_pct": fee_pct,
        "per_order_fee": per_order_fee,
        "est_resale": adj_resale,
        "comp_source": comp_source,
        "net_profit_sort": net_profit,
        "margin_pct_sort": margin_pct,
        "seller_location": seller_loc_str,
        "risk_level": risk_level,
        "risk_flags": ", ".join(risk_flags) if risk_flags else "None",
        "liquidity": f"{lane.get('liquidity', 'medium')} (~{lane.get('turnaround_days', 14)}d)",
        "rationale": "; ".join(rationale_parts),
    }


def write_excel_digest(rows: List[Dict[str, Any]], output_path: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Top Misc Optics Knives"

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    summary_fill = PatternFill("solid", fgColor="EEF2F7")
    summary_font = Font(bold=True, size=10, color="1F2937")
    link_font = Font(color="1D4ED8", underline="single", size=10)
    low_fill = PatternFill("solid", fgColor="E6F4EA")
    med_fill = PatternFill("solid", fgColor="FEF7E0")
    high_fill = PatternFill("solid", fgColor="FCE8E6")

    headers = [
        "Rank",
        "Source Cat",
        "Item Title (Link)",
        "Sub-Lane",
        "Channel",
        "Current Bid",
        "Inbound Ship",
        "Handling",
        "Total Landed Cost",
        "Est. Resale",
        "Fee %",
        "Selling Fees",
        "Outbound Ship",
        "Net Profit ($)",
        "Margin %",
        "Bids",
        "Hours Left",
        "Weight (lb)",
        "Seller Location",
        "Risk Level",
        "Risk Flags",
        "Liquidity / Turnaround",
        "Comp Source",
        "Pick Rationale",
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    tc = ws.cell(
        row=1,
        column=1,
        value=f"ShopGoodwill Misc (113), Optics (447) & Pocket Knives (379) — {dt.datetime.now().strftime('%Y-%m-%d %H:%M')}",
    )
    tc.font = Font(bold=True, size=13, color="FFFFFF")
    tc.fill = PatternFill("solid", fgColor="0F2942")
    tc.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    start_row = 5
    end_row = max(start_row, start_row + len(rows) - 1)
    ws.cell(row=2, column=1, value="Summary:")
    ws.cell(row=2, column=3, value=f'=COUNTA(C{start_row}:C{end_row})&" Qualifying Picks"')
    ws.cell(row=2, column=6, value=f'=IF(COUNTA(C{start_row}:C{end_row})=0,0,AVERAGE(F{start_row}:F{end_row}))').number_format = "$#,##0.00"
    ws.cell(row=2, column=9, value=f'=IF(COUNTA(C{start_row}:C{end_row})=0,0,SUM(I{start_row}:I{end_row}))').number_format = "$#,##0.00"
    ws.cell(row=2, column=14, value=f'=IF(COUNTA(C{start_row}:C{end_row})=0,0,SUM(N{start_row}:N{end_row}))').number_format = "$#,##0.00"
    ws.cell(row=2, column=15, value=f'=IF(COUNTA(C{start_row}:C{end_row})=0,0,AVERAGE(O{start_row}:O{end_row}))').number_format = "0.0%"
    ws.cell(row=2, column=16, value=f'=COUNTIF(E{start_row}:E{end_row},"eBay")&" eBay / "&COUNTIF(E{start_row}:E{end_row},"FB Marketplace (Local)")&" FB"')
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=2, column=c)
        cell.fill = summary_fill
        cell.font = summary_font
        cell.alignment = Alignment(vertical="center")
    ws.row_dimensions[2].height = 22

    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 28

    for idx, r in enumerate(rows, start=1):
        er = start_row + idx - 1
        safe_title = r["title"].replace('"', '""')
        ws.cell(row=er, column=1, value=idx).alignment = Alignment(horizontal="center")
        ws.cell(row=er, column=2, value=r["category"])
        lc = ws.cell(row=er, column=3, value=f'=HYPERLINK("{r["url"]}", "{safe_title}")')
        lc.font = link_font
        ws.cell(row=er, column=4, value=r["sub_lane"])
        ws.cell(row=er, column=5, value=r["channel"])
        ws.cell(row=er, column=6, value=r["current_bid"]).number_format = "$#,##0.00"
        ws.cell(row=er, column=7, value=r["inbound_ship"]).number_format = "$#,##0.00"
        ws.cell(row=er, column=8, value=r["handling_fee"]).number_format = "$#,##0.00"
        ws.cell(row=er, column=9, value=f"=SUM(F{er}:H{er})").number_format = "$#,##0.00"
        ws.cell(row=er, column=10, value=r["est_resale"]).number_format = "$#,##0.00"
        ws.cell(row=er, column=11, value=r["fee_pct"]).number_format = "0.0%"
        ws.cell(
            row=er,
            column=12,
            value=f'=IF(E{er}="eBay",ROUND(J{er}*K{er}+{r["per_order_fee"]:.2f},2),0)',
        ).number_format = "$#,##0.00"
        ws.cell(row=er, column=13, value=r["outbound_ship"]).number_format = "$#,##0.00"
        npc = ws.cell(row=er, column=14, value=f"=ROUND(J{er}-I{er}-L{er}-M{er},2)")
        npc.number_format = "$#,##0.00"
        npc.font = Font(bold=True, size=10)
        ws.cell(row=er, column=15, value=f"=IF(J{er}>0,N{er}/J{er},0)").number_format = "0.0%"
        ws.cell(row=er, column=16, value=r["bids"]).alignment = Alignment(horizontal="right")
        ws.cell(row=er, column=17, value=r["hours_left"]).alignment = Alignment(horizontal="right")
        ws.cell(row=er, column=18, value=r["weight_lbs"]).alignment = Alignment(horizontal="right")
        ws.cell(row=er, column=19, value=r["seller_location"])

        rc = ws.cell(row=er, column=20, value=r["risk_level"])
        rc.alignment = Alignment(horizontal="center")
        rc.fill = low_fill if r["risk_level"] == "LOW" else (med_fill if r["risk_level"] == "MEDIUM" else high_fill)

        ws.cell(row=er, column=21, value=r["risk_flags"])
        ws.cell(row=er, column=22, value=r["liquidity"])
        ws.cell(row=er, column=23, value=r["comp_source"])
        ws.cell(row=er, column=24, value=r["rationale"])

    widths = {
        1: 6, 2: 18, 3: 44, 4: 30, 5: 20, 6: 12, 7: 12, 8: 10, 9: 16,
        10: 12, 11: 8, 12: 12, 13: 13, 14: 14, 15: 10, 16: 7, 17: 10,
        18: 10, 19: 18, 20: 11, 21: 26, 22: 18, 23: 24, 24: 48,
    }
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{max(4, end_row)}"

    ws2 = wb.create_sheet("Config Rules")
    ws2.append(["Setting", "Value"])
    ws2.cell(row=1, column=1).font = Font(bold=True)
    ws2.cell(row=1, column=2).font = Font(bold=True)
    ws2.append(["Categories Scanned", "113 (Misc), 447 (Binoculars & Optics), 379 (Pocket Knives)"])
    ws2.append(["Sub-Lanes", "18 high-value knife, optics & misc sleeper targets"])
    ws2.append(["Ranking Metric", "Net Profit ($) descending"])
    ws2.append(["eBay Fee", "13.6% + $0.40/order"])
    ws2.append(["Heavy Microscope Local Flag", "PA/MD sellers, 14+ lbs -> FB Marketplace (0% fee)"])
    ws2.append(["Bait Filter", "$49.99 / 1c-shipping skipped unless target brand matched"])
    ws2.append(["Ending Soon Filter", "Excludes auctions ending in < 1.0 hour"])
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 56

    wb.save(output_path)


def run_scanner(config_path: str, output_dir: str = ".") -> str:
    config = load_config(config_path)
    session = requests.Session()
    session.headers.update(DEFAULT_HEADERS)

    raw_items = fetch_listings_multi_category(session, config)
    print(f"[INFO] Pass 1 complete: {len(raw_items)} unique listings across categories {config['source']['category_ids']}.")

    min_hours = float(config["source"].get("min_hours_remaining", 1.0))
    hard_excludes = config["exclusions"]["hard_exclude_keywords"]
    candidates = []
    for item in raw_items:
        title = strip_html(item.get("title") or "")
        if not title:
            continue
        hours_left = parse_end_time_hours(item.get("endTime"))
        if hours_left is not None and hours_left < min_hours:
            continue
        tl = title.lower()
        if contains_any_keyword(tl, hard_excludes):
            continue
        lane, _ = match_sub_lane(tl, config)
        if lane:
            candidates.append(item)

    max_enrich = int(config["source"].get("max_detail_enrichments", 110))
    delay = float(config["source"].get("request_delay_seconds", 0.45))
    candidates = candidates[:max_enrich]
    print(f"[INFO] Pass 2: enriching {len(candidates)} shortlisted candidates.")

    ebay_token = get_ebay_oauth_token(session) if config.get("ebay_api", {}).get("enabled_if_credentials_present", True) else None
    print("[INFO] eBay Browse API enabled." if ebay_token else "[INFO] Using config benchmarks ($0 cost).")

    evaluated: List[Dict[str, Any]] = []
    ebay_q = 0
    max_ebay_q = int(config.get("ebay_api", {}).get("max_queries_per_run", 40))

    for idx, item in enumerate(candidates, start=1):
        item_id = item.get("itemId") or item.get("id")
        detail = fetch_item_detail(session, config, item_id)
        ebay_comp = None
        if ebay_token and ebay_q < max_ebay_q:
            ebay_comp = query_ebay_comp(
                session,
                ebay_token,
                strip_html(item.get("title") or ""),
                discount_factor=float(config["ebay_api"].get("active_listing_discount_factor", 0.72)),
                min_sample_size=int(config["ebay_api"].get("min_sample_size", 3)),
            )
            ebay_q += 1
        row = evaluate_candidate(item, detail, config, ebay_comp=ebay_comp)
        if row:
            evaluated.append(row)
        if idx % 15 == 0:
            print(f"[INFO] Enriched {idx}/{len(candidates)} candidates...")
        time.sleep(delay)

    evaluated.sort(key=lambda r: r["net_profit_sort"], reverse=True)
    top_rows = evaluated[: int(config["ranking"].get("top_n", 100))]

    ts = dt.datetime.now().strftime("%Y-%m-%d_%H%M")
    out_file = os.path.join(output_dir, f"ShopGoodwill_Misc_Digest_{ts}.xlsx")
    write_excel_digest(top_rows, out_file)
    print(f"[INFO] Done! Wrote {len(top_rows)} ranked items to {out_file}")
    return out_file


def main() -> None:
    parser = argparse.ArgumentParser(description="ShopGoodwill Misc/Optics/Knives read-only scanner")
    parser.add_argument("--config", default="misc_config.json", help="Path to config JSON")
    parser.add_argument("--output-dir", default=".", help="Directory for output .xlsx")
    args = parser.parse_args()
    run_scanner(args.config, args.output_dir)


if __name__ == "__main__":
    main()
