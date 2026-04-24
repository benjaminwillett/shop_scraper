import os
import time
import requests
import logging
from openpyxl import Workbook, load_workbook
from env_loader import load_env

load_env()  # Loads .env from current directory

# Logging setup (set LOG_LEVEL=DEBUG in .env for verbose logs)
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()
logging.basicConfig(
    level=getattr(logging, LOG_LEVEL, logging.INFO),
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger("snowboard_shops")

API_KEY = os.getenv("GOOGLE_API_KEY")  # set this in your environment
TEXT_SEARCH_URL = "https://maps.googleapis.com/maps/api/place/textsearch/json"
DETAILS_URL = "https://maps.googleapis.com/maps/api/place/details/json"
NEARBY_URL = "https://maps.googleapis.com/maps/api/place/nearbysearch/json"

# --- Dry run and test-scope controls ---
DRY_RUN = os.getenv("DRY_RUN", "0") == "1"
TEST_COUNTRIES = os.getenv("TEST_COUNTRIES", "")  # e.g., "GB,IE"
TEST_RINGS = int(os.getenv("TEST_RINGS", "0"))    # override rings if > 0
TEST_STEP_KM = float(os.getenv("TEST_STEP_KM", "0"))  # override step if > 0

# --- Incremental save controls ---
INCREMENTAL_SAVE = os.getenv("INCREMENTAL_SAVE", "0") == "1"
OUTPUT_FILENAME = os.getenv("OUTPUT_FILENAME", "snowboard_shops_data.xlsx")


def place_details(place_id):
    if DRY_RUN:
        logger.info(f"[DRY_RUN] place_details place_id={place_id}")
        return {
            "status": "OK",
            "result": {
                "name": f"Mock Place {place_id}",
                "formatted_address": "Mock Address",
                "international_phone_number": "",
                "formatted_phone_number": "",
                "website": "",
                "address_components": [],
            }
        }

    params = {
        "place_id": place_id,
        "key": API_KEY,
        "fields": "name,formatted_address,international_phone_number,formatted_phone_number,website,"
                  "address_components"
    }
    try:
        resp = requests.get(DETAILS_URL, params=params, timeout=20)
        logger.debug(f"DETAILS GET {resp.url} -> {resp.status_code}")
        resp.raise_for_status()
        data = resp.json()
        logger.debug(f"DETAILS status={data.get('status')} for place_id={place_id}")
        if data.get("status") != "OK":
            logger.info(f"DETAILS non-OK status={data.get('status')} err={data.get('error_message')}")
        return data
    except Exception as e:
        logger.exception(f"DETAILS request failed for place_id={place_id}: {e}")
        raise


def extract_components(address_components):
    data = {"country": "", "state": "", "postcode": "", "city": ""}
    for comp in address_components or []:
        types = comp.get("types", [])
        if "country" in types:
            data["country"] = comp.get("long_name", "")
        if "administrative_area_level_1" in types:
            data["state"] = comp.get("long_name", "")
        if "postal_code" in types:
            data["postcode"] = comp.get("long_name", "")
        # Prefer locality; fallback to postal_town or sublocality if present
        if "locality" in types:
            data["city"] = comp.get("long_name", "")
        elif "postal_town" in types and not data["city"]:
            data["city"] = comp.get("long_name", "")
        elif "sublocality" in types and not data["city"]:
            data["city"] = comp.get("long_name", "")
    return data


def text_search(query, location=None, radius=None, pagetoken=None, region=None, language="en"):
    if DRY_RUN:
        logger.info(f"[DRY_RUN] text_search query='{query}' location='{location}' radius='{radius}' region='{region}' token={bool(pagetoken)}")
        return {"status": "OK", "results": [], "next_page_token": None}

    params = {
        "query": query,
        "key": API_KEY,
        "language": language,
    }
    if region:
        params["region"] = region
    if location:
        params["location"] = location
    if radius:
        params["radius"] = radius
    if pagetoken:
        params["pagetoken"] = pagetoken

    try:
        resp = requests.get(TEXT_SEARCH_URL, params=params, timeout=20)
        logger.debug(f"TEXT SEARCH GET {resp.url} -> {resp.status_code}")
        resp.raise_for_status()
        data = resp.json()
        logger.info(f"TextSearch status={data.get('status')} results={len(data.get('results', []))} has_next={bool(data.get('next_page_token'))}")
        if data.get("status") not in ("OK", "ZERO_RESULTS"):
            logger.warning(f"TextSearch error_message={data.get('error_message')}")
        return data
    except Exception as e:
        logger.exception(f"TextSearch request failed: {e}")
        raise


def nearby_search(location, radius, keyword=None, pagetoken=None, max_retries=3, backoff=2.0):
    if DRY_RUN:
        logger.info(f"[DRY_RUN] nearby_search location={location} radius={radius} keyword={keyword} token={bool(pagetoken)}")
        return {"status": "OK", "results": [], "next_page_token": None}

    params = {
        "location": location,  # "lat,lng"
        "radius": radius,      # meters (max 50,000)
        "key": API_KEY,
    }
    if keyword:
        params["keyword"] = keyword
    if pagetoken:
        params["pagetoken"] = pagetoken

    last_exc = None
    for attempt in range(1, max_retries + 1):
        try:
            resp = requests.get(NEARBY_URL, params=params, timeout=20)
            logger.debug(f"NEARBY GET {resp.url} -> {resp.status_code}")
            if 500 <= resp.status_code < 600:
                raise requests.HTTPError(f"Server error {resp.status_code}", response=resp)
            resp.raise_for_status()
            data = resp.json()
            logger.info(f"Nearby status={data.get('status')} results={len(data.get('results', []))} has_next={bool(data.get('next_page_token'))}")
            return data
        except Exception as e:
            last_exc = e
            logger.warning(f"Nearby attempt {attempt}/{max_retries} failed: {e}")
            if attempt < max_retries:
                time.sleep(backoff * attempt)
            else:
                logger.error("Nearby exhausted retries; continuing with ZERO_RESULTS")
                return {"status": "ZERO_RESULTS", "results": []}


def ensure_headers(ws):
    """
    Ensure worksheet has the expected headers including City.
    If headers missing or older format, set/update them.
    """
    expected = ["Name", "Address", "City", "Country", "State", "Postcode", "Phone", "Email", "Website"]
    if ws.max_row == 0:
        ws.append(expected)
        return
    # Check header row
    current = [cell.value for cell in ws[1]]
    if current != expected:
        # Rebuild header if missing or mismatched
        for col_idx, title in enumerate(expected, start=1):
            ws.cell(row=1, column=col_idx, value=title)


def append_row_to_excel(row, filename=OUTPUT_FILENAME):
    """
    Append a single row to the Excel file, creating it and adding header if needed.
    Saves immediately so progress is never lost.
    """
    try:
        if os.path.exists(filename):
            wb = load_workbook(filename)
            ws = wb.active
            ensure_headers(ws)
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Snowboard Shops"
            ensure_headers(ws)
        ws.append([
            row["name"],
            row["address"],
            row.get("city", ""),
            row["country"],
            row["state"],
            row["postcode"],
            row["phone"],
            row["email"],
            row["website"]
        ])
        wb.save(filename)
        logger.debug(f"Appended and saved row to {filename}: {row.get('name','')}")
    except Exception as e:
        logger.exception(f"Failed incremental save to {filename}: {e}")
        raise


def scrape_snowboard_shops(query="snowboard shop", location=None, radius=None, max_pages=3, region=None):
    """
    Text Search scrape. Note: TextSearch exposes up to ~3 pages (~60 results) per query.
    """
    logger.info(f"Starting scrape: query='{query}' location='{location}' radius='{radius}' region='{region}' max_pages={max_pages}")
    results = []
    pagetoken = None
    pages = 0

    while pages < max_pages:
        logger.debug(f"Fetching page {pages+1} pagetoken_present={bool(pagetoken)}")
        data = text_search(query=query, location=location, radius=radius, pagetoken=pagetoken, region=region)
        status = data.get("status")
        if status == "ZERO_RESULTS":
            logger.info("No results for this query/region.")
            break
        if status != "OK":
            logger.error(f"Stopping on non-OK status: {status} | {data.get('error_message')}")
            break

        for idx, item in enumerate(data.get("results", []), start=1):
            place_id = item.get("place_id")
            summary = f"{item.get('name', '')} | {item.get('formatted_address', '')}"
            logger.debug(f"Result {idx}: place_id={place_id} {summary}")
            if not place_id:
                continue

            d = place_details(place_id)
            if d.get("status") != "OK":
                logger.debug(f"Skipping place_id={place_id} due to status={d.get('status')}")
                continue

            detail = d.get("result", {})
            comp = extract_components(detail.get("address_components", []))

            row = {
                "name": detail.get("name", ""),
                "address": detail.get("formatted_address", ""),
                "city": comp["city"],
                "country": comp["country"],
                "state": comp["state"],
                "postcode": comp["postcode"],
                "phone": detail.get("international_phone_number") or detail.get("formatted_phone_number") or "",
                "email": "",  # Places API rarely provides email
                "website": detail.get("website", ""),
            }
            results.append(row)
            if INCREMENTAL_SAVE:
                append_row_to_excel(row)

        pagetoken = data.get("next_page_token")
        pages += 1
        if not pagetoken:
            logger.info("No next_page_token; finished pagination.")
            break
        logger.debug("next_page_token received; sleeping 4s to let it become valid...")
        time.sleep(4.0)

    logger.info(f"Scrape complete. Total rows collected: {len(results)}")
    return results


def nearby_grid_scrape(centers, radius=30000, keyword="snowboard shop", max_pages=3):
    """
    Nearby Search grid sweep. Each center can return up to ~3 pages (~60 results).
    Sweep multiple centers and de-duplicate by place_id for broader coverage.
    """
    seen_place_ids = set()
    rows = []
    for c in centers:
        logger.info(f"Grid cell center={c} radius={radius}")
        pagetoken = None
        pages = 0
        while pages < max_pages:
            data = nearby_search(location=c, radius=radius, keyword=keyword, pagetoken=pagetoken)
            status = data.get("status")
            if status == "ZERO_RESULTS":
                break
            if status != "OK":
                logger.warning(f"Nearby non-OK: {status} | {data.get('error_message')}")
                break

            for item in data.get("results", []):
                place_id = item.get("place_id")
                if not place_id or place_id in seen_place_ids:
                    continue
                seen_place_ids.add(place_id)

                d = place_details(place_id)
                if d.get("status") != "OK":
                    continue
                detail = d.get("result", {})
                comp = extract_components(detail.get("address_components", []))
                row = {
                    "name": detail.get("name", ""),
                    "address": detail.get("formatted_address", ""),
                    "city": comp["city"],
                    "country": comp["country"],
                    "state": comp["state"],
                    "postcode": comp["postcode"],
                    "phone": detail.get("international_phone_number") or detail.get("formatted_phone_number") or "",
                    "email": "",
                    "website": detail.get("website", ""),
                }
                rows.append(row)
                if INCREMENTAL_SAVE:
                    append_row_to_excel(row)

            pagetoken = data.get("next_page_token")
            pages += 1
            if not pagetoken:
                break
            logger.debug("Nearby next_page_token received; sleeping 4s...")
            time.sleep(4.0)
    logger.info(f"Grid scrape collected {len(rows)} unique places")
    return rows


def write_to_excel(rows, filename=OUTPUT_FILENAME):
    """
    Batch write. Use INCREMENTAL_SAVE=1 to also write rows as they are collected.
    """
    try:
        if os.path.exists(filename):
            wb = load_workbook(filename)
            ws = wb.active
            # If header missing, add it (e.g., if created empty)
            if ws.max_row == 0:
                ensure_headers(ws)
            else:
                ensure_headers(ws)
        else:
            wb = Workbook()
            ws = wb.active
            ws.title = "Snowboard Shops"
            ensure_headers(ws)

        for r in rows:
            ws.append([
                r["name"],
                r["address"],
                r.get("city", ""),
                r["country"],
                r["state"],
                r["postcode"],
                r["phone"],
                r["email"],
                r["website"]
            ])

        wb.save(filename)
        logger.info(f"Saved workbook: {filename}")
        print(f"Wrote {len(rows)} rows to {filename}")
    except Exception as e:
        logger.exception(f"Failed to write Excel file {filename}: {e}")
        raise


def scrape_many(queries, regions=None, locations=None, radius=None):
    """
    Batch Text Search across multiple queries/regions/locations; de-duplicate by (name,address).
    """
    seen = set()
    all_rows = []
    for q in queries:
        for r in (regions or [None]):
            for loc in (locations or [None]):
                logger.info(f"Batch: query='{q}' region='{r}' location='{loc}'")
                rows = scrape_snowboard_shops(query=q, region=r, location=loc, radius=radius, max_pages=3)
                for row in rows:
                    key = (row["name"], row["address"])
                    if key in seen:
                        continue
                    seen.add(key)
                    all_rows.append(row)
                    if INCREMENTAL_SAVE:
                        append_row_to_excel(row)
    return all_rows


# Countries and centers for world sweep
ISO_COUNTRIES = [
    "US","CA","MX","BR","AR","CL","CO","PE","VE","UY","PY","BO","EC","GY","SR","GF",
    "GB","IE","FR","DE","ES","PT","IT","CH","AT","NL","BE","LU","DK","NO","SE","FI","IS",
    "PL","CZ","SK","HU","RO","BG","GR","TR","UA","MD","BY","LT","LV","EE","MT","CY","SI","HR","BA","RS","ME","MK","AL","XK",
    "RU","KZ","AZ","AM","GE",
    "CN","JP","KR","HK","MO","TW",
    "IN","PK","BD","LK","NP","BT","MV",
    "TH","MY","SG","ID","PH","VN","KH","LA","MM","BN","TL",
    "AU","NZ","FJ","PG","WS","TO","SB","VU",
    "ZA","EG","NG","KE","TZ","UG","GH","CI","SN","DZ","MA","TN","LY","ET","SD","CM","AO","ZM","ZW","MW","MZ","BW","NA","RW","BI","GM","GW","SL","LR","GN","NE","ML","BF","MR","EH","SO","DJ","ER","SN",
    "AE","SA","QA","KW","BH","OM","JO","LB","PS","IQ","IR","YE","SY","AF"
]

# Minimal per-country centers (capitals/major cities). Extend for better coverage.
COUNTRY_CENTERS = {
    "US": ["40.7128,-74.0060","34.0522,-118.2437","41.8781,-87.6298","47.6062,-122.3321","39.7392,-104.9903"],
    "CA": ["45.4215,-75.6972","43.6532,-79.3832","49.2827,-123.1207","51.0447,-114.0719"],
    "GB": ["51.5074,-0.1278","53.4808,-2.2426","55.9533,-3.1883"],
    "AU": ["-33.8688,151.2093","-37.8136,144.9631","-27.4698,153.0251","-31.9523,115.8613"],
    "NZ": ["-36.8485,174.7633","-41.2865,174.7762","-43.5321,172.6362"],
    "DE": ["52.5200,13.4050","48.1351,11.5820","50.1109,8.6821"],
    "FR": ["48.8566,2.3522","45.7640,4.8357","43.6047,1.4442"],
    "ES": ["40.4168,-3.7038","41.3874,2.1686","37.3891,-5.9845"],
    "IT": ["45.4642,9.1900","41.9028,12.4964","40.8518,14.2681"],
    "JP": ["35.6762,139.6503","34.6937,135.5023","43.0621,141.3544"],
    "CN": ["39.9042,116.4074","31.2304,121.4737","22.5431,114.0579"],
    "SE": ["59.3293,18.0686","57.7089,11.9746","55.604981,13.003822"],
    "NO": ["59.9139,10.7522","60.39299,5.32415","58.96998,5.73311"],
    "CH": ["47.3769,8.5417","46.2044,6.1432","46.9480,7.4474"],
    "AT": ["48.2082,16.3738","47.0707,15.4395","48.3069,14.2858"],
    # Fallback: capital only for others
}

def centers_for_country(cc):
    if cc in COUNTRY_CENTERS:
        return COUNTRY_CENTERS[cc]
    CAPITALS = {
        "BR":"-15.793889,-47.882778","AR":"-34.6037,-58.3816","CL":"-33.4489,-70.6693","CO":"4.7110,-74.0721",
        "MX":"19.4326,-99.1332","IE":"53.3498,-6.2603","DK":"55.6761,12.5683","FI":"60.1699,24.9384","IS":"64.1466,-21.9426",
        "PL":"52.2297,21.0122","CZ":"50.0755,14.4378","SK":"48.1486,17.1077","HU":"47.4979,19.0402","RO":"44.4268,26.1025",
        "BG":"42.6977,23.3219","GR":"37.9838,23.7275","TR":"41.0082,28.9784","UA":"50.4501,30.5234","LT":"54.6872,25.2797",
        "LV":"56.9496,24.1052","EE":"59.4370,24.7536","MT":"35.8997,14.5146","CY":"35.1856,33.3823","SI":"46.0569,14.5058",
        "HR":"45.8150,15.9819","RS":"44.7866,20.4489","BA":"43.8563,18.4131","ME":"42.4410,19.2636","MK":"41.9973,21.4280",
        "AL":"41.3275,19.8187","RU":"55.7558,37.6173","KZ":"51.1694,71.4491","AZ":"40.4093,49.8671","AM":"40.1792,44.4991","GE":"41.7151,44.8271",
        "IN":"28.6139,77.2090","PK":"33.6844,73.0479","BD":"23.8103,90.4125","LK":"6.9271,79.8612","NP":"27.7172,85.3240",
        "TH":"13.7563,100.5018","MY":"3.1390,101.6869","SG":"1.3521,103.8198","ID":"-6.2088,106.8456","PH":"14.5995,120.9842",
        "VN":"21.0278,105.8342","KH":"11.5564,104.9282","LA":"17.9757,102.6331","MM":"16.8409,96.1735","BN":"4.9031,114.9398","TL":"-8.5569,125.5603",
        "FJ":"-18.1248,178.4501","PG":"-9.4438,147.1803","WS":"-13.8507,-171.7514","TO":"-21.1394,-175.2044","SB":"-9.433,159.95","VU":"-17.7333,168.3273",
        "ZA":"-25.7461,28.1881","EG":"30.0444,31.2357","NG":"9.0765,7.3986","KE":"-1.2921,36.8219","TZ":"-6.7924,39.2083","UG":"0.3476,32.5825",
        "GH":"5.6037,-0.1870","CI":"5.359,-4.008","SN":"14.7167,-17.4677","DZ":"36.7538,3.0588","MA":"33.5731,-7.5898","TN":"36.8065,10.1815",
        "LY":"32.8872,13.1913","ET":"9.0108,38.7610","SD":"15.5007,32.5599","CM":"3.8480,11.5021","AO":"-8.8383,13.2344","ZM":"-15.3875,28.3228",
        "ZW":"-17.8252,31.0335","MW":"-13.9626,33.7741","MZ":"-25.9653,32.5892","BW":"-24.6282,25.9231","NA":"-22.5600,17.0658","RW":"-1.9441,30.0619",
        "BI":"-3.3818,29.3622","GM":"13.4549,-16.5790","GW":"11.8611,-15.5840","SL":"8.4657,-13.2317","LR":"6.3156,-10.8074","GN":"9.6412,-13.5784",
        "NE":"13.5116,2.1254","ML":"12.6392,-8.0029","BF":"12.3714,-1.5197","MR":"18.0735,-15.9582","EH":"27.125,-13.162","SO":"2.0469,45.3182",
        "DJ":"11.5742,43.1456","ER":"15.3229,38.9251","AE":"25.2048,55.2708","SA":"24.7136,46.6753","QA":"25.2854,51.5310","KW":"29.3759,47.9774",
        "BH":"26.2285,50.5860","OM":"23.5880,58.3829","JO":"31.9539,35.9106","LB":"33.8938,35.5018","PS":"31.9522,35.2339","IQ":"33.3152,44.3661",
        "IR":"35.6892,51.3890","YE":"15.3694,44.1910","SY":"33.5138,36.2765","AF":"34.5553,69.2075"
    }
    return [CAPITALS.get(cc)] if CAPITALS.get(cc) else []


def world_nearby_sweep(keyword="snowboard shop", radius=30000, max_pages=3):
    seen_place_ids = set()
    rows = []
    countries = ISO_COUNTRIES
    if TEST_COUNTRIES:
        countries = [c.strip() for c in TEST_COUNTRIES.split(",") if c.strip()]
        logger.info(f"TEST_COUNTRIES active: {countries}")
    for cc in countries:
        centers = centers_for_country(cc)
        if not centers:
            logger.info(f"No centers for country {cc}; skipping (extend COUNTRY_CENTERS).")
            continue
        logger.info(f"Sweeping {cc} with {len(centers)} centers")
        for c in centers:
            pagetoken = None
            pages = 0
            while pages < max_pages:
                data = nearby_search(location=c, radius=radius, keyword=keyword, pagetoken=pagetoken)
                status = data.get("status")
                if status == "ZERO_RESULTS":
                    break
                if status != "OK":
                    logger.warning(f"{cc} center={c} Nearby non-OK: {status} | {data.get('error_message')}")
                    break
                for item in data.get("results", []):
                    place_id = item.get("place_id")
                    if not place_id or place_id in seen_place_ids:
                        continue
                    seen_place_ids.add(place_id)
                    d = place_details(place_id)
                    if d.get("status") != "OK":
                        continue
                    detail = d.get("result", {})
                    comp = extract_components(detail.get("address_components", []))
                    row = {
                        "name": detail.get("name", ""),
                        "address": detail.get("formatted_address", ""),
                        "city": comp["city"],
                        "country": comp["country"],
                        "state": comp["state"],
                        "postcode": comp["postcode"],
                        "phone": detail.get("international_phone_number") or detail.get("formatted_phone_number") or "",
                        "email": "",
                        "website": detail.get("website", ""),
                    }
                    rows.append(row)
                    if INCREMENTAL_SAVE:
                        append_row_to_excel(row)
                pagetoken = data.get("next_page_token")
                pages += 1
                if not pagetoken:
                    break
                time.sleep(4.0)
    logger.info(f"World sweep collected {len(rows)} unique places")
    return rows

# --- Helpers for tiling ---
def km_to_deg_lat(km: float) -> float:
    return km / 111.32

def km_to_deg_lng(km: float, lat_deg: float) -> float:
    import math
    return km / (111.32 * math.cos(math.radians(lat_deg)))

def parse_latlng_str(s: str):
    lat_str, lng_str = s.split(",")
    return float(lat_str), float(lng_str)

def format_latlng(lat: float, lng: float):
    return f"{lat:.6f},{lng:.6f}"

def hex_tiles_around_center(center: str, step_km: float = 50.0, rings: int = 2):
    lat0, lng0 = parse_latlng_str(center)
    dlat = km_to_deg_lat(step_km)
    dlng = km_to_deg_lng(step_km, lat0)

    tiles = [center]
    offsets = [
        (0, 0),
        (1, 0), (-1, 0),
        (0.5, 0.866), (-0.5, 0.866),
        (0.5, -0.866), (-0.5, -0.866),
    ]
    for r in range(1, rings + 1):
        for ox, oy in offsets:
            lat = lat0 + (oy * r) * dlat
            lng = lng0 + (ox * r) * dlng
            tiles.append(format_latlng(lat, lng))
    return list(dict.fromkeys(tiles))


def world_nearby_tiled_sweep(keyword="snowboard shop", radius=30000, step_km=50.0, rings=2, max_pages=3):
    seen_place_ids = set()
    rows = []
    countries = ISO_COUNTRIES
    if TEST_COUNTRIES:
        countries = [c.strip() for c in TEST_COUNTRIES.split(",") if c.strip()]
        logger.info(f"TEST_COUNTRIES active: {countries}")
    if TEST_STEP_KM > 0:
        step_km = TEST_STEP_KM
    if TEST_RINGS > 0:
        rings = TEST_RINGS

    for cc in countries:
        centers = centers_for_country(cc)
        if not centers:
            logger.info(f"No centers for country {cc}; skipping (extend COUNTRY_CENTERS).")
            continue
        logger.info(f"Tiled sweep {cc}: {len(centers)} base centers, step_km={step_km}, rings={rings}")
        for base in centers:
            tiles = hex_tiles_around_center(base, step_km=step_km, rings=rings)
            for c in tiles:
                pagetoken = None
                pages = 0
                while pages < max_pages:
                    data = nearby_search(location=c, radius=radius, keyword=keyword, pagetoken=pagetoken)
                    status = data.get("status")
                    if status == "ZERO_RESULTS":
                        break
                    if status != "OK":
                        logger.warning(f"{cc} tile={c} Nearby non-OK: {status} | {data.get('error_message')}")
                        break
                    for item in data.get("results", []):
                        place_id = item.get("place_id")
                        if not place_id or place_id in seen_place_ids:
                            continue
                        seen_place_ids.add(place_id)
                        d = place_details(place_id)
                        if d.get("status") != "OK":
                            continue
                        detail = d.get("result", {})
                        comp = extract_components(detail.get("address_components", []))
                        row = {
                            "name": detail.get("name", ""),
                            "address": detail.get("formatted_address", ""),
                            "city": comp["city"],
                            "country": comp["country"],
                            "state": comp["state"],
                            "postcode": comp["postcode"],
                            "phone": detail.get("international_phone_number") or detail.get("formatted_phone_number") or "",
                            "email": "",
                            "website": detail.get("website", ""),
                        }
                        rows.append(row)
                        if INCREMENTAL_SAVE:
                            append_row_to_excel(row)
                    pagetoken = data.get("next_page_token")
                    pages += 1
                    if not pagetoken:
                        break
                    time.sleep(4.0)
    logger.info(f"Tiled world sweep collected {len(rows)} unique places")
    return rows


if __name__ == "__main__":
    if not API_KEY and not DRY_RUN:
        raise RuntimeError("Set GOOGLE_API_KEY environment variable.")
    final_rows = world_nearby_tiled_sweep(
        keyword="snowboard shop",
        radius=30000,
        step_km=50.0,
        rings=2,
        max_pages=3
    )
    if INCREMENTAL_SAVE:
        logger.info(
            "Incremental save enabled; skipped final batch write to avoid duplicate rows in %s.",
            OUTPUT_FILENAME,
        )
        print(f"Incremental save complete. Rows were written during collection to {OUTPUT_FILENAME}")
    else:
        write_to_excel(final_rows, filename=OUTPUT_FILENAME)