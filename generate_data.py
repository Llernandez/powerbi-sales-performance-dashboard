"""
Generate a synthetic sales dataset for a fictional US outdoor-gear retailer
("Ridgeway Outfitters"). Used as the data source for a Power BI portfolio piece.

Output (data/):
  Sales.csv      order lines (fact) - contains a few deliberate data-quality issues
  Products.csv   product dimension
  Customers.csv  customer dimension - region names deliberately inconsistent
  Regions.csv    region dimension
  Targets.csv    monthly sales targets by region

Deliberate data-quality issues (to show cleaning in Power Query):
  1. ~0.4% exact duplicate rows in Sales
  2. DiscountPct left blank instead of 0 in some rows
  3. ProductID with trailing spaces in some rows
  4. Channel written in lowercase in some rows ("online")
  5. Customers.Region with inconsistent case / whitespace ("west ", "WEST")

Standard library only. Deterministic (fixed seed).
"""

import csv
import math
import random
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path

SEED = 42
START = date(2023, 1, 1)
END = date(2025, 12, 31)
OUT = Path(__file__).resolve().parent / "data"

rng = random.Random(SEED)

# --------------------------------------------------------------------------
# Regions & geography
# --------------------------------------------------------------------------
REGIONS = ["West", "Central", "East", "South"]
REGION_SHARE = {"West": 0.32, "Central": 0.16, "East": 0.28, "South": 0.24}
# Year-over-year demand multiplier per region (the "story" in the data)
REGION_GROWTH = {
    "West":    {2023: 1.00, 2024: 1.11, 2025: 1.22},
    "Central": {2023: 1.00, 2024: 0.97, 2025: 0.86},   # declining
    "East":    {2023: 1.00, 2024: 1.09, 2025: 1.17},
    "South":   {2023: 1.00, 2024: 1.21, 2025: 1.46},   # fastest growing
}
CITIES = {
    "West": [("Los Angeles", "CA"), ("San Francisco", "CA"), ("San Diego", "CA"),
             ("Seattle", "WA"), ("Portland", "OR"), ("Denver", "CO"),
             ("Phoenix", "AZ"), ("Salt Lake City", "UT")],
    "Central": [("Chicago", "IL"), ("Minneapolis", "MN"), ("Kansas City", "MO"),
                ("Columbus", "OH"), ("Detroit", "MI"), ("Milwaukee", "WI")],
    "East": [("New York", "NY"), ("Boston", "MA"), ("Philadelphia", "PA"),
             ("Newark", "NJ"), ("Richmond", "VA"), ("Baltimore", "MD")],
    "South": [("Austin", "TX"), ("Dallas", "TX"), ("Houston", "TX"),
              ("Miami", "FL"), ("Orlando", "FL"), ("Atlanta", "GA"),
              ("Charlotte", "NC"), ("Nashville", "TN")],
}

# --------------------------------------------------------------------------
# Products
# --------------------------------------------------------------------------
# subcategory: (price_min, price_max, cost_ratio_min, cost_ratio_max, item nouns)
CATALOG = {
    "Camping": {
        "Tents": (149, 449, 0.52, 0.60, ["2P Tent", "4P Tent", "Ultralight Tent", "Family Dome Tent"]),
        "Sleeping Bags": (79, 249, 0.50, 0.58, ["20F Sleeping Bag", "Down Sleeping Bag", "Synthetic Sleeping Bag"]),
        "Camp Kitchen": (24, 119, 0.42, 0.50, ["Camp Stove", "Cookset", "Insulated Mug", "Cooler"]),
    },
    "Hiking": {
        "Backpacks": (59, 219, 0.48, 0.56, ["Daypack 24L", "Trekking Pack 45L", "Expedition Pack 65L"]),
        "Trekking Poles": (39, 119, 0.45, 0.52, ["Carbon Trekking Poles", "Aluminum Trekking Poles"]),
        "Navigation": (29, 299, 0.55, 0.65, ["Compass", "GPS Watch", "Altimeter"]),
    },
    "Apparel": {
        "Jackets": (89, 349, 0.45, 0.53, ["Rain Shell", "Insulated Jacket", "Fleece Jacket", "Down Parka"]),
        "Base Layers": (34, 89, 0.38, 0.45, ["Merino Base Layer Top", "Merino Base Layer Bottom"]),
        "Pants": (49, 129, 0.42, 0.50, ["Hiking Pants", "Convertible Pants", "Softshell Pants"]),
    },
    "Footwear": {
        "Hiking Boots": (109, 259, 0.60, 0.68, ["Waterproof Hiking Boots", "Mid Hiking Boots"]),
        "Trail Runners": (89, 169, 0.60, 0.68, ["Trail Running Shoes", "Approach Shoes"]),
    },
    "Accessories": {
        "Headlamps": (19, 69, 0.32, 0.40, ["Headlamp 300lm", "Rechargeable Headlamp"]),
        "Water Bottles": (14, 44, 0.28, 0.36, ["Insulated Bottle", "Filter Bottle"]),
        "Gloves": (19, 59, 0.35, 0.42, ["Liner Gloves", "Insulated Gloves"]),
    },
}
LINE_NAMES = ["Ridgeline", "Basecamp", "Granite", "Cascade", "Trailhead", "Summit", "Alder", "Northfork"]

# Monthly demand index per category (Jan..Dec)
SEASONALITY = {
    "Camping":     [0.5, 0.6, 0.8, 1.0, 1.4, 1.7, 1.8, 1.5, 1.0, 0.7, 0.8, 1.2],
    "Hiking":      [0.6, 0.7, 0.9, 1.2, 1.4, 1.5, 1.5, 1.4, 1.3, 1.0, 0.8, 1.1],
    "Apparel":     [1.3, 1.0, 0.8, 0.7, 0.6, 0.5, 0.5, 0.6, 0.9, 1.4, 1.7, 2.0],
    "Footwear":    [0.7, 0.8, 1.1, 1.3, 1.3, 1.1, 1.0, 1.0, 1.2, 1.2, 1.0, 1.1],
    "Accessories": [0.8, 0.8, 0.9, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.0, 1.3, 1.9],
}
RETURN_RATE = {"Camping": 0.04, "Hiking": 0.035, "Apparel": 0.07, "Footwear": 0.13, "Accessories": 0.02}

# Overall monthly traffic index (Jan..Dec)
MONTH_TRAFFIC = [0.75, 0.72, 0.85, 0.95, 1.05, 1.15, 1.18, 1.05, 0.95, 0.95, 1.30, 1.60]
BASE_ORDERS_PER_DAY = 24.0


def make_products():
    products = []
    pid = 1
    for cat, subs in CATALOG.items():
        for sub, (pmin, pmax, cmin, cmax, nouns) in subs.items():
            for noun in nouns:
                # 1-2 product lines per noun
                for line in rng.sample(LINE_NAMES, rng.choice([1, 2])):
                    price = round(rng.uniform(pmin, pmax)) - 0.01
                    cost = round(price * rng.uniform(cmin, cmax), 2)
                    launch = START - timedelta(days=rng.randint(30, 900))
                    # a few products launched during the period
                    if rng.random() < 0.12:
                        launch = START + timedelta(days=rng.randint(60, 800))
                    products.append({
                        "ProductID": f"P{pid:03d}",
                        "ProductName": f"{line} {noun}",
                        "Category": cat,
                        "Subcategory": sub,
                        "UnitCost": cost,
                        "ListPrice": price,
                        "LaunchDate": launch.isoformat(),
                    })
                    pid += 1
    return products


def poisson(lam):
    # Knuth for small lambda, normal approximation for large
    if lam > 30:
        return max(0, int(round(rng.gauss(lam, math.sqrt(lam)))))
    l_exp, k, p = math.exp(-lam), 0, 1.0
    while True:
        k += 1
        p *= rng.random()
        if p <= l_exp:
            return k - 1


def discount_for(d: date, cat: str) -> float:
    # Black Friday / Cyber Monday week
    bf = date(d.year, 11, 22) + timedelta(days=(4 - date(d.year, 11, 22).weekday()) % 7)
    if bf <= d <= bf + timedelta(days=4):
        return rng.choice([0.20, 0.25, 0.30])
    if d.month == 12 and d.day <= 24:
        return rng.choice([0.0, 0.10, 0.10, 0.15])
    if d.month == 2 and cat == "Apparel":       # winter clearance
        return rng.choice([0.15, 0.20, 0.25])
    if d.month == 8 and cat == "Camping":       # end-of-summer clearance
        return rng.choice([0.15, 0.20])
    return rng.choice([0.0, 0.0, 0.0, 0.0, 0.0, 0.05, 0.10])


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    products = make_products()
    by_cat = defaultdict(list)
    for p in products:
        by_cat[p["Category"]].append(p)

    customers = []                      # dicts
    active = {r: [] for r in REGIONS}   # customer ids per region
    cust_seq = [0]

    def new_customer(region, signup):
        cust_seq[0] += 1
        cid = f"C{cust_seq[0]:05d}"
        city, state = rng.choice(CITIES[region])
        segment = "Business" if rng.random() < 0.14 else "Consumer"
        customers.append({"CustomerID": cid, "Segment": segment, "City": city,
                          "State": state, "Region": region, "SignupDate": signup.isoformat()})
        active[region].append((cid, segment))
        return cid, segment

    # existing customer base before 2023
    for r in REGIONS:
        for _ in range(int(900 * REGION_SHARE[r])):
            new_customer(r, START - timedelta(days=rng.randint(1, 540)))

    sales = []
    order_seq = 0
    d = START
    while d <= END:
        mi = d.month - 1
        weekday_factor = 1.15 if d.weekday() >= 5 else 0.94
        for r in REGIONS:
            lam = (BASE_ORDERS_PER_DAY * REGION_SHARE[r] * MONTH_TRAFFIC[mi]
                   * weekday_factor * REGION_GROWTH[r][d.year])
            for _ in range(poisson(lam)):
                order_seq += 1
                oid = f"SO{order_seq:06d}"
                years_in = (d - START).days / 365.0
                p_new = 0.36 - 0.05 * years_in
                if rng.random() < p_new or not active[r]:
                    cid, segment = new_customer(r, d)
                else:
                    cid, segment = rng.choice(active[r])
                online_share = 0.52 + 0.05 * years_in
                channel = "Online" if rng.random() < online_share else "Retail Store"
                ship = d + timedelta(days=rng.randint(1, 3) if channel == "Online" else 0)
                n_lines = rng.choices([1, 2, 3, 4], weights=[50, 30, 15, 5])[0]
                cat_weights = [SEASONALITY[c][mi] for c in CATALOG]
                for line in range(1, n_lines + 1):
                    cat = rng.choices(list(CATALOG), weights=cat_weights)[0]
                    candidates = [p for p in by_cat[cat] if p["LaunchDate"] <= d.isoformat()]
                    prod = rng.choice(candidates)
                    qty = rng.choices([1, 2, 3], weights=[80, 15, 5])[0]
                    if segment == "Business":
                        qty = rng.randint(2, 6)
                    price = prod["ListPrice"]
                    if d.year == 2025:                 # 4% price increase in 2025
                        price = round(price * 1.04, 2)
                    disc = discount_for(d, cat)
                    returned = "Yes" if rng.random() < RETURN_RATE[cat] else "No"
                    sales.append({
                        "OrderID": oid, "OrderLine": line,
                        "OrderDate": d.isoformat(), "ShipDate": ship.isoformat(),
                        "CustomerID": cid, "ProductID": prod["ProductID"],
                        "Channel": channel, "Quantity": qty, "UnitPrice": price,
                        "DiscountPct": disc, "Returned": returned,
                    })
        d += timedelta(days=1)

    # ---------------- targets: plan = prior-year actual * 1.12 -------------
    product_by_id = {p["ProductID"]: p for p in products}
    cust_region = {c["CustomerID"]: c["Region"] for c in customers}
    actual = defaultdict(float)
    for s in sales:
        net = s["Quantity"] * s["UnitPrice"] * (1 - s["DiscountPct"])
        actual[(cust_region[s["CustomerID"]], s["OrderDate"][:7])] += net
    targets = []
    for r in REGIONS:
        for y in (2023, 2024, 2025):
            for m in range(1, 13):
                key = f"{y}-{m:02d}"
                if y == 2023:
                    t = actual[(r, key)] * rng.uniform(0.95, 1.06)
                else:
                    t = actual[(r, f"{y-1}-{m:02d}")] * 1.12 * rng.uniform(0.97, 1.03)
                targets.append({"Region": r, "MonthStart": f"{key}-01",
                                "TargetAmount": round(t, -2)})

    # ---------------- inject data-quality issues ----------------------------
    for s in sales:
        if s["DiscountPct"] == 0 and rng.random() < 0.06:
            s["DiscountPct"] = ""
        if rng.random() < 0.01:
            s["ProductID"] = s["ProductID"] + "  "
        if s["Channel"] == "Online" and rng.random() < 0.03:
            s["Channel"] = "online"
    dupes = rng.sample(sales, int(len(sales) * 0.004))
    sales.extend(dict(x) for x in dupes)
    sales.sort(key=lambda x: (x["OrderDate"], x["OrderID"], x["OrderLine"]))
    for c in customers:
        roll = rng.random()
        if roll < 0.03:
            c["Region"] = c["Region"].lower() + " "
        elif roll < 0.05:
            c["Region"] = c["Region"].upper()

    # ---------------- write -------------------------------------------------
    def write(name, rows):
        with open(OUT / name, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            w.writerows(rows)

    write("Sales.csv", sales)
    write("Products.csv", products)
    write("Customers.csv", customers)
    write("Targets.csv", targets)
    write("Regions.csv", [{"RegionID": i + 1, "Region": r} for i, r in enumerate(REGIONS)])

    print(f"products={len(products)} customers={len(customers)} "
          f"orders={order_seq} sales_rows={len(sales)} (dupes={len(dupes)})")


if __name__ == "__main__":
    main()
