# -*- coding: utf-8 -*-
"""
Flight route map - updated Dec 2026.
Reads airline_log.xlsx exactly as you keep it (Cancel = Y, Depart = UPCOMING, italics = unverified).
Writes one self-contained HTML file (logos embedded), so no local server is needed.

@author: shawn-asus
"""
print("Starting Analysis...")

import os, sys, json, math, base64, webbrowser
from collections import defaultdict
from datetime import date
import numpy as np
import pandas as pd
import openpyxl
import folium
from folium import plugins
from branca.element import Element

# File paths (pass a different folder as the first argument if you like)
base_dir = sys.argv[1] if len(sys.argv) > 1 else r"C:\Users\shawn-asus\Documents\Airline Log"
airline_log_path = os.path.join(base_dir, "airline_log.xlsx")
airport_data_path = os.path.join(base_dir, "airports.csv")
airlines_json_path = os.path.join(base_dir, "airlines.json")
images_folder = os.path.join(base_dir, "images")
output_path = os.path.join(base_dir, "flight_route_map_folium.html")

# ---------------------------------------------------------------- data
flight_df = pd.read_excel(airline_log_path, engine='openpyxl', na_values=[''], keep_default_na=False)

# italics in the Date column = unverified (no ticket info)
ws = openpyxl.load_workbook(airline_log_path).active
flight_df['Unverified'] = [bool(ws.cell(row=i + 2, column=1).font.i) for i in range(len(flight_df))]

flight_df['Date'] = pd.to_datetime(flight_df['Date'], errors='coerce')
today = pd.Timestamp(date.today())
flight_df['Cancelled'] = flight_df.get('Cancel', '').astype(str).str.strip().str.upper().eq('Y')
flight_df['Upcoming'] = (flight_df['Depart.*'].astype(str).str.strip().str.upper().eq('UPCOMING')
                         | (flight_df['Date'] > today)) & ~flight_df['Cancelled']
flight_df['Flown'] = ~flight_df['Cancelled'] & ~flight_df['Upcoming']
for col in ('From', 'To', 'IATA', 'Airline', 'Registration', 'Type'):
    flight_df[col] = flight_df[col].astype('string').str.strip()

airport_df = pd.read_csv(airport_data_path)
airport_info = {
    a['AIRCODE']: {'city': a['CITY'], 'lat': a['LAT'], 'lon': a['LON'], 'flights': 0}
    for _, a in airport_df.iterrows()
}

with open(airlines_json_path, 'r', encoding='utf-8') as f:
    airlines_data = json.load(f)
airline_info = {a['iata_code']: {'icao_code': a['icao_code'], 'name': a['name']}
                for a in airlines_data['data'] if a.get('iata_code')}

# logos are embedded as base64 so the HTML works anywhere (email it, double-click it, host it)
_logo_cache = {}
def get_airline_logo_html(iata_code):
    if pd.isna(iata_code) or iata_code not in airline_info:
        return ''
    icao = airline_info[iata_code]['icao_code']
    if icao not in _logo_cache:
        path = os.path.join(images_folder, f"{icao}.png")
        _logo_cache[icao] = ''
        if os.path.exists(path):
            with open(path, 'rb') as f:
                b64 = base64.b64encode(f.read()).decode()
            _logo_cache[icao] = f'<img src="data:image/png;base64,{b64}" height="20" style="vertical-align: middle;"> '
    return _logo_cache[icao]

airline_colors = {
    'DELTA': '#9b1631', 'UNITED': '#005daa', 'AMERICAN': '#DE1B23', 'ALASKA': 'darkblue',
    'SOUTHWEST': 'orange', 'JETBLUE': 'deepskyblue', 'SPIRIT': '#fcea44', 'FRONTIER': 'green',
    'HAWAIIAN': 'rebeccapurple', 'ALLEGIANT': 'gold', 'AIR CHINA': 'red', 'ANA': 'navy',
    'CHINA SOUTHERN': 'deepskyblue', 'AER LINGUS': 'forestgreen', 'LUFTHANSA': 'gold',
    'CONDOR': 'goldenrod', 'SPRING AIRLINES JAPAN': '#048C54', 'THOMAS COOK': 'goldenrod',
    'HAINAN': 'firebrick', 'US AIRWAYS': 'slategrey', 'VUELING': 'slategrey', 'IBERIA': '#da162a',
    'RYANAIR': '#2b4779', 'BRITISH AIRWAYS': '#EB2226', 'AEGEAN': '#94AACB', 'SKY EXPRESS': '#fc6335',
    'ASIANA': '#c8a165', 'JAPAN AIRLINES': '#e60012',
    # Add more airlines and their colors as needed
}

# ---------------------------------------------------------------- routes
route_info = defaultdict(lambda: defaultdict(list))
missing = set()
for _, flight in flight_df.iterrows():
    if flight['Upcoming']:
        continue                      # future flights are hidden from the map
    fc, tc = flight['From'], flight['To']
    if fc not in airport_info or tc not in airport_info:
        missing.update(c for c in (fc, tc) if c not in airport_info)
        continue
    if flight['Flown']:
        airport_info[fc]['flights'] += 1
        airport_info[tc]['flights'] += 1
    fcity, tcity = airport_info[fc]['city'], airport_info[tc]['city']
    route_key = tuple(sorted([(fcity, fc), (tcity, tc)]))
    direction = f"{fcity} ({fc})-{tcity} ({tc})"
    type_reg = ''
    if pd.notna(flight['Type']): type_reg += f" - {flight['Type']}"
    if pd.notna(flight['Registration']): type_reg += f" ({flight['Registration']})"
    route_info[route_key][direction].append({
        'airline': flight['Airline'],
        'flight_number': flight['Flight'],
        'date': flight['Date'].strftime('%d %b %Y') if pd.notna(flight['Date']) else 'date unknown',
        'type_reg': type_reg,
        'cancelled': flight['Cancelled'],
        'upcoming': flight['Upcoming'],
        'unverified': flight['Unverified'],
        'logo_html': get_airline_logo_html(flight['IATA']),
    })
if missing:
    print(f"Warning: not in airports.csv, skipped: {', '.join(sorted(missing))}")

def great_circle_distance(lat1, lon1, lat2, lon2):
    lat1, lon1, lat2, lon2 = map(math.radians, [lat1, lon1, lat2, lon2])
    a = math.sin((lat2-lat1)/2)**2 + math.cos(lat1)*math.cos(lat2)*math.sin((lon2-lon1)/2)**2
    return 6371 * 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))

def great_circle_route(lat1, lon1, lat2, lon2, num_points=100):
    """Great-circle points, kept continuous and placed on the map split at 100°E (Pacific in the middle)."""
    p1, l1, p2, l2 = map(math.radians, [lat1, lon1, lat2, lon2])
    d = 2 * math.asin(math.sqrt(math.sin((p2-p1)/2)**2 + math.cos(p1)*math.cos(p2)*math.sin((l2-l1)/2)**2))
    if d == 0:
        return []
    lats, lons = [], []
    for f in np.linspace(0, 1, num_points):
        A, B = math.sin((1-f)*d) / math.sin(d), math.sin(f*d) / math.sin(d)
        x = A*math.cos(p1)*math.cos(l1) + B*math.cos(p2)*math.cos(l2)
        y = A*math.cos(p1)*math.sin(l1) + B*math.cos(p2)*math.sin(l2)
        z = A*math.sin(p1) + B*math.sin(p2)
        lats.append(math.degrees(math.atan2(z, math.hypot(x, y))))
        lons.append(math.atan2(y, x))
    lons = np.degrees(np.unwrap(lons))          # no jumps across ±180 or 100°E
    lons = lons - 360 * math.ceil((lons.mean() - 100) / 360)   # put the whole line on the 100°E-split map
    return list(zip(lats, lons))

def adjust_longitude(lon):
    return lon - 360 if lon > 100 else lon

# ---------------------------------------------------------------- map
m = folium.Map(location=[30, -100], zoom_start=2, tiles='OpenStreetMap')
m.get_root().header.add_child(Element('<meta name="referrer" content="no-referrer-when-downgrade">'))

flown_layer = folium.FeatureGroup(name='Flown routes').add_to(m)
airport_layer = folium.FeatureGroup(name='Airports').add_to(m)

total_km = 0
extra_dots = defaultdict(set)
for route, directions in route_info.items():
    (city1, code1), (city2, code2) = route
    a1, a2 = airport_info[code1], airport_info[code2]
    coords = great_circle_route(a1['lat'], a1['lon'], a2['lat'], a2['lon'])
    dist = great_circle_distance(a1['lat'], a1['lon'], a2['lat'], a2['lon'])

    all_flights = [f for fl in directions.values() for f in fl]
    flown = [f for f in all_flights if not f['cancelled'] and not f['upcoming']]
    total_km += dist * len(flown)

    hover = f"<b>{dist:,.0f} km ({dist*0.621371:,.0f} mi)</b><br><br>"
    for direction, fl in directions.items():
        hover += f"{direction}:<br>"
        for f in fl:
            t = f"{f['logo_html']}{f['airline']} {f['flight_number']} - {f['date']}{f['type_reg']}"
            if f['unverified']: t = f"<i>{t}</i>"
            if f['cancelled']: t = f"<strike>{t}</strike> (Cancelled)"
            hover += t + "<br>"
        hover += "<br>"
    hover += f"Total Flights on Route: {len(flown)}"
    if not coords:
        continue

    # one color per airline on the route, most-flown airline first
    names = pd.Series([f['airline'].upper() for f in (flown or all_flights)]).value_counts().index.tolist()
    colors = [airline_colors.get(n, 'gray') for n in names]
    color = colors[0]

    # routes crossing the 100°E split (e.g. Europe-Asia) are drawn on both sides of the map
    copies = [coords]
    if max(lon for _, lon in coords) > 100:
        copies.append([(lat, lon - 360) for lat, lon in coords])
    # remember where route ends land away from the airport's usual dot, so a dot gets drawn there too
    for c in copies:
        for code, lon in ((code1, c[0][1]), (code2, c[-1][1])):
            if abs(lon - adjust_longitude(airport_info[code]['lon'])) > 1:
                extra_dots[code].add(round(lon, 4))

    for coords in copies:
      if flown:
        # shared routes: parallel lines side by side, one per airline
        w = 1.5 + min(len(flown), 8) * 0.5                 # thicker = flown more often
        k = len(colors)
        for i, c in enumerate(colors):
            plugins.PolyLineOffset(
                locations=coords, color=c, weight=w, opacity=0.85,
                offset=(i - (k - 1) / 2) * w,
                popup=folium.Popup(hover, max_width=360), tooltip=f"{code1} – {code2} ({len(flown)})",
            ).add_to(flown_layer)

for code, info in airport_info.items():
    if info['flights'] > 0:
        lat, lon0 = info['lat'], adjust_longitude(info['lon'])
        for lon in [lon0, *sorted(extra_dots.get(code, ()))]:
          folium.CircleMarker(
            location=(lat, lon), radius=5,
            popup=f"{info['city']} ({code}) [{info['flights']}]",
            color='black', fill=True, fillColor='white', fillOpacity=1, weight=1,
        ).add_to(airport_layer)
          folium.Marker((lat, lon), icon=folium.DivIcon(html=f'''
            <div style="font-size:10pt;color:yellow;white-space:nowrap;display:inline-block;transform:translate(10px,-50%);
                 text-shadow:-1px -1px 0 #000,1px -1px 0 #000,-1px 1px 0 #000,1px 1px 0 #000;">{code}</div>''',
            icon_anchor=(0, 0))).add_to(airport_layer)

plugins.Fullscreen().add_to(m)
folium.LayerControl(collapsed=False).add_to(m)

# ---------------------------------------------------------------- stats
flown_df = flight_df[flight_df['Flown']]

def generate_flight_statistics():
    airports = pd.concat([flown_df['From'], flown_df['To']])
    top_airports = airports.value_counts().head(10)
    month_order = ['January', 'February', 'March', 'April', 'May', 'June',
                   'July', 'August', 'September', 'October', 'November', 'December']
    months = flown_df['Date'].dt.strftime('%B').value_counts().reindex(month_order).fillna(0).astype(int)
    aircraft = flown_df['Type'].str.replace('?', '', regex=False).str.strip().value_counts()
    s = ("\n    Flight Statistics:\n    ------------------\n"
         f"    Flights flown: {len(flown_df)}  (plus {int(flight_df['Upcoming'].sum())} upcoming, "
         f"{int(flight_df['Cancelled'].sum())} cancelled)\n"
         f"    Unique Airports: {airports.nunique()}\n\n    Top 10 Airports by Flight Count:\n")
    for code, n in top_airports.items():
        s += f"    {code} ({airport_info.get(code, {}).get('city', '?')}): {n} flights\n"
    s += "\n    Top 10 Airlines by Flight Count:\n"
    for a, n in flown_df['Airline'].value_counts().head(10).items(): s += f"    {a}: {n} flights\n"
    s += "\n    Flights by Month (across all years):\n"
    for mo, n in months.items(): s += f"    {mo}: {n} flights\n"
    s += "\n    Top 10 Aircraft Types by Flight Count:\n"
    for a, n in aircraft.head(10).items(): s += f"    {a}: {n} flights\n"
    s += f"\n    Total Mileage of All Flights: {total_km:,.0f} km ({total_km*0.621371:,.0f} miles)\n"
    s += f"    That's {total_km/40075:.1f} times around the Earth, or {total_km/384400:.0%} of the way to the Moon.\n"
    return s

statistics = generate_flight_statistics()
print(statistics)

# ---- Stats box on the map (click to open). Everything is computed from the log each run.
def aircraft_family(t):
    t = str(t).replace('?', '').strip().upper()
    if t.startswith('7') and len(t) >= 3:
        return f"Boeing {t[:3]}" if t[:3] != '737' else 'Boeing 737'
    if t[:4] in ('A318', 'A319', 'A320', 'A321'): return 'Airbus A320 family'
    if t.startswith('A3'): return f"Airbus {t[:4]}"
    if t.startswith('E1'): return f"Embraer {t[:4]}"
    if 'CRJ' in t: return 'Bombardier CRJ'
    if 'Q400' in t or 'QX400' in t or 'DASH' in t: return 'Dash 8 Q400'
    if t.startswith('MD'): return 'MD-80 series'
    return t

def table(headers, rows, align=None):
    align = align or ['left'] + ['right'] * (len(headers) - 1)
    th = ''.join(f"<th style='text-align:{a}'>{h}</th>" for h, a in zip(headers, align))
    tr = ''.join('<tr>' + ''.join(f"<td style='text-align:{a}'>{v}</td>" for v, a in zip(r, align)) + '</tr>'
                 for r in rows)
    return f"<table><tr>{th}</tr>{tr}</table>"

yr = lambda d: f"{d:%Y}" if pd.notna(d) else '?'
typed = flown_df.dropna(subset=['Type']).copy()
typed['Family'] = typed['Type'].map(aircraft_family)
fam = typed['Family'].value_counts()
types = (typed.groupby('Type')
         .agg(n=('Type', 'size'), first=('Date', 'min'), last=('Date', 'max'), airlines=('Airline', 'nunique'))
         .sort_values(['n', 'first'], ascending=[False, True]))
once_types = types[types['n'] == 1].index.tolist()
regs = flown_df['Registration'].dropna().str.strip()
regs = regs[regs != '']
repeat_regs = regs.value_counts()[lambda s: s > 1]

ap = pd.concat([flown_df[['Date', 'From']].rename(columns={'From': 'A'}),
                flown_df[['Date', 'To']].rename(columns={'To': 'A'})])
aps = (ap.groupby('A').agg(n=('A', 'size'), first=('Date', 'min'), last=('Date', 'max'))
       .sort_values(['n', 'first'], ascending=[False, True]))
once_aps = aps[aps['n'] == 1].index.tolist()
new_per_year = ap.sort_values('Date').drop_duplicates('A')['Date'].dt.year.value_counts().sort_index()
best_year = new_per_year.idxmax() if len(new_per_year) else None

next_up = flight_df[flight_df['Upcoming']].sort_values('Date').head(1)
next_txt = ''
if len(next_up):
    r = next_up.iloc[0]
    next_txt = f"<div>Next up: <b>{r['From']} → {r['To']}</b> on {r['Date']:%d %b %Y}</div>"

aircraft_html = (
    f"<p>{len(typed)} flights on {len(types)} types ({len(fam)} families)</p>"
    "<b>By family</b>" + table(['Family', 'Flights'], fam.items())
    + "<b>By type</b>" + table(['Type', 'Flights', 'First', 'Last', 'Airlines'],
        [(t, r.n, yr(r['first']), yr(r['last']), r.airlines) for t, r in types.iterrows()])
    + (f"<p><b>Flown once:</b> {', '.join(once_types)}</p>" if once_types else '')
    + (f"<p><b>Same plane more than once:</b> "
       + ', '.join(f"{reg} ({n}×)" for reg, n in repeat_regs.items()) + "</p>" if len(repeat_regs) else '')
)
airports_html = (
    f"<p>{len(aps)} airports</p>"
    + table(['Airport', 'City', 'Visits', 'First', 'Last'],
            [(c, airport_info.get(c, {}).get('city', ''), r.n, yr(r['first']), yr(r['last']))
             for c, r in aps.iterrows()],
            ['left', 'left', 'right', 'right', 'right'])
    + (f"<p><b>Only once ({len(once_aps)}):</b> {', '.join(once_aps)}</p>" if once_aps else '')
    + "<b>New airports per year</b>" + table(['Year', 'New'], new_per_year.items())
)

card = f"""
<style>
  #statsbox {{position:fixed;bottom:24px;left:12px;z-index:9999;background:rgba(255,255,255,.96);color:#222;
     font:13px/1.45 system-ui,sans-serif;padding:8px 12px;border-radius:8px;box-shadow:0 1px 6px rgba(0,0,0,.35);
     max-width:420px;max-height:70vh;overflow-y:auto;}}
  #statsbox summary {{cursor:pointer;font-weight:600;}}
  #statsbox > details > summary {{font-size:15px;}}
  #statsbox details details {{margin-top:6px;border-top:1px solid #ddd;padding-top:4px;}}
  #statsbox table {{border-collapse:collapse;width:100%;margin:2px 0 8px;}}
  #statsbox th {{font-weight:600;border-bottom:1px solid #ccc;padding:1px 6px;}}
  #statsbox td {{padding:1px 6px;}}
  #statsbox tr:nth-child(even) td {{background:#f3f3f3;}}
  #statsbox p {{margin:4px 0;}}
</style>
<div id="statsbox"><details>
  <summary>✈ {len(flown_df)} flights · {total_km*0.621371:,.0f} mi</summary>
  <div style="margin-top:4px">
    {len(aps)} airports · {flown_df['Airline'].nunique()} airlines · {len(types)} aircraft types<br>
    {total_km:,.0f} km · {total_km/40075:.1f}× around the Earth
    {next_txt}
  </div>
  <details><summary>Aircraft</summary>{aircraft_html}</details>
  <details><summary>Airports</summary>{airports_html}</details>
</details></div>"""
m.get_root().html.add_child(Element(card))

m.save(output_path)
print(f"Map saved to {output_path}")

# Serve over localhost (OpenStreetMap tiles need a proper http:// origin; opening the file directly gets blocked)
print("READY TO BOOT")
import threading, http.server, functools

def start_server():
    handler = functools.partial(http.server.SimpleHTTPRequestHandler, directory=os.path.dirname(os.path.abspath(output_path)))
    with http.server.HTTPServer(('localhost', 8080), handler) as httpd:
        httpd.serve_forever()

threading.Thread(target=start_server, daemon=True).start()
webbrowser.open('http://localhost:8080/' + os.path.basename(output_path))
input("Press Enter to stop the server...") if sys.stdin.isatty() else None
