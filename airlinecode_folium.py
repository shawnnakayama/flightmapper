# -*- coding: utf-8 -*-
"""
Created on Tue Oct  8 01:46:14 2024

@author: shawn-asus
"""

print("Starting Analysis...")

import pandas as pd
import folium
from folium import plugins
import os
import json
from collections import defaultdict
import numpy as np
from branca.element import Element
import math
import webbrowser

# File paths
airline_log_path = r"C:\Users\shawn-asus\Documents\Airline Log\airline_log.xlsx"
airport_data_path = r"C:\Users\shawn-asus\Documents\Airline Log\airports.csv"
airlines_json_path = r"C:\Users\shawn-asus\Documents\Airline Log\airlines.json"
images_folder = r"C:\Users\shawn-asus\Documents\Airline Log\images"

flight_df = pd.read_excel(
    airline_log_path,
    engine='openpyxl',
    na_values=[''],
    keep_default_na=False,
)


# Read the airport data
airport_df = pd.read_csv(airport_data_path)

# Read the airlines JSON data
with open(airlines_json_path, 'r') as f:
    airlines_data = json.load(f)

# Create a dictionary for quick lookup of airline information
airline_info = {}
for airline in airlines_data['data']:
    if airline['iata_code']:
        airline_info[airline['iata_code']] = {
            'icao_code': airline['icao_code'],
            'name': airline['name']
        }

# Function to get the logo HTML for an airline
def get_airline_logo_html(iata_code):
    if iata_code in airline_info:
        icao_code = airline_info[iata_code]['icao_code']
        logo_path = f"images/{icao_code}.png"
        if os.path.exists(os.path.join(images_folder, f"{icao_code}.png")):
            return f'<img src="{logo_path}" height="20" style="vertical-align: middle;"> '
    return ''

# Create a dictionary for quick lookup of airport information
airport_info = {}
for _, airport in airport_df.iterrows():
    airport_info[airport['AIRCODE']] = {
        'city': airport['CITY'],
        'lat': airport['LAT'],
        'lon': airport['LON'],
        'flights': 0  # Initialize flight count
    }

# Create a dictionary to store route information
route_info = defaultdict(lambda: defaultdict(list))

# Define color mapping for airlines
airline_colors = {
    'DELTA': '#9b1631',
    'UNITED': '#005daa',
    'AMERICAN': '#DE1B23',
    'ALASKA': 'darkblue',
    'SOUTHWEST': 'orange',
    'JETBLUE': 'deepskyblue',
    'SPIRIT': '#fcea44',
    'FRONTIER': 'green',
    'HAWAIIAN': 'rebeccapurple',
    'ALLEGIANT': 'gold',
    'AIR CHINA': 'red',
    'ANA': 'navy',
    'CHINA SOUTHERN': 'deepskyblue',
    'AER LINGUS': 'forestgreen',
    'LUFTHANSA': 'gold',
    'CONDOR': 'goldenrod',
    'SPRING AIRLINES JAPAN': '#048C54',
    'THOMAS COOK': 'goldenrod',
    'HAINAN': 'firebrick',
    'US AIRWAYS': 'slategrey',
    'VUELING': 'slategrey',
    'IBERIA': '#da162a',
    'RYANAIR': '#2b4779',
    'BRITISH AIRWAYS': '#EB2226',
    'AEGEAN': '#94AACB',
    'SKY EXPRESS': '#fc6335',
    # Add more airlines and their colors as needed
}

# Process each flight in the dataframe
for _, flight in flight_df.iterrows():
    from_code = flight['From']
    to_code = flight['To']
    
    if from_code in airport_info and to_code in airport_info:
        from_city = airport_info[from_code]['city']
        to_city = airport_info[to_code]['city']
        
        # Increment flight count for each airport
        airport_info[from_code]['flights'] += 1
        airport_info[to_code]['flights'] += 1
        
        route_key = tuple(sorted([(from_city, from_code), (to_city, to_code)]))
        direction = f"{from_city} ({from_code})-{to_city} ({to_code})"
        
        # Store flight information
        aircraft_type = flight.get('Type', '')
        registration = flight.get('Registration')
        
        type_reg_str = ""
        if pd.notna(aircraft_type):
            type_reg_str += f" - {aircraft_type}"
        if pd.notna(registration):
            type_reg_str += f" ({registration})"
        
        # Check if the flight was cancelled
        is_cancelled = flight.get('Cancel', '') == 'Y'
        
        # Get the airline logo HTML
        logo_html = get_airline_logo_html(flight.get('IATA'))
        
        flight_info = {
            'airline': flight['Airline'],
            'flight_number': flight['Flight'],
            'date': pd.to_datetime(flight['Date']).strftime('%d %b %Y'),
            'type_reg': type_reg_str,
            'is_cancelled': is_cancelled,
            'logo_html': logo_html
        }
        
        route_info[route_key][direction].append(flight_info)

# Function to normalize longitude to -180 to 180 range
def normalize_longitude(lon):
    return (lon + 180) % 360 - 180

# Function to determine if a route crosses the 100°E line
def crosses_splitting_line(lon1, lon2):
    return abs(normalize_longitude(lon1) - normalize_longitude(lon2)) > 180

# Function to adjust longitude based on 100°E splitting line
def adjust_longitude(lon):
    if lon > 100:
        return lon - 360
    return lon

# Function to calculate great circle route
def great_circle_route(start_lat, start_lon, end_lat, end_lon, num_points=100):
    # Convert to radians
    start_lat, start_lon, end_lat, end_lon = map(math.radians, [start_lat, start_lon, end_lat, end_lon])
    
    d = 2 * math.asin(math.sqrt(
        math.sin((end_lat - start_lat) / 2)**2 +
        math.cos(start_lat) * math.cos(end_lat) *
        math.sin((end_lon - start_lon) / 2)**2
    ))
    
    route = []
    for f in np.linspace(0, 1, num_points):
        A = math.sin((1 - f) * d) / math.sin(d)
        B = math.sin(f * d) / math.sin(d)
        x = A * math.cos(start_lat) * math.cos(start_lon) + B * math.cos(end_lat) * math.cos(end_lon)
        y = A * math.cos(start_lat) * math.sin(start_lon) + B * math.cos(end_lat) * math.sin(end_lon)
        z = A * math.sin(start_lat) + B * math.sin(end_lat)
        lat = math.atan2(z, math.sqrt(x**2 + y**2))
        lon = math.atan2(y, x)
        route.append((math.degrees(lat), adjust_longitude(math.degrees(lon))))
    
    return route

# Add this new function to calculate great circle distance
def great_circle_distance(lat1, lon1, lat2, lon2):
    R = 6371  # Earth's radius in kilometers

    lat1, lon1, lat2, lon2 = map(math.radians, [lat1, lon1, lat2, lon2])
    
    dlat = lat2 - lat1
    dlon = lon2 - lon1
    
    a = math.sin(dlat/2)**2 + math.cos(lat1) * math.cos(lat2) * math.sin(dlon/2)**2
    c = 2 * math.atan2(math.sqrt(a), math.sqrt(1-a))
    
    distance = R * c
    return distance

total_mileage = 0

# Function to create ICAO label
def create_icao_label(map_obj, location, icao):
    folium.Marker(
        location,
        icon=folium.DivIcon(
            html=f'''
                <div style="
                    font-size: 10pt;
                    color: yellow;
                    text-shadow: -1px -1px 0 #000, 1px -1px 0 #000, -1px 1px 0 #000, 1px 1px 0 #000;
                    white-space: nowrap;
                    display: inline-block;
                    transform: translate(10px, -50%);
                ">{icao}</div>
            ''',
            icon_anchor=(0, 0),
            
        )
    ).add_to(map_obj)





# Create the map with both OpenStreetMap and CartoDB dark_matter layers
m = folium.Map(location=[20, -80], zoom_start=2, tiles='CartoDB dark_matter')

# After creating the map object `m`, add this before saving:
from branca.element import Element

referrer_meta = Element('<meta name="referrer" content="no-referrer-when-downgrade">')
m.get_root().header.add_child(referrer_meta)

folium.TileLayer('OpenStreetMap').add_to(m)

# Add the LayerControl to switch between layers
folium.LayerControl().add_to(m)

# Lists to store airport markers and labels
airport_markers = []
airport_labels = []

# Add the flight routes
for route, directions in route_info.items():
    (city1, code1), (city2, code2) = route
    lat1, lon1 = airport_info[code1]['lat'], adjust_longitude(airport_info[code1]['lon'])
    lat2, lon2 = airport_info[code2]['lat'], adjust_longitude(airport_info[code2]['lon'])
    
    # Calculate the great circle route
    route_coords = great_circle_route(lat1, lon1, lat2, lon2)
    
    route_distance = great_circle_distance(lat1, lon1, lat2, lon2)

    # Add to total mileage (multiply by number of flights on this route)
    total_flights = sum(len(flights) for flights in directions.values())
    total_mileage += route_distance * total_flights
    
    # Create hover text
    hover_text = ""
    total_flights = 0
    for direction, flights in directions.items():
        hover_text += f"{direction}:<br>"
        for flight in flights:
            flight_text = f"{flight['logo_html']}{flight['airline']} {flight['flight_number']} - {flight['date']}{flight['type_reg']}"
            if flight['is_cancelled']:
                flight_text = f"<strike>{flight_text}</strike> (Cancelled)"
            hover_text += f"{flight_text}<br>"
        hover_text += f"Total Flights: {len(flights)}<br><br>"
        total_flights += len(flights)
    
    hover_text += f"Total Flights on Route: {total_flights}"
    
    # Determine route color
    all_airlines = [flight['airline'].upper() for flights in directions.values() for flight in flights]
    if len(set(all_airlines)) > 1:
        route_color = 'black'  # Shared route
    else:
        route_color = airline_colors.get(all_airlines[0], 'gray')  # Default to gray if airline not in color mapping
    
    # Add the route line
    folium.PolyLine(
        locations=route_coords,
        color=route_color,
        weight=2,
        opacity=0.7,
        popup=folium.Popup(hover_text, max_width=300)
    ).add_to(m)


# Add airport markers and ICAO labels
for code, info in airport_info.items():
    if info['flights'] > 0:
        lat, lon = info['lat'], adjust_longitude(info['lon'])
        
        # Create airport marker
        marker = folium.CircleMarker(
            location=(lat, lon),
            radius=5,
            popup=f"{info['city']} ({code}) [{info['flights']}]",
            color='black',
            fill=True,
            fillColor='white',
            fillOpacity=1,
            weight=1
        )
        airport_markers.append(marker)
        
        # Create ICAO label
        create_icao_label(m, (lat, lon), code)

# Add airport markers last to ensure they're on top
for marker in airport_markers:
    marker.add_to(m)

# Add the images to the map
image_overlay = """
    {% macro script(this, kwargs) %}
    <script>
        var imageOverlay = L.imageOverlay("", [[0, 0], [0, 0]], {
            opacity: 0,
            interactive: false,
            className: 'image-overlay'
        }).addTo({{this._parent.get_name()}});
        
        {{this._parent.get_name()}}.on('popupopen', function(e) {
            var container = e.popup._container;
            var images = container.getElementsByTagName('img');
            for (var i = 0; i < images.length; i++) {
                var img = images[i];
                var src = img.getAttribute('src');
                imageOverlay.setUrl(src);
                imageOverlay.setBounds([[0, 0], [0, 0]]);
                imageOverlay.setOpacity(1);
            }
        });
        
        {{this._parent.get_name()}}.on('popupclose', function(e) {
            imageOverlay.setOpacity(0);
        });
    </script>
    {% endmacro %}
"""

m.get_root().add_child(Element(image_overlay))

# Save the map
output_path = os.path.join(os.path.dirname(airline_log_path), 'flight_route_map_folium.html')
m.save(output_path)

def generate_flight_statistics(flight_df, airport_info):
    total_flights = len(flight_df)
    unique_airports = len(set(flight_df['From'].tolist() + flight_df['To'].tolist()))
    
    # Preprocess data
    flight_df['Month'] = pd.to_datetime(flight_df['Date']).dt.strftime('%B')
    flight_df['Aircraft'] = flight_df['Type'].str.replace('?', '').str.strip()

    # Count flights per airport
    airport_flight_count = defaultdict(int)
    for _, flight in flight_df.iterrows():
        airport_flight_count[flight['From']] += 1
        airport_flight_count[flight['To']] += 1
    
    # Sort airports by flight count
    top_airports = sorted(airport_flight_count.items(), key=lambda x: x[1], reverse=True)[:10]
    
    # Count flights per airline
    airline_flight_count = flight_df['Airline'].value_counts()

    # Count flights by month (across all years)
    month_order = ['January', 'February', 'March', 'April', 'May', 'June', 
                   'July', 'August', 'September', 'October', 'November', 'December']
    month_flight_count = flight_df['Month'].value_counts().reindex(month_order).fillna(0).astype(int)

    # Count flights by aircraft type
    aircraft_flight_count = flight_df['Aircraft'].value_counts()
    
    # Generate statistics string
    stats = f"""
    Flight Statistics:
    ------------------
    Total Flights: {total_flights}
    Unique Airports: {unique_airports}
    
    Top 10 Airports by Flight Count:
    """
    
    for airport, count in top_airports:
        city = airport_info[airport]['city']
        stats += f"    {airport} ({city}): {count} flights\n"
    
    stats += "\nTop 10 Airlines by Flight Count:\n"
    for airline, count in airline_flight_count.head(10).items():
        stats += f"    {airline}: {count} flights\n"

    stats += "\nFlights by Month (across all years):\n"
    for month, count in month_flight_count.items():
        stats += f"    {month}: {count} flights\n"

    stats += "\nTop 10 Aircraft Types by Flight Count:\n"
    for aircraft, count in aircraft_flight_count.head(10).items():
        stats += f"    {aircraft}: {count} flights\n"
        
    stats += f"\nTotal Mileage of All Flights: {total_mileage:.2f} km ({total_mileage * 0.621371:.2f} miles)\n"
    
    return stats

statistics = generate_flight_statistics(flight_df, airport_info)
print(statistics)

print("READY TO BOOT")

import subprocess
import threading
import http.server

os.chdir(os.path.dirname(output_path))

def start_server():
    handler = http.server.SimpleHTTPRequestHandler
    with http.server.HTTPServer(('localhost', 8080), handler) as httpd:
        httpd.serve_forever()

thread = threading.Thread(target=start_server, daemon=True)
thread.start()

webbrowser.open('http://localhost:8080/flight_route_map_folium.html')
input("Press Enter to stop the server...")
