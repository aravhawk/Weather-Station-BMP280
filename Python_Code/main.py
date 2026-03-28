#!/usr/bin/env python3

# Import all libraries we need!
from smbus import SMBus
from bmp280 import BMP280
import time
import datetime
from datetime import date
from openpyxl import load_workbook
import threading
import json
from http.server import BaseHTTPRequestHandler, HTTPServer

# Global variables to cache the latest sensor data for the web interface
latest_data = {
    "temperature": 0.0,
    "pressure": 0.0,
    "humidity": 0.0,
    "time": ""
}
data_lock = threading.Lock()

def sensor_loop():
    global latest_data

    # Initialize the BMP280
    bus = SMBus(1)
    bmp280 = BMP280(i2c_dev=bus)

    # Take first reading and discard it to avoid garbage first row
    try:
        bmp280.get_temperature()
        bmp280.get_pressure()
        bmp280.get_humidity()
    except Exception:
        pass

    time.sleep(1)

    # Load the workbook and select the sheet
    # Make sure to handle absolute paths if this runs as a service
    wb = load_workbook('/home/pi/Python_Code/weather.xlsx')
    sheet = wb['Sheet1']

    last_log_time = 0
    LOG_INTERVAL = 600 # 10 minutes (600 seconds)

    try:
        while True:
            # Poll the sensor every 2 seconds.
            # This is slow enough to avoid self-heating or overloading the BMP280 on I2C,
            # while remaining fast enough to provide near real-time updates to the web interface.
            try:
                temperature = round(bmp280.get_temperature(), 1)
                pressure = round(bmp280.get_pressure(), 1)

                # Handling humidity in case of variations in the bmp280 library
                humidity = 0.0
                if hasattr(bmp280, 'get_humidity'):
                    humidity = round(bmp280.get_humidity(), 1)

                today = date.today()
                now = datetime.datetime.now().time()

                # Safely update the shared global dictionary
                with data_lock:
                    latest_data["temperature"] = temperature
                    latest_data["pressure"] = pressure
                    latest_data["humidity"] = humidity
                    latest_data["time"] = now.strftime("%H:%M:%S")

                current_time = time.time()
                # Only log to the spreadsheet every LOG_INTERVAL seconds
                if current_time - last_log_time >= LOG_INTERVAL:
                    print('Adding this data to the spreadsheet:')
                    print(today)
                    print(now)
                    print('{}*C {}hPa'.format(temperature, pressure))

                    # Append data to the spreadsheet
                    row = (today, now, temperature, pressure, humidity)
                    sheet.append(row)

                    # Save the workbook
                    wb.save('/home/pi/Python_Code/weather.xlsx')
                    last_log_time = current_time

            except Exception as e:
                print(f"Error reading sensor: {e}")

            # Wait 2 seconds before polling again
            time.sleep(2)

    finally:
        # Make sure the workbook is saved!
        wb.save('/home/pi/Python_Code/weather.xlsx')
        print('Goodbye from sensor thread!')


HTML_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Live Weather Station</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap" rel="stylesheet">
    <style>
        body {
            background: linear-gradient(135deg, #4f46e5 0%, #06b6d4 100%);
            color: #ffffff;
            font-family: 'Inter', sans-serif;
            min-height: 100vh;
            margin: 0;
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .glass-panel {
            background: rgba(255, 255, 255, 0.15);
            backdrop-filter: blur(12px);
            -webkit-backdrop-filter: blur(12px);
            border: 1px solid rgba(255, 255, 255, 0.25);
            border-radius: 1.5rem;
            box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.25);
        }
        .stat-card {
            background: rgba(255, 255, 255, 0.1);
            border: 1px solid rgba(255, 255, 255, 0.1);
            transition: transform 0.2s ease, background 0.2s ease;
        }
        .stat-card:hover {
            transform: translateY(-5px);
            background: rgba(255, 255, 255, 0.15);
        }
        .fade-in {
            animation: fadeIn 0.5s ease-in;
        }
        @keyframes fadeIn {
            from { opacity: 0; transform: translateY(10px); }
            to { opacity: 1; transform: translateY(0); }
        }
    </style>
</head>
<body class="p-4 sm:p-8">
    <div class="glass-panel w-full max-w-4xl p-8 sm:p-10 fade-in">
        <div class="text-center mb-10">
            <h1 class="text-4xl sm:text-5xl font-bold tracking-tight mb-3">Weather Station</h1>
            <p class="text-lg text-blue-100 opacity-90">Real-time Environmental Monitoring</p>
        </div>

        <div class="grid grid-cols-1 md:grid-cols-3 gap-6 mb-8">
            <!-- Temperature Card -->
            <div class="stat-card rounded-2xl p-6 flex flex-col items-center justify-center">
                <div class="bg-orange-400 bg-opacity-20 p-4 rounded-full mb-4">
                    <svg class="w-10 h-10 text-orange-300" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 3v2m6-2v2M9 19v2m6-2v2M5 9H3m2 6H3m18-6h-2m2 6h-2M7 19h10a2 2 0 002-2V7a2 2 0 00-2-2H7a2 2 0 00-2 2v10a2 2 0 002 2zM9 9h6v6H9V9z"></path>
                    </svg>
                </div>
                <h2 class="text-xl font-semibold text-blue-100 mb-1">Temperature</h2>
                <div class="text-4xl sm:text-5xl font-bold">
                    <span id="temp">--.-</span><span class="text-2xl sm:text-3xl ml-1 text-blue-200">°C</span>
                </div>
            </div>

            <!-- Pressure Card -->
            <div class="stat-card rounded-2xl p-6 flex flex-col items-center justify-center">
                <div class="bg-blue-400 bg-opacity-20 p-4 rounded-full mb-4">
                    <svg class="w-10 h-10 text-blue-300" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 15a4 4 0 004 4h9a5 5 0 10-.1-9.999 5.002 5.002 0 10-9.78 2.096A4.001 4.001 0 003 15z"></path>
                    </svg>
                </div>
                <h2 class="text-xl font-semibold text-blue-100 mb-1">Pressure</h2>
                <div class="text-4xl sm:text-5xl font-bold">
                    <span id="press">----.-</span><span class="text-xl sm:text-2xl ml-1 text-blue-200">hPa</span>
                </div>
            </div>

            <!-- Humidity Card -->
            <div class="stat-card rounded-2xl p-6 flex flex-col items-center justify-center">
                <div class="bg-teal-400 bg-opacity-20 p-4 rounded-full mb-4">
                    <svg class="w-10 h-10 text-teal-300" fill="none" stroke="currentColor" viewBox="0 0 24 24" xmlns="http://www.w3.org/2000/svg">
                        <path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M12 3v1m0 16v1m9-9h-1M4 12H3m15.364 6.364l-.707-.707M6.343 6.343l-.707-.707m12.728 0l-.707.707M6.343 17.657l-.707.707M16 12a4 4 0 11-8 0 4 4 0 018 0z"></path>
                    </svg>
                </div>
                <h2 class="text-xl font-semibold text-blue-100 mb-1">Humidity</h2>
                <div class="text-4xl sm:text-5xl font-bold">
                    <span id="hum">--.-</span><span class="text-2xl sm:text-3xl ml-1 text-blue-200">%</span>
                </div>
            </div>
        </div>

        <div class="flex items-center justify-center space-x-2 text-sm text-blue-200 bg-black bg-opacity-10 rounded-full py-2 px-4 w-max mx-auto">
            <span class="relative flex h-3 w-3">
              <span class="animate-ping absolute inline-flex h-full w-full rounded-full bg-green-400 opacity-75"></span>
              <span class="relative inline-flex rounded-full h-3 w-3 bg-green-500"></span>
            </span>
            <span>Live updates • Last reading: <span id="time" class="font-mono ml-1 text-white">--:--:--</span></span>
        </div>
    </div>

    <script>
        async function fetchWeatherData() {
            try {
                const response = await fetch('/api/data');
                const data = await response.json();

                // Update DOM elements
                document.getElementById('temp').textContent = data.temperature.toFixed(1);
                document.getElementById('press').textContent = data.pressure.toFixed(1);
                document.getElementById('hum').textContent = data.humidity.toFixed(1);
                document.getElementById('time').textContent = data.time;
            } catch (error) {
                console.error('Error fetching weather data:', error);
            }
        }

        // Fetch immediately on load
        fetchWeatherData();

        // Setup polling interval (every 2 seconds to match sensor loop)
        setInterval(fetchWeatherData, 2000);
    </script>
</body>
</html>
"""

class WeatherRequestHandler(BaseHTTPRequestHandler):
    # Suppress default logging to avoid cluttering the terminal
    def log_message(self, format, *args):
        pass

    def do_GET(self):
        if self.path == '/':
            self.send_response(200)
            self.send_header('Content-type', 'text/html')
            self.end_headers()
            self.wfile.write(HTML_PAGE.encode('utf-8'))
        elif self.path == '/api/data':
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            # Add CORS headers if needed for external access
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()

            with data_lock:
                data_str = json.dumps(latest_data)

            self.wfile.write(data_str.encode('utf-8'))
        else:
            self.send_response(404)
            self.end_headers()

def run_server(port=8080):
    server_address = ('', port)
    httpd = HTTPServer(server_address, WeatherRequestHandler)
    print(f"Web server running. Access the dashboard at http://<raspberry-pi-ip>:{port}/")
    httpd.serve_forever()

if __name__ == '__main__':
    # Start the sensor reading and Excel logging loop in a background thread
    sensor_thread = threading.Thread(target=sensor_loop, daemon=True)
    sensor_thread.start()

    # Run the web server in the main thread (blocking)
    try:
        run_server(port=8080)
    except KeyboardInterrupt:
        print("\nShutting down web server...")
