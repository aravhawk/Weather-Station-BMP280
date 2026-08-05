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
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Weather Station — BMP280</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,500;9..144,700&family=IBM+Plex+Mono:wght@400;500&family=Outfit:wght@400;500;600&display=swap" rel="stylesheet" />
  <style>
    :root {
      --sky-top: #c5d8e8;
      --sky-mid: #e8eef3;
      --sky-bottom: #f3f0ea;
      --ink: #1a2332;
      --ink-soft: #4a5568;
      --line: rgba(26, 35, 50, 0.12);
      --temp: #c45c26;
      --press: #2a6f8f;
      --hum: #3d7a6a;
      --live: #2d8a4e;
      --panel: rgba(255, 255, 255, 0.55);
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    body {
      min-height: 100vh;
      font-family: "Outfit", sans-serif;
      color: var(--ink);
      background:
        radial-gradient(ellipse 80% 50% at 20% 10%, rgba(255, 255, 255, 0.7), transparent 50%),
        radial-gradient(ellipse 60% 40% at 85% 20%, rgba(180, 210, 230, 0.5), transparent 45%),
        linear-gradient(165deg, var(--sky-top) 0%, var(--sky-mid) 45%, var(--sky-bottom) 100%);
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      padding: 2rem 1.25rem 3rem;
      position: relative;
      overflow-x: hidden;
    }

    body::before {
      content: "";
      position: fixed;
      inset: 0;
      background-image: url("data:image/svg+xml,%3Csvg viewBox='0 0 256 256' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.85' numOctaves='4' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)' opacity='0.04'/%3E%3C/svg%3E");
      pointer-events: none;
      z-index: 0;
    }

    .station {
      position: relative;
      z-index: 1;
      width: 100%;
      max-width: 42rem;
      animation: rise 0.8s cubic-bezier(0.22, 1, 0.36, 1) both;
    }

    @keyframes rise {
      from {
        opacity: 0;
        transform: translateY(1.25rem);
      }
      to {
        opacity: 1;
        transform: translateY(0);
      }
    }

    .brand {
      text-align: center;
      margin-bottom: 2.5rem;
      animation: rise 0.8s cubic-bezier(0.22, 1, 0.36, 1) 0.05s both;
    }

    .brand h1 {
      font-family: "Fraunces", Georgia, serif;
      font-weight: 700;
      font-size: clamp(2.4rem, 7vw, 3.5rem);
      letter-spacing: -0.03em;
      line-height: 1.05;
      color: var(--ink);
    }

    .brand p {
      margin-top: 0.6rem;
      font-size: 0.95rem;
      font-weight: 400;
      color: var(--ink-soft);
      letter-spacing: 0.02em;
    }

    .hero-reading {
      text-align: center;
      margin-bottom: 2.25rem;
      padding: 1.75rem 1rem 2rem;
      background: var(--panel);
      border: 1px solid var(--line);
      backdrop-filter: blur(10px);
      -webkit-backdrop-filter: blur(10px);
      animation: rise 0.8s cubic-bezier(0.22, 1, 0.36, 1) 0.12s both;
    }

    .hero-reading .label {
      font-size: 0.75rem;
      font-weight: 500;
      letter-spacing: 0.14em;
      text-transform: uppercase;
      color: var(--ink-soft);
      margin-bottom: 0.5rem;
    }

    .hero-reading .value {
      font-family: "IBM Plex Mono", monospace;
      font-weight: 500;
      font-size: clamp(4rem, 14vw, 6.5rem);
      line-height: 1;
      letter-spacing: -0.04em;
      color: var(--temp);
    }

    .hero-reading .unit {
      font-family: "Outfit", sans-serif;
      font-size: 0.35em;
      font-weight: 500;
      color: var(--ink-soft);
      margin-left: 0.15em;
      vertical-align: super;
    }

    .secondary {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 1px;
      background: var(--line);
      border: 1px solid var(--line);
      margin-bottom: 1.75rem;
      animation: rise 0.8s cubic-bezier(0.22, 1, 0.36, 1) 0.2s both;
    }

    .metric {
      background: var(--panel);
      backdrop-filter: blur(10px);
      -webkit-backdrop-filter: blur(10px);
      padding: 1.5rem 1.25rem;
      text-align: center;
      transition: background 0.25s ease;
    }

    .metric:hover {
      background: rgba(255, 255, 255, 0.72);
    }

    .metric .label {
      font-size: 0.7rem;
      font-weight: 500;
      letter-spacing: 0.12em;
      text-transform: uppercase;
      color: var(--ink-soft);
      margin-bottom: 0.45rem;
    }

    .metric .value {
      font-family: "IBM Plex Mono", monospace;
      font-weight: 500;
      font-size: clamp(1.75rem, 5vw, 2.35rem);
      letter-spacing: -0.03em;
      line-height: 1.1;
    }

    .metric .unit {
      font-family: "Outfit", sans-serif;
      font-size: 0.55em;
      font-weight: 500;
      color: var(--ink-soft);
      margin-left: 0.2em;
    }

    .metric.pressure .value {
      color: var(--press);
    }

    .metric.humidity .value {
      color: var(--hum);
    }

    .status {
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 0.65rem;
      font-size: 0.85rem;
      color: var(--ink-soft);
      animation: rise 0.8s cubic-bezier(0.22, 1, 0.36, 1) 0.28s both;
    }

    .pulse {
      position: relative;
      width: 0.55rem;
      height: 0.55rem;
      flex-shrink: 0;
    }

    .pulse span {
      position: absolute;
      inset: 0;
      border-radius: 50%;
      background: var(--live);
    }

    .pulse span:first-child {
      animation: ping 1.6s cubic-bezier(0, 0, 0.2, 1) infinite;
      opacity: 0.45;
    }

    @keyframes ping {
      75%,
      100% {
        transform: scale(2.4);
        opacity: 0;
      }
    }

    .status .time {
      font-family: "IBM Plex Mono", monospace;
      font-size: 0.9em;
      color: var(--ink);
      font-weight: 500;
    }

    .tick {
      animation: flash 0.35s ease;
    }

    @keyframes flash {
      from {
        opacity: 0.45;
      }
      to {
        opacity: 1;
      }
    }

    @media (max-width: 480px) {
      .secondary {
        grid-template-columns: 1fr;
      }
    }
  </style>
</head>
<body>
  <main class="station">
    <header class="brand">
      <h1>Weather Station</h1>
      <p>BMP280 · Real-time environmental monitoring</p>
    </header>

    <section class="hero-reading" aria-label="Temperature">
      <div class="label">Temperature</div>
      <div class="value" id="temp">--.-<span class="unit">°C</span></div>
    </section>

    <section class="secondary" aria-label="Pressure and humidity">
      <div class="metric pressure">
        <div class="label">Pressure</div>
        <div class="value" id="press">----.-<span class="unit">hPa</span></div>
      </div>
      <div class="metric humidity">
        <div class="label">Humidity</div>
        <div class="value" id="hum">--.-<span class="unit">%</span></div>
      </div>
    </section>

    <div class="status">
      <div class="pulse" aria-hidden="true">
        <span></span>
        <span></span>
      </div>
      <span>Live updates · Last reading: <span class="time" id="time">--:--:--</span></span>
    </div>
  </main>

  <script>
    function flash(el) {
      el.classList.remove("tick");
      void el.offsetWidth;
      el.classList.add("tick");
    }

    async function fetchWeatherData() {
      try {
        const response = await fetch("/api/data");
        const data = await response.json();

        const tempEl = document.getElementById("temp");
        const pressEl = document.getElementById("press");
        const humEl = document.getElementById("hum");

        tempEl.innerHTML = data.temperature.toFixed(1) + '<span class="unit">°C</span>';
        pressEl.innerHTML = data.pressure.toFixed(1) + '<span class="unit">hPa</span>';
        humEl.innerHTML = data.humidity.toFixed(1) + '<span class="unit">%</span>';
        document.getElementById("time").textContent = data.time;

        flash(tempEl);
        flash(pressEl);
        flash(humEl);
      } catch (error) {
        console.error("Error fetching weather data:", error);
      }
    }

    fetchWeatherData();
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
