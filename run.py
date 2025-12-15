#!/usr/bin/env python3
import subprocess
import time
import webbrowser
import sys
import os

def main():
    print("Starting Document Converter...")

    # Get the directory of the script
    script_dir = os.path.dirname(os.path.abspath(__file__))

    # Path to python executable
    python_exe = os.path.join(script_dir, '.venv', 'Scripts', 'python.exe')

    # Start the Django server
    server_cmd = [python_exe, 'manage.py', 'runserver']
    print("Starting server...")
    server_process = subprocess.Popen(server_cmd, cwd=script_dir)

    # Wait for server to start
    print("Waiting for server to start...")
    time.sleep(3)

    # Open browser
    print("Opening browser...")
    webbrowser.open('http://127.0.0.1:8000')

    print("Server is running. Press Ctrl+C to stop.")

    try:
        # Keep the script running
        server_process.wait()
    except KeyboardInterrupt:
        print("Stopping server...")
        server_process.terminate()
        server_process.wait()
        print("Server stopped.")

if __name__ == "__main__":
    main()