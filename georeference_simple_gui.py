#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Simple GUI Tool for Georeferencing Images using only built-in libraries
Uses http.server for web interface (no Flask required)
"""

import http.server
import socketserver
import urllib.parse
import json
import threading
import os
import sys
import queue
import webbrowser
from pathlib import Path

# Add parent directory to path to import georeference functions
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from georeference_images_by_excel import (
    csv_to_xlsx, read_excel_DD_return_df_UTM, 
    find_image_width_and_length_in_meters, georeference_raster,
    FlirCamera, create_new_directory
)
import pandas as pd
import shutil

# Global state
processing_state = {
    'is_processing': False,
    'is_paused': False,
    'should_stop': False,
    'progress': 0,
    'total': 0,
    'current_image': '',
    'status': 'Ready',
    'logs': [],
    'error': None
}

progress_queue = queue.Queue()

HTML_PAGE = """<!DOCTYPE html>
<html>
<head>
    <title>FLIR Image Georeferencing Tool</title>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <style>
        * { box-sizing: border-box; }
        body {
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Arial, sans-serif;
            max-width: 1000px;
            margin: 0 auto;
            padding: 20px;
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            min-height: 100vh;
        }
        .container {
            background: white;
            padding: 40px;
            border-radius: 12px;
            box-shadow: 0 10px 40px rgba(0,0,0,0.2);
        }
        h1 {
            color: #333;
            border-bottom: 4px solid #667eea;
            padding-bottom: 15px;
            margin-bottom: 30px;
        }
        .form-group {
            margin-bottom: 25px;
        }
        label {
            display: block;
            margin-bottom: 8px;
            font-weight: 600;
            color: #555;
            font-size: 14px;
        }
        input[type="text"], input[type="number"] {
            width: 100%;
            padding: 12px;
            border: 2px solid #e0e0e0;
            border-radius: 6px;
            font-size: 14px;
            transition: border-color 0.3s;
        }
        input[type="text"]:focus, input[type="number"]:focus {
            outline: none;
            border-color: #667eea;
        }
        input[type="text"] {
            transition: all 0.3s;
        }
        .drag-over {
            background-color: #e3f2fd !important;
            border-color: #2196F3 !important;
            border-width: 3px !important;
            transform: scale(1.02);
        }
        .file-drop-zone {
            position: relative;
        }
        .drop-hint {
            position: absolute;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            pointer-events: none;
            color: #999;
            font-size: 12px;
            opacity: 0;
            transition: opacity 0.3s;
        }
        input[type="text"]:empty + .drop-hint {
            opacity: 1;
        }
        .file-input-group {
            display: flex;
            gap: 10px;
        }
        .file-input-group input {
            flex: 1;
        }
        button {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            color: white;
            padding: 12px 24px;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 15px;
            font-weight: 600;
            margin-right: 10px;
            margin-top: 10px;
            transition: transform 0.2s, box-shadow 0.2s;
        }
        button:hover:not(:disabled) {
            transform: translateY(-2px);
            box-shadow: 0 5px 15px rgba(102, 126, 234, 0.4);
        }
        button:disabled {
            background: #ccc;
            cursor: not-allowed;
            transform: none;
        }
        .btn-stop {
            background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);
        }
        .btn-continue {
            background: linear-gradient(135deg, #4facfe 0%, #00f2fe 100%);
        }
        .progress-container {
            margin: 30px 0;
            padding: 20px;
            background: #f8f9fa;
            border-radius: 8px;
        }
        .progress-bar {
            width: 100%;
            height: 35px;
            background-color: #e0e0e0;
            border-radius: 18px;
            overflow: hidden;
            margin-top: 15px;
            box-shadow: inset 0 2px 4px rgba(0,0,0,0.1);
        }
        .progress-fill {
            height: 100%;
            background: linear-gradient(90deg, #667eea 0%, #764ba2 100%);
            width: 0%;
            transition: width 0.5s ease;
            display: flex;
            align-items: center;
            justify-content: center;
            color: white;
            font-weight: bold;
            font-size: 14px;
        }
        .status {
            margin: 15px 0;
            padding: 15px;
            background: linear-gradient(135deg, #e3f2fd 0%, #bbdefb 100%);
            border-left: 5px solid #2196F3;
            border-radius: 6px;
            font-weight: 500;
        }
        .logs {
            background: #1e1e1e;
            color: #d4d4d4;
            border: 2px solid #333;
            border-radius: 8px;
            padding: 20px;
            height: 350px;
            overflow-y: auto;
            font-family: 'Courier New', monospace;
            font-size: 13px;
            margin-top: 25px;
        }
        .log-entry {
            margin: 4px 0;
            padding: 4px 0;
            line-height: 1.6;
        }
        .log-error {
            color: #f48771;
            font-weight: bold;
        }
        .log-success {
            color: #4ec9b0;
        }
        .options {
            background: #f8f9fa;
            padding: 20px;
            border-radius: 8px;
            margin: 25px 0;
            border: 2px solid #e0e0e0;
        }
        .options h3 {
            margin-top: 0;
            color: #667eea;
        }
        .checkbox-group {
            margin-top: 15px;
        }
        input[type="checkbox"] {
            width: auto;
            margin-right: 8px;
            transform: scale(1.2);
        }
        .alert {
            padding: 15px 20px;
            margin: 20px 0;
            border-radius: 8px;
            font-weight: 500;
        }
        .alert-error {
            background: #ffebee;
            border-left: 5px solid #f44336;
            color: #c62828;
        }
        .alert-success {
            background: #e8f5e9;
            border-left: 5px solid #4CAF50;
            color: #2e7d32;
        }
        .timestamp {
            color: #888;
            font-size: 11px;
        }
    </style>
</head>
<body>
    <div class="container">
        <h1>🛰️ FLIR Image Georeferencing Tool</h1>
        
        <div id="alert-container"></div>
        
        <form id="georef-form">
            <div class="form-group">
                <label for="images_folder">📁 Images Folder:</label>
                <div class="file-input-group file-drop-zone">
                    <input type="text" id="images_folder" name="images_folder" 
                           placeholder="Drag folder here or enter path manually" required 
                           ondrop="handleDrop(event, 'images_folder', true)" 
                           ondragover="handleDragOver(event)" 
                           ondragleave="handleDragLeave(event)"
                           style="position: relative;">
                    <span class="drop-hint">Drop folder here</span>
                    <button type="button" onclick="promptPath('images_folder', 'Enter images folder path:')">Browse</button>
                </div>
                <small style="color: #666; font-size: 12px; margin-top: 5px; display: block;">
                    💡 Tip: Drag a folder from your file manager, or type the full path (e.g., /home/user/images)
                </small>
            </div>
            
            <div class="form-group">
                <label for="csv_file">📄 CSV/XLSX File:</label>
                <div class="file-input-group file-drop-zone">
                    <input type="text" id="csv_file" name="csv_file" 
                           placeholder="Drag file here or enter path manually" required
                           ondrop="handleDrop(event, 'csv_file', false)" 
                           ondragover="handleDragOver(event)" 
                           ondragleave="handleDragLeave(event)">
                    <span class="drop-hint">Drop file here</span>
                    <button type="button" onclick="promptPath('csv_file', 'Enter CSV/XLSX file path:')">Browse</button>
                </div>
                <small style="color: #666; font-size: 12px; margin-top: 5px; display: block;">
                    💡 Tip: Drag a file from your file manager, or type the full path (e.g., /home/user/data.csv)
                </small>
            </div>
            
            <div class="form-group">
                <label for="output_dir">💾 Output Directory:</label>
                <div class="file-input-group file-drop-zone">
                    <input type="text" id="output_dir" name="output_dir" 
                           placeholder="Drag folder here or enter path manually" required
                           ondrop="handleDrop(event, 'output_dir', true)" 
                           ondragover="handleDragOver(event)" 
                           ondragleave="handleDragLeave(event)">
                    <span class="drop-hint">Drop folder here</span>
                    <button type="button" onclick="promptPath('output_dir', 'Enter output directory path:')">Browse</button>
                </div>
                <small style="color: #666; font-size: 12px; margin-top: 5px; display: block;">
                    💡 Tip: Drag a folder from your file manager, or type the full path (e.g., /home/user/output)
                </small>
            </div>
            
            <div class="options">
                <h3>⚙️ Options</h3>
                <div class="form-group">
                    <label for="filter_n">Process every N images:</label>
                    <input type="number" id="filter_n" name="filter_n" value="1" min="1" max="100">
                </div>
                <div class="checkbox-group">
                    <input type="checkbox" id="delete_unneeded" name="delete_unneeded">
                    <label for="delete_unneeded">Delete ungeoreferenced images folder after processing</label>
                </div>
            </div>
            
            <div class="progress-container">
                <div class="status" id="status">Ready</div>
                <div class="progress-bar">
                    <div class="progress-fill" id="progress-fill">0%</div>
                </div>
            </div>
            
            <button type="button" id="start-btn" onclick="startProcessing()">▶️ Start</button>
            <button type="button" id="continue-btn" onclick="continueProcessing()" class="btn-continue" disabled>⏸️ Continue</button>
            <button type="button" id="stop-btn" onclick="stopProcessing()" class="btn-stop" disabled>⏹️ Stop</button>
            
            <div class="logs" id="logs">
                <div class="log-entry"><span class="timestamp">[Ready]</span> Waiting to start processing...</div>
            </div>
        </form>
    </div>
    
    <script>
        function handleDragOver(e) {
            e.preventDefault();
            e.stopPropagation();
            e.currentTarget.classList.add('drag-over');
        }
        
        function handleDragLeave(e) {
            e.preventDefault();
            e.stopPropagation();
            e.currentTarget.classList.remove('drag-over');
        }
        
        function handleDrop(e, fieldId, isFolder) {
            e.preventDefault();
            e.stopPropagation();
            e.currentTarget.classList.remove('drag-over');
            
            const items = e.dataTransfer.items;
            const files = e.dataTransfer.files;
            
            if (files && files.length > 0) {
                const file = files[0];
                
                // Try to get path property (works in Electron/Node.js environments)
                if (file.path) {
                    document.getElementById(fieldId).value = file.path;
                    addLog(`Dropped: ${file.path}`, 'success');
                    return;
                }
                
                // For web browsers, we need to use File API
                // Since browsers don't expose full paths for security, we'll show the file name
                // and the user can manually enter the path or we'll try to construct it
                const fileName = file.name;
                
                // Try to get the directory path from the file's webkitRelativePath if available
                if (file.webkitRelativePath) {
                    const parts = file.webkitRelativePath.split('/');
                    if (parts.length > 1) {
                        // Remove filename, keep directory
                        parts.pop();
                        const dirPath = parts.join('/');
                        if (isFolder) {
                            document.getElementById(fieldId).value = dirPath;
                            addLog(`Dropped folder: ${dirPath}`, 'success');
                            return;
                        }
                    }
                }
                
                // Fallback: prompt user for full path
                const currentValue = document.getElementById(fieldId).value;
                const suggestedPath = currentValue || (isFolder ? fileName : fileName);
                const fullPath = prompt(
                    `Enter full path for ${isFolder ? 'folder' : 'file'}: ${fileName}\n\n` +
                    `(Browsers don't expose full file paths for security reasons)`,
                    suggestedPath
                );
                if (fullPath) {
                    document.getElementById(fieldId).value = fullPath;
                    addLog(`Path set: ${fullPath}`, 'success');
                }
            }
        }
        
        function promptPath(fieldId, promptText) {
            const path = prompt(promptText);
            if (path) {
                document.getElementById(fieldId).value = path;
            }
        }
        
        function showAlert(message, type) {
            const container = document.getElementById('alert-container');
            container.innerHTML = `<div class="alert alert-${type}">${message}</div>`;
            setTimeout(() => container.innerHTML = '', 5000);
        }
        
        function addLog(message, type = 'info') {
            const logs = document.getElementById('logs');
            const entry = document.createElement('div');
            entry.className = 'log-entry log-' + type;
            const time = new Date().toLocaleTimeString();
            entry.innerHTML = `<span class="timestamp">[${time}]</span> ${message}`;
            logs.appendChild(entry);
            logs.scrollTop = logs.scrollHeight;
        }
        
        function updateProgress(current, total, message) {
            const progressFill = document.getElementById('progress-fill');
            const status = document.getElementById('status');
            
            if (total > 0) {
                const percent = Math.round((current / total) * 100);
                progressFill.style.width = percent + '%';
                progressFill.textContent = percent + '%';
                status.textContent = message || `Processing: ${current}/${total} (${percent}%)`;
            } else {
                status.textContent = message || 'Processing...';
            }
        }
        
        function startProcessing() {
            const form = document.getElementById('georef-form');
            const formData = new FormData(form);
            const data = Object.fromEntries(formData);
            
            if (!data.images_folder || !data.csv_file || !data.output_dir) {
                showAlert('Please fill in all required fields', 'error');
                return;
            }
            
            fetch('/api/start', {
                method: 'POST',
                headers: {'Content-Type': 'application/json'},
                body: JSON.stringify(data)
            })
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    document.getElementById('start-btn').disabled = true;
                    document.getElementById('continue-btn').disabled = true;
                    document.getElementById('stop-btn').disabled = false;
                    addLog('Processing started...', 'success');
                    startPolling();
                } else {
                    showAlert(data.error || 'Failed to start processing', 'error');
                }
            })
            .catch(error => {
                showAlert('Error: ' + error.message, 'error');
                addLog('Error: ' + error.message, 'error');
            });
        }
        
        function continueProcessing() {
            fetch('/api/continue', {method: 'POST'})
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    document.getElementById('continue-btn').disabled = true;
                    addLog('Processing resumed...', 'success');
                }
            });
        }
        
        function stopProcessing() {
            fetch('/api/stop', {method: 'POST'})
            .then(response => response.json())
            .then(data => {
                if (data.success) {
                    addLog('Stopping processing...', 'error');
                }
            });
        }
        
        function startPolling() {
            const poll = setInterval(() => {
                fetch('/api/status')
                .then(response => response.json())
                .then(data => {
                    updateProgress(data.progress, data.total, data.status);
                    
                    if (data.logs && data.logs.length > 0) {
                        data.logs.forEach(log => {
                            const isError = log.toLowerCase().includes('error');
                            addLog(log, isError ? 'error' : 'info');
                        });
                    }
                    
                    if (!data.is_processing && data.progress > 0) {
                        clearInterval(poll);
                        document.getElementById('start-btn').disabled = false;
                        document.getElementById('continue-btn').disabled = true;
                        document.getElementById('stop-btn').disabled = true;
                        
                        if (data.error) {
                            showAlert('Error: ' + data.error, 'error');
                            addLog('ERROR: ' + data.error, 'error');
                        } else {
                            showAlert('Processing complete!', 'success');
                            addLog('Processing complete!', 'success');
                        }
                    }
                    
                    document.getElementById('continue-btn').disabled = !data.is_paused;
                })
                .catch(error => console.error('Polling error:', error));
            }, 500);
        }
    </script>
</body>
</html>"""

class GeoreferenceHandler(http.server.SimpleHTTPRequestHandler):
    def do_GET(self):
        if self.path == '/' or self.path == '/index.html':
            self.send_response(200)
            self.send_header('Content-type', 'text/html')
            self.end_headers()
            self.wfile.write(HTML_PAGE.encode())
        elif self.path == '/api/status':
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            
            # Process queued logs
            logs_to_add = []
            try:
                while True:
                    msg = progress_queue.get_nowait()
                    if msg['type'] == 'log':
                        processing_state['logs'].append(msg['message'])
                        logs_to_add.append(msg['message'])
                    elif msg['type'] == 'progress':
                        processing_state['progress'] = msg['current']
                        processing_state['total'] = msg['total']
                        processing_state['status'] = msg.get('message', '')
            except queue.Empty:
                pass
            
            response = {
                'is_processing': processing_state['is_processing'],
                'is_paused': processing_state['is_paused'],
                'progress': processing_state['progress'],
                'total': processing_state['total'],
                'status': processing_state['status'],
                'logs': logs_to_add[-20:],
                'error': processing_state['error']
            }
            self.wfile.write(json.dumps(response).encode())
        else:
            self.send_error(404)
    
    def do_POST(self):
        if self.path == '/api/start':
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode())
            
            if processing_state['is_processing']:
                response = {'success': False, 'error': 'Processing already in progress'}
            else:
                # Validate paths
                if not os.path.exists(data['images_folder']):
                    response = {'success': False, 'error': 'Images folder does not exist'}
                elif not os.path.exists(data['csv_file']):
                    response = {'success': False, 'error': 'CSV/XLSX file does not exist'}
                else:
                    # Reset state
                    processing_state['is_processing'] = True
                    processing_state['is_paused'] = False
                    processing_state['should_stop'] = False
                    processing_state['progress'] = 0
                    processing_state['total'] = 0
                    processing_state['status'] = 'Starting...'
                    processing_state['logs'] = []
                    processing_state['error'] = None
                    
                    # Start processing thread
                    thread = threading.Thread(
                        target=process_images,
                        args=(data,),
                        daemon=True
                    )
                    thread.start()
                    response = {'success': True}
            
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps(response).encode())
            
        elif self.path == '/api/continue':
            processing_state['is_paused'] = False
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps({'success': True}).encode())
            
        elif self.path == '/api/stop':
            processing_state['should_stop'] = True
            processing_state['is_paused'] = False
            self.send_response(200)
            self.send_header('Content-type', 'application/json')
            self.send_header('Access-Control-Allow-Origin', '*')
            self.end_headers()
            self.wfile.write(json.dumps({'success': True}).encode())
        else:
            self.send_error(404)
    
    def log_message(self, format, *args):
        pass  # Suppress server logs

def process_images(data):
    try:
        progress_queue.put({'type': 'log', 'message': 'Starting georeferencing process...'})
        
        image_directory = data['images_folder']
        input_file_name = data['csv_file']
        output_directory = data['output_dir']
        filter_every_n_image = int(data.get('filter_n', 1))
        delete_unneeded_images = data.get('delete_unneeded', 'false') == 'on'
        
        # Create output directories
        directory_geo = "georeferenced_images"
        directory_geo_rotate = "georeferenced_rotated"
        
        path_georeferenced_image_folder = os.path.join(output_directory, directory_geo)
        path_georeferenced_rotated_image_folder = os.path.join(output_directory, directory_geo_rotate)
        
        progress_queue.put({'type': 'log', 'message': 'Creating output directories...'})
        create_new_directory(path=output_directory, directory_name=directory_geo)
        create_new_directory(path=output_directory, directory_name=directory_geo_rotate)
        
        # Convert CSV to XLSX if needed
        if input_file_name.endswith(".csv"):
            progress_queue.put({'type': 'log', 'message': 'Converting CSV to XLSX...'})
            xlsx_file = csv_to_xlsx(file_name=input_file_name)
        elif input_file_name.endswith(".xlsx"):
            xlsx_file = input_file_name
        else:
            raise ValueError("Input file must be CSV or XLSX")
        
        # Read Excel and convert to UTM
        progress_queue.put({'type': 'log', 'message': 'Reading coordinates and converting to UTM...'})
        file_output_name, df = read_excel_DD_return_df_UTM(
            image_directory=image_directory, xlsx_file=xlsx_file
        )
        
        # Calculate camera parameters
        camera = FlirCamera()
        half_w, half_h = find_image_width_and_length_in_meters(
            Sw=camera.Sw, Fr=camera.Fr, H=camera.H, 
            imW=camera.imW, imH=camera.imH
        )
        progress_queue.put({'type': 'log', 'message': f'Camera parameters: half_w={half_w:.2f}m, half_h={half_h:.2f}m'})
        
        # Process images
        total_images = len(df)
        processed = 0
        not_found_images = []
        
        progress_queue.put({'type': 'log', 'message': f'Found {total_images} images in CSV/XLSX file'})
        progress_queue.put({'type': 'log', 'message': f'Looking for images in: {image_directory}'})
        
        # Check if images directory exists and list available files
        if not os.path.exists(image_directory):
            raise ValueError(f"Images directory does not exist: {image_directory}")
        
        # Try to find images in subdirectories if not found directly
        import glob
        available_images = set()
        # Check direct path
        for ext in ['*.tif', '*.tiff', '*.TIF', '*.TIFF']:
            available_images.update([os.path.basename(f) for f in glob.glob(os.path.join(image_directory, ext))])
        # Check common subdirectories
        for subdir in ['images', 'Images', 'IMAGES', 'data', 'Data']:
            subdir_path = os.path.join(image_directory, subdir)
            if os.path.exists(subdir_path):
                progress_queue.put({'type': 'log', 'message': f'Found subdirectory: {subdir_path}'})
                for ext in ['*.tif', '*.tiff', '*.TIF', '*.TIFF']:
                    available_images.update([os.path.basename(f) for f in glob.glob(os.path.join(subdir_path, ext))])
        
        if available_images:
            progress_queue.put({'type': 'log', 'message': f'Found {len(available_images)} image files in directory'})
        else:
            progress_queue.put({'type': 'log', 'message': 'WARNING: No image files found in directory. Will try to process anyway.'})
        
        progress_queue.put({'type': 'progress', 'current': 0, 'total': total_images, 'message': 'Starting georeferencing...'})
        
        i = 0
        for j in range(0, len(df)):
            if processing_state['should_stop']:
                progress_queue.put({'type': 'log', 'message': 'Processing stopped by user'})
                processing_state['is_processing'] = False
                return
            
            while processing_state['is_paused'] and not processing_state['should_stop']:
                import time
                time.sleep(0.1)
            
            if j == 0:
                i = j
            
            raster_name = df["picture"][i]
            
            # Try multiple possible paths
            possible_paths = [
                os.path.join(image_directory, raster_name),
                os.path.join(image_directory, "images", raster_name),
                os.path.join(image_directory, "Images", raster_name),
            ]
            
            raster_image = None
            for path in possible_paths:
                if os.path.exists(path):
                    raster_image = path
                    break
            
            if raster_image:
                lat = df["POINT_X"][i]
                long = df["POINT_Y"][i]
                kappa = df["kappa"][i]
                
                raster_image_geo = os.path.join(path_georeferenced_image_folder, raster_name)
                raster_image_geo_rotate = os.path.join(path_georeferenced_rotated_image_folder, raster_name)
                
                progress_queue.put({'type': 'log', 'message': f'Processing {raster_name} ({processed+1}/{total_images})...'})
                
                georeference_raster(
                    input_raster_name=raster_image,
                    output_raster_name=raster_image_geo,
                    rotate_raster_name=raster_image_geo_rotate,
                    lat=lat, long=long, kappa=kappa,
                    half_w=half_w, half_h=half_h
                )
                
                processed += 1
                progress_queue.put({'type': 'progress', 'current': processed, 'total': total_images, 
                                  'message': f'Processed {processed}/{total_images}'})
            else:
                not_found_images.append(raster_name)
                progress_queue.put({'type': 'log', 'message': f'Image not found: {raster_name} (checked: {possible_paths[0]})'})
            
            i += filter_every_n_image
            if i >= len(df):
                break
        
        if not_found_images:
            progress_queue.put({'type': 'log', 'message': f'WARNING: {len(not_found_images)} images were not found:'})
            for img in not_found_images[:10]:  # Show first 10
                progress_queue.put({'type': 'log', 'message': f'  - {img}'})
            if len(not_found_images) > 10:
                progress_queue.put({'type': 'log', 'message': f'  ... and {len(not_found_images) - 10} more'})
        
        if delete_unneeded_images:
            progress_queue.put({'type': 'log', 'message': 'Deleting ungeoreferenced images folder...'})
            shutil.rmtree(path_georeferenced_image_folder)
        
        progress_queue.put({'type': 'log', 'message': f'Successfully processed {processed} images'})
        processing_state['is_processing'] = False
        processing_state['status'] = f'Complete! Processed {processed} images.'
        
    except Exception as e:
        import traceback
        error_msg = str(e)
        processing_state['error'] = error_msg
        processing_state['is_processing'] = False
        progress_queue.put({'type': 'log', 'message': f'ERROR: {error_msg}'})

if __name__ == '__main__':
    import socket
    
    port = 5000
    
    # Try to find an available port starting from 5000
    for p in range(5000, 5010):
        try:
            test_socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            test_socket.bind(('', p))
            test_socket.close()
            port = p
            break
        except OSError:
            continue
    
    url = f'http://localhost:{port}'
    
    # Get local IP address for network access
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        local_ip = s.getsockname()[0]
        s.close()
        network_url = f'http://{local_ip}:{port}'
    except:
        local_ip = None
        network_url = None
    
    print('\n' + '='*60)
    print('FLIR Georeferencing Tool - Web Interface')
    print('='*60)
    print(f'\nStarting web server on port {port}...')
    print(f'\nLocal access:  {url}')
    if network_url:
        print(f'Network access: {network_url}')
    print('\nPress Ctrl+C to stop the server\n')
    
    try:
        webbrowser.open(url)
    except:
        pass
    
    with socketserver.TCPServer(("0.0.0.0", port), GeoreferenceHandler) as httpd:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\n\nServer stopped.")
