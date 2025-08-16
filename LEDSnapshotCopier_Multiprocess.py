#!/usr/bin/env python3
"""
LED Multiprocess Snapshot Copier - High-Performance Backup with 10 Workers
Creates exact 1:1 backup of source SharePoint structure using multiprocessing
"""

from dotenv import load_dotenv
import os
import requests
import time
import json
import logging
from datetime import datetime, timedelta
from msal import ConfidentialClientApplication
import multiprocessing as mp
from multiprocessing import Queue, Process, Manager
import threading
from dataclasses import dataclass
from typing import List, Dict
import signal
import sys

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

# SharePoint sites - PRODUCTION CONFIGURATION
SOURCE_SITE = "ledconnection2015.sharepoint.com"
SOURCE_SITE_PATH = "/sites/Documents"
SOURCE_FOLDER = ""

DEST_SITE = "ledconnection2015.sharepoint.com"
DEST_SITE_PATH = "/sites/Documents-Snapshot-20250806"
DEST_FOLDER = ""

# Multiprocess configuration
NUM_WORKERS = 10
BATCH_SIZE = 50  # Files per worker batch

@dataclass
class FileTask:
    """File copy task"""
    file_id: str
    file_name: str
    file_size: int
    source_path: str
    dest_path: str
    folder_path: str
    last_modified: str

@dataclass
class FolderTask:
    """Folder creation task"""
    folder_path: str

class SharePointAuth:
    """Shared authentication helper"""
    def __init__(self):
        self.access_token = None
        self.token_expires_at = 0
        
    def get_access_token(self):
        """Get access token with caching"""
        if time.time() < self.token_expires_at:
            return self.access_token

        authority = f"https://login.microsoftonline.com/{TENANT_ID}"
        scope = ["https://graph.microsoft.com/.default"]
        
        app = ConfidentialClientApplication(
            CLIENT_ID,
            authority=authority,
            client_credential=CLIENT_SECRET
        )
        
        result = app.acquire_token_for_client(scopes=scope)
        
        if "access_token" in result:
            self.access_token = result["access_token"]
            self.token_expires_at = time.time() + result.get("expires_in", 3600) - 300
            return self.access_token
        else:
            raise Exception(f"Failed to acquire token: {result}")

    def make_graph_request(self, url, method="GET", data=None, timeout=60):
        """Make Graph API request with retry logic"""
        headers = {
            'Authorization': f'Bearer {self.get_access_token()}',
            'Content-Type': 'application/json'
        }
        
        for attempt in range(3):
            try:
                if method == "GET":
                    response = requests.get(url, headers=headers, timeout=timeout)
                elif method == "POST":
                    response = requests.post(url, headers=headers, json=data, timeout=timeout)
                elif method == "PUT":
                    response = requests.put(url, headers=headers, json=data, timeout=timeout)
                
                if response.status_code == 429:  # Rate limited
                    retry_after = int(response.headers.get('Retry-After', 60))
                    print(f"Worker rate limited, waiting {retry_after} seconds...")
                    time.sleep(retry_after)
                    continue
                
                return response
                
            except Exception as e:
                if attempt < 2:
                    time.sleep(2 ** attempt)
                    continue
                print(f"Request failed after 3 attempts: {e}")
                return None

class DestinationInventory:
    """Builds inventory of already-copied files"""
    
    def __init__(self):
        self.auth = SharePointAuth()
        self.dest_drive_id = None
        self.copied_files = set()
        self.inventory_file = "destination_inventory.json"
        
    def initialize_destination_drive(self):
        """Get destination drive ID"""
        dest_url = f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive"
        response = self.auth.make_graph_request(dest_url)
        if response and response.status_code == 200:
            self.dest_drive_id = response.json()["id"]
            return True
        return False
        
    def scan_destination_recursive(self, folder_path="", level=0):
        """Recursively scan destination to build file inventory"""
        print(f"{'  ' * level}🔍 Scanning: {folder_path or 'root'}")
        
        if folder_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{folder_path}:/children?$top=1000"
        else:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root/children?$top=1000"
            
        while url:
            response = self.auth.make_graph_request(url)
            if not response or response.status_code != 200:
                break
                
            data = response.json()
            items = data.get('value', [])
            
            for item in items:
                if 'file' in item:
                    # Add file to inventory
                    file_path = f"{folder_path}/{item['name']}" if folder_path else item['name']
                    self.copied_files.add(file_path)
                elif 'folder' in item:
                    # Recursively scan subfolder
                    subfolder_path = f"{folder_path}/{item['name']}" if folder_path else item['name']
                    self.scan_destination_recursive(subfolder_path, level + 1)
            
            url = data.get('@odata.nextLink')
    
    def build_inventory(self):
        """Build complete inventory of destination files"""
        print("🔍 Building destination file inventory...")
        start_time = time.time()
        
        if not self.initialize_destination_drive():
            print("❌ Failed to initialize destination drive")
            return False
            
        self.scan_destination_recursive()
        
        # Save inventory to file
        inventory_data = {
            "timestamp": datetime.now().isoformat(),
            "destination": f"{DEST_SITE}{DEST_SITE_PATH}",
            "files_found": len(self.copied_files),
            "files": list(self.copied_files)
        }
        
        with open(self.inventory_file, 'w') as f:
            json.dump(inventory_data, f, indent=2)
            
        elapsed = time.time() - start_time
        print(f"✅ Inventory complete: {len(self.copied_files):,} files found in {elapsed:.1f}s")
        print(f"💾 Inventory saved to: {self.inventory_file}")
        
        return True
    
    def load_inventory(self):
        """Load existing inventory from file"""
        try:
            with open(self.inventory_file, 'r') as f:
                data = json.load(f)
                self.copied_files = set(data['files'])
                print(f"📂 Loaded inventory: {len(self.copied_files):,} files")
                return True
        except FileNotFoundError:
            print("📂 No existing inventory found, will build new one")
            return False

def folder_coordinator_process(folder_queue: Queue, result_queue: Queue, stop_event):
    """Single process responsible for creating ALL folders"""
    auth = SharePointAuth()
    
    # Get destination drive ID
    dest_url = f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive"
    response = auth.make_graph_request(dest_url)
    if not response or response.status_code != 200:
        result_queue.put(("error", "Failed to initialize destination drive"))
        return
    
    dest_drive_id = response.json()["id"]
    created_folders = set()
    
    print("📁 Folder Coordinator started")
    
    while not stop_event.is_set():
        try:
            folder_task = folder_queue.get(timeout=1)
            if folder_task is None:  # Shutdown signal
                break
                
            folder_path = folder_task.folder_path
            if not folder_path or folder_path in created_folders:
                folder_queue.task_done()
                continue
                
            # Create folder hierarchy
            path_parts = [part for part in folder_path.split('/') if part.strip()]
            current_path = ""
            
            for part in path_parts:
                parent_path = current_path
                current_path = f"{current_path}/{part}" if current_path else part
                
                if current_path in created_folders:
                    continue
                    
                # Check if folder exists
                check_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{current_path}"
                response = auth.make_graph_request(check_url)
                
                if response and response.status_code == 200:
                    created_folders.add(current_path)
                    continue
                
                # Create folder
                if parent_path:
                    create_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{parent_path}:/children"
                else:
                    create_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root/children"
                
                folder_data = {"name": part, "folder": {}}
                response = auth.make_graph_request(create_url, method="POST", data=folder_data)
                
                if response and response.status_code == 201:
                    created_folders.add(current_path)
                    result_queue.put(("folder_created", current_path))
                else:
                    result_queue.put(("folder_error", f"Failed to create: {current_path}"))
            
            folder_queue.task_done()
            
        except:
            continue
    
    print(f"📁 Folder Coordinator completed: {len(created_folders)} folders created")

def worker_process(worker_id: int, work_queue: Queue, folder_queue: Queue, result_queue: Queue, 
                  copied_files, stop_event):
    """Worker process for copying files"""
    auth = SharePointAuth()
    
    # Initialize drives
    source_url = f"https://graph.microsoft.com/v1.0/sites/{SOURCE_SITE}:{SOURCE_SITE_PATH}:/drive"
    dest_url = f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive"
    
    source_response = auth.make_graph_request(source_url)
    dest_response = auth.make_graph_request(dest_url)
    
    if not (source_response and dest_response and 
            source_response.status_code == 200 and dest_response.status_code == 200):
        result_queue.put(("error", f"Worker {worker_id}: Failed to initialize drives"))
        return
    
    source_drive_id = source_response.json()["id"]
    dest_drive_id = dest_response.json()["id"]
    
    files_copied = 0
    files_skipped = 0
    
    print(f"👷 Worker {worker_id} started")
    
    while not stop_event.is_set():
        try:
            file_task = work_queue.get(timeout=1)
            if file_task is None:  # Shutdown signal
                break
            
            # Skip if already copied
            if file_task.dest_path in copied_files:
                files_skipped += 1
                work_queue.task_done()
                continue
            
            # Request folder creation if needed
            if file_task.folder_path:
                folder_queue.put(FolderTask(file_task.folder_path))
            
            # Copy file using Graph API
            copy_url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/items/{file_task.file_id}/copy"
            
            # Get destination parent folder ID
            if file_task.folder_path:
                parent_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{file_task.folder_path}"
                parent_response = auth.make_graph_request(parent_url)
                if not parent_response or parent_response.status_code != 200:
                    result_queue.put(("error", f"Worker {worker_id}: Failed to get parent folder for {file_task.dest_path}"))
                    work_queue.task_done()
                    continue
                parent_id = parent_response.json()['id']
            else:
                root_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root")
                if not root_response or root_response.status_code != 200:
                    result_queue.put(("error", f"Worker {worker_id}: Failed to get root folder"))
                    work_queue.task_done()
                    continue
                parent_id = root_response.json()['id']
            
            copy_data = {
                "parentReference": {"driveId": dest_drive_id, "id": parent_id},
                "name": file_task.file_name
            }
            
            # Use longer timeout for large files
            timeout = 300 if file_task.file_size > 100 * 1024 * 1024 else 60
            response = auth.make_graph_request(copy_url, method="POST", data=copy_data, timeout=timeout)
            
            if response and response.status_code == 202:
                files_copied += 1
                copied_files[file_task.dest_path] = True  # Add to shared dict
                result_queue.put(("file_copied", file_task.dest_path))
            else:
                error_msg = f"Copy failed: {response.status_code if response else 'No response'}"
                result_queue.put(("file_error", f"{file_task.dest_path}: {error_msg}"))
            
            work_queue.task_done()
            
        except:
            continue
    
    result_queue.put(("worker_done", f"Worker {worker_id}: {files_copied} copied, {files_skipped} skipped"))

class MultiprocessSnapshotCopier:
    """Master process coordinating the multiprocess copying"""
    
    def __init__(self):
        self.inventory = DestinationInventory()
        self.manager = Manager()
        self.copied_files = self.manager.dict()  # Shared dict as set across processes
        self.work_queue = Queue(maxsize=1000)
        self.folder_queue = Queue(maxsize=500)
        self.result_queue = Queue()
        self.stop_event = mp.Event()
        
        # Statistics
        self.start_time = time.time()
        self.total_files_to_copy = 0
        self.files_copied = 0
        self.files_skipped = 0
        self.folders_created = 0
        self.errors = []
        
        # Logging
        log_filename = f"led_multiprocess_copier_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_filename),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        print("🚀 LED Multiprocess Snapshot Copier")
        print("=" * 60)
        print(f"👷 Workers: {NUM_WORKERS}")
        print(f"📂 Source: {SOURCE_SITE}{SOURCE_SITE_PATH}")
        print(f"📁 Destination: {DEST_SITE}{DEST_SITE_PATH}")
        print(f"📝 Log: {log_filename}")
        print("=" * 60)
    
    def build_work_queue(self):
        """Scan source and build work queue of files to copy"""
        print("🔍 Building work queue from source...")
        
        # Load existing inventory (parsed from log file)
        if not self.inventory.load_inventory():
            print("❌ No inventory file found - run parse_copied_files.py first")
            return False
        
        # Initialize copied files dict (using as set)
        for file_path in self.inventory.copied_files:
            self.copied_files[file_path] = True
        
        # Get source drive
        auth = SharePointAuth()
        source_url = f"https://graph.microsoft.com/v1.0/sites/{SOURCE_SITE}:{SOURCE_SITE_PATH}:/drive"
        response = auth.make_graph_request(source_url)
        if not response or response.status_code != 200:
            print("❌ Failed to get source drive")
            return False
        
        source_drive_id = response.json()["id"]
        
        # Recursively scan source
        def scan_source_folder(folder_path="", level=0):
            print(f"{'  ' * level}📂 Scanning source: {folder_path or 'root'}")
            
            if folder_path:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root:/{folder_path}:/children?$top=1000"
            else:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root/children?$top=1000"
            
            while url:
                response = auth.make_graph_request(url)
                if not response or response.status_code != 200:
                    break
                
                data = response.json()
                items = data.get('value', [])
                
                for item in items:
                    if 'file' in item:
                        file_name = item['name']
                        source_path = f"{folder_path}/{file_name}" if folder_path else file_name
                        dest_path = source_path  # Same structure
                        
                        # Skip if already copied
                        if dest_path not in self.copied_files:
                            task = FileTask(
                                file_id=item['id'],
                                file_name=file_name,
                                file_size=item.get('size', 0),
                                source_path=source_path,
                                dest_path=dest_path,
                                folder_path=folder_path,
                                last_modified=item.get('lastModifiedDateTime', '')
                            )
                            self.work_queue.put(task)
                            self.total_files_to_copy += 1
                            
                    elif 'folder' in item:
                        subfolder_name = item['name']
                        subfolder_path = f"{folder_path}/{subfolder_name}" if folder_path else subfolder_name
                        scan_source_folder(subfolder_path, level + 1)
                
                url = data.get('@odata.nextLink')
        
        scan_source_folder()
        print(f"✅ Work queue built: {self.total_files_to_copy:,} files to copy")
        return True
    
    def start_copying(self):
        """Start multiprocess copying"""
        print(f"🚀 Starting {NUM_WORKERS} workers + folder coordinator...")
        
        # Start folder coordinator
        folder_coordinator = Process(
            target=folder_coordinator_process,
            args=(self.folder_queue, self.result_queue, self.stop_event)
        )
        folder_coordinator.start()
        
        # Start worker processes
        workers = []
        for i in range(NUM_WORKERS):
            worker = Process(
                target=worker_process,
                args=(i+1, self.work_queue, self.folder_queue, self.result_queue, 
                     self.copied_files, self.stop_event)
            )
            worker.start()
            workers.append(worker)
        
        # Monitor progress
        def signal_handler(sig, frame):
            print("\n🛑 Shutdown requested...")
            self.stop_event.set()
        
        signal.signal(signal.SIGINT, signal_handler)
        signal.signal(signal.SIGTERM, signal_handler)
        
        # Process results
        last_report = time.time()
        while not self.stop_event.is_set():
            try:
                result_type, message = self.result_queue.get(timeout=1)
                
                if result_type == "file_copied":
                    self.files_copied += 1
                elif result_type == "file_error":
                    self.errors.append(message)
                elif result_type == "folder_created":
                    self.folders_created += 1
                elif result_type == "folder_error":
                    self.errors.append(message)
                elif result_type == "worker_done":
                    print(f"✅ {message}")
                elif result_type == "error":
                    self.errors.append(message)
                
                # Progress report every 30 seconds
                if time.time() - last_report > 30:
                    self._print_progress()
                    last_report = time.time()
                    
            except:
                continue
            
            # Check if all work is done
            if (self.files_copied + len(self.errors) >= self.total_files_to_copy):
                break
        
        # Shutdown processes
        print("🛑 Shutting down processes...")
        self.stop_event.set()
        
        # Send shutdown signals
        for _ in range(NUM_WORKERS):
            self.work_queue.put(None)
        self.folder_queue.put(None)
        
        # Wait for processes to finish
        for worker in workers:
            worker.join(timeout=10)
            if worker.is_alive():
                worker.terminate()
        
        folder_coordinator.join(timeout=10)
        if folder_coordinator.is_alive():
            folder_coordinator.terminate()
        
        self._generate_final_report()
    
    def _print_progress(self):
        """Print progress update"""
        elapsed = time.time() - self.start_time
        rate = self.files_copied / elapsed if elapsed > 0 else 0
        remaining = self.total_files_to_copy - self.files_copied - len(self.errors)
        eta_seconds = remaining / rate if rate > 0 else 0
        
        print(f"📊 Progress: {self.files_copied:,}/{self.total_files_to_copy:,} "
              f"({self.files_copied/self.total_files_to_copy*100:.1f}%) | "
              f"Rate: {rate:.1f} files/sec | "
              f"ETA: {eta_seconds/3600:.1f}h | "
              f"Errors: {len(self.errors)}")
    
    def _generate_final_report(self):
        """Generate final completion report"""
        end_time = time.time()
        duration = end_time - self.start_time
        
        print("\n" + "=" * 70)
        print("🏁 MULTIPROCESS SNAPSHOT BACKUP COMPLETED")
        print("=" * 70)
        print(f"📊 FINAL STATISTICS:")
        print(f"   📄 Files copied: {self.files_copied:,}")
        print(f"   📄 Files already existed: {len(self.copied_files):,}")
        print(f"   📁 Folders created: {self.folders_created:,}")
        print(f"   ❌ Errors: {len(self.errors):,}")
        print(f"   ⏱️  Duration: {duration/3600:.1f} hours")
        print(f"   📈 Average rate: {self.files_copied/duration:.1f} files/sec")
        
        if self.errors:
            print(f"\n❌ ERROR SUMMARY ({len(self.errors)}):")
            for error in self.errors[:10]:
                print(f"   • {error}")
            if len(self.errors) > 10:
                print(f"   • ... and {len(self.errors) - 10} more errors")

def main():
    print("🚀 LED Multiprocess Snapshot Copier")
    print("=" * 70)
    
    # Auto-confirm for background execution
    if len(sys.argv) > 1 and sys.argv[1] == '--auto-confirm':
        print("✅ Auto-confirmed for background execution")
    else:
        confirm = input("⚠️  Start multiprocess copying with 10 workers? (y/N): ")
        if confirm.lower() != 'y':
            print("❌ Operation cancelled")
            return
    
    copier = MultiprocessSnapshotCopier()
    
    if not copier.build_work_queue():
        print("❌ Failed to build work queue")
        return
    
    copier.start_copying()

if __name__ == "__main__":
    main()