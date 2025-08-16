#!/usr/bin/env python3
"""
LED On-Demand Snapshot Copier - Immediate copying with on-demand discovery
No source scanning - workers discover and copy files simultaneously
"""

from dotenv import load_dotenv
import os
import requests
import time
import json
import logging
from datetime import datetime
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
NUM_WORKERS = 15

@dataclass
class FolderTask:
    """Folder to process"""
    folder_path: str
    depth: int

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
                    time.sleep(retry_after)
                    continue
                
                return response
                
            except Exception as e:
                if attempt < 2:
                    time.sleep(2 ** attempt)
                    continue
                return None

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
            
        except:
            continue
    
    print(f"📁 Folder Coordinator completed: {len(created_folders)} folders created")

def discover_and_copy_worker(worker_id: int, folder_work_queue: Queue, folder_create_queue: Queue, 
                           result_queue: Queue, copied_files, stop_event):
    """Worker that discovers folders/files and copies them on-demand"""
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
    folders_processed = 0
    
    print(f"👷 Worker {worker_id} started - on-demand discovery mode")
    
    while not stop_event.is_set():
        try:
            # Get folder to process
            folder_task = folder_work_queue.get(timeout=1)
            if folder_task is None:  # Shutdown signal
                break
            
            folder_path = folder_task.folder_path
            depth = folder_task.depth
            
            # Get folder contents from source
            if folder_path:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root:/{folder_path}:/children?$top=1000"
            else:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root/children?$top=1000"
            
            folders_processed += 1
            result_queue.put(("folder_processed", f"Worker {worker_id} processing: {folder_path or 'root'}"))
            
            while url:
                response = auth.make_graph_request(url)
                if not response or response.status_code != 200:
                    result_queue.put(("error", f"Worker {worker_id}: Failed to get folder contents for {folder_path}: {response.status_code if response else 'No response'}"))
                    break
                    
                data = response.json()
                items = data.get('value', [])
                
                for item in items:
                    if stop_event.is_set():
                        break
                        
                    if 'file' in item:
                        # Process file
                        file_name = item['name']
                        file_path = f"{folder_path}/{file_name}" if folder_path else file_name
                        
                        # Skip if already copied
                        if file_path in copied_files:
                            files_skipped += 1
                            continue
                        
                        # Request folder creation if needed
                        if folder_path:
                            folder_create_queue.put(FolderTask(folder_path, depth))
                        
                        # Copy file
                        if copy_file_immediate(auth, item, file_path, folder_path, 
                                             source_drive_id, dest_drive_id, result_queue, worker_id):
                            files_copied += 1
                            copied_files[file_path] = True
                        
                    elif 'folder' in item:
                        # Add subfolder to work queue for other workers to process
                        subfolder_name = item['name']
                        subfolder_path = f"{folder_path}/{subfolder_name}" if folder_path else subfolder_name
                        
                        # Distribute work - add subfolder for processing
                        if depth < 15:  # Prevent infinite recursion
                            folder_work_queue.put(FolderTask(subfolder_path, depth + 1))
                
                url = data.get('@odata.nextLink')
            
            # Note: multiprocessing.Queue doesn't need task_done() - removed
            
        except Exception as e:
            # Skip task_done errors silently
            if "task_done" in str(e):
                continue
            # Handle real errors with shorter delay
            result_queue.put(("worker_error", f"Worker {worker_id} error: {e}"))
            time.sleep(2)  # Shorter delay for real errors
            continue
    
    result_queue.put(("worker_done", f"Worker {worker_id}: {files_copied} copied, {files_skipped} skipped, {folders_processed} folders"))

def copy_file_immediate(auth, file_info, dest_file_path, folder_path, 
                       source_drive_id, dest_drive_id, result_queue, worker_id):
    """Copy file immediately - called from worker"""
    try:
        file_size = file_info.get('size', 0)
        
        # Copy file using Graph API
        copy_url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/items/{file_info['id']}/copy"
        
        # Get destination parent folder ID
        if folder_path:
            parent_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{folder_path}"
            parent_response = auth.make_graph_request(parent_url)
            if not parent_response or parent_response.status_code != 200:
                return False
            parent_id = parent_response.json()['id']
        else:
            root_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root")
            if not root_response or root_response.status_code != 200:
                return False
            parent_id = root_response.json()['id']
        
        copy_data = {
            "parentReference": {"driveId": dest_drive_id, "id": parent_id},
            "name": file_info['name']
        }
        
        # Use longer timeout for large files
        timeout = 300 if file_size > 100 * 1024 * 1024 else 60
        response = auth.make_graph_request(copy_url, method="POST", data=copy_data, timeout=timeout)
        
        if response and response.status_code == 202:
            result_queue.put(("file_copied", f"Worker {worker_id}: {dest_file_path}"))
            return True
        else:
            result_queue.put(("file_error", f"Worker {worker_id}: Failed to copy {dest_file_path}"))
            return False
            
    except Exception as e:
        result_queue.put(("file_error", f"Worker {worker_id}: Error copying {dest_file_path}: {e}"))
        return False

class OnDemandSnapshotCopier:
    """Master process coordinating on-demand copying"""
    
    def __init__(self):
        self.manager = Manager()
        self.copied_files = self.manager.dict()  # Shared dict as set
        self.folder_work_queue = Queue(maxsize=10000)
        self.folder_create_queue = Queue(maxsize=5000)
        self.result_queue = Queue()
        self.stop_event = mp.Event()
        
        # Statistics
        self.start_time = time.time()
        self.files_copied = 0
        self.files_skipped = 0
        self.folders_created = 0
        self.folders_processed = 0
        self.errors = []
        
        # Load already-copied files
        self._load_copied_files_inventory()
        
        # For updating inventory with newly copied files
        self.newly_copied_files = []
        self.inventory_file = "destination_inventory_updated.json"
        
        # Logging
        log_filename = f"led_ondemand_copier_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_filename),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        print("🚀 LED On-Demand Snapshot Copier")
        print("=" * 60)
        print(f"👷 Workers: {NUM_WORKERS} (High-Speed Mode)")
        print(f"🎯 Mode: Immediate copying with on-demand discovery")
        print(f"📂 Source: {SOURCE_SITE}{SOURCE_SITE_PATH}")
        print(f"📁 Destination: {DEST_SITE}{DEST_SITE_PATH}")
        print(f"📝 Log: {log_filename}")
        print("=" * 60)
    
    def _load_copied_files_inventory(self):
        """Load already-copied files from parsed log"""
        try:
            # Try updated inventory first
            with open("destination_inventory_updated.json", 'r') as f:
                data = json.load(f)
                for file_path in data['files']:
                    self.copied_files[file_path] = True
                print(f"✅ Loaded {len(data['files']):,} already-copied files from updated inventory")
                print(f"📊 Previous progress: {data.get('total_known_copied', 0):,} total files copied")
        except FileNotFoundError:
            try:
                # Fall back to original inventory
                with open("destination_inventory.json", 'r') as f:
                    data = json.load(f)
                    for file_path in data['files']:
                        self.copied_files[file_path] = True
                    print(f"✅ Loaded {len(data['files']):,} already-copied files")
            except FileNotFoundError:
                print("⚠️  No inventory file found - will copy all files")
    
    def _update_inventory_incremental(self):
        """Update inventory file with newly copied files"""
        try:
            # Load current inventory
            if os.path.exists(self.inventory_file):
                with open(self.inventory_file, 'r') as f:
                    inventory = json.load(f)
            else:
                # Fallback to original
                with open("destination_inventory.json", 'r') as f:
                    inventory = json.load(f)
            
            # Add newly copied files with metadata
            existing_files = set(inventory['files'])
            current_date = datetime.now().isoformat()
            new_files = []
            
            # Initialize file metadata if not exists
            if 'file_metadata' not in inventory:
                inventory['file_metadata'] = {}
            
            for file_path in self.newly_copied_files:
                if file_path not in existing_files:
                    new_files.append(file_path)
                    existing_files.add(file_path)
                    # Add metadata for retrospective analysis
                    inventory['file_metadata'][file_path] = {
                        'date_added': current_date,
                        'copier_type': 'multiprocess_ondemand',
                        'worker_count': NUM_WORKERS
                    }
            
            if new_files:
                inventory['files'].extend(new_files)
                inventory['last_incremental_update'] = current_date
                inventory['total_files'] = len(inventory['files'])
                inventory['multiprocess_session'] = {
                    'session_date': current_date,
                    'files_added_this_session': len(new_files),
                    'worker_count': NUM_WORKERS
                }
                
                # Save updated inventory
                with open(self.inventory_file, 'w') as f:
                    json.dump(inventory, f, indent=2)
                
                print(f"💾 Updated inventory with {len(new_files)} new files")
        
        except Exception as e:
            print(f"⚠️  Failed to update inventory: {e}")
    
    def start_copying(self):
        """Start immediate on-demand copying"""
        print("🚀 Starting immediate copying with on-demand discovery...")
        
        # Seed the work queue with root folder
        self.folder_work_queue.put(FolderTask("", 0))
        
        # Start folder coordinator
        folder_coordinator = Process(
            target=folder_coordinator_process,
            args=(self.folder_create_queue, self.result_queue, self.stop_event)
        )
        folder_coordinator.start()
        
        # Start discovery+copy workers
        workers = []
        for i in range(NUM_WORKERS):
            worker = Process(
                target=discover_and_copy_worker,
                args=(i+1, self.folder_work_queue, self.folder_create_queue, self.result_queue, 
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
                result_type, message = self.result_queue.get(timeout=5)
                
                if result_type == "file_copied":
                    self.files_copied += 1
                    # Extract file path from worker message: "Worker X: file_path"
                    if ": " in message:
                        file_path = message.split(": ", 1)[1]
                        self.newly_copied_files.append(file_path)
                        self.logger.info(f"📄 COPIED: {file_path}")
                        # Update inventory every 50 files
                        if len(self.newly_copied_files) % 50 == 0:
                            self._update_inventory_incremental()
                elif result_type == "file_error":
                    self.errors.append(message)
                    # Extract filepath and log error with timestamp
                    if ": " in message:
                        # Message format: "Worker X: Failed to copy filepath" or "Worker X: Error copying filepath: details"
                        worker_part, rest = message.split(": ", 1)
                        if "Failed to copy" in rest:
                            file_path = rest.replace("Failed to copy ", "")
                            self.logger.error(f"❌ FAILED: {file_path}")
                        elif "Error copying" in rest:
                            parts = rest.split(": ", 1)
                            if len(parts) >= 2:
                                file_path = parts[0].replace("Error copying ", "")
                                error_detail = parts[1]
                                self.logger.error(f"❌ FAILED: {file_path} - {error_detail}")
                            else:
                                file_path = parts[0].replace("Error copying ", "")
                                self.logger.error(f"❌ FAILED: {file_path}")
                        else:
                            self.logger.error(f"❌ ERROR: {message}")
                    else:
                        self.logger.error(f"❌ ERROR: {message}")
                elif result_type == "folder_created":
                    self.folders_created += 1
                elif result_type == "folder_processed":
                    self.folders_processed += 1
                elif result_type == "worker_done":
                    print(f"✅ {message}")
                elif result_type == "error":
                    self.errors.append(message)
                    self.logger.error(f"❌ SYSTEM ERROR: {message}")
                elif result_type == "worker_error":
                    self.errors.append(message)
                    print(f"⚠️  {message}")
                    # Don't log task_done errors to file (too spammy)
                    if "task_done" not in message:
                        self.logger.error(f"⚠️  WORKER ERROR: {message}")
                
                # Progress report every 30 seconds
                if time.time() - last_report > 30:
                    self._print_progress()
                    last_report = time.time()
                    
            except:
                # Check if work queue is empty and no more work
                if self.folder_work_queue.empty():
                    print(f"📋 Work queue empty. Waiting for workers to add more folders...")
                    time.sleep(30)  # Wait for workers to discover more folders
                    if self.folder_work_queue.empty():
                        print(f"📋 Work queue still empty after 30s. Checking for completion...")
                        time.sleep(60)  # Wait longer for async work
                        if self.folder_work_queue.empty():
                            print("🏁 No more work detected - finishing...")
                            break
                continue
        
        # Final inventory update
        if self.newly_copied_files:
            self._update_inventory_incremental()
            print(f"💾 Final inventory update: {len(self.newly_copied_files)} files total")
        
        # Shutdown processes
        print("🛑 Shutting down processes...")
        self.stop_event.set()
        
        # Send shutdown signals
        for _ in range(NUM_WORKERS):
            self.folder_work_queue.put(None)
        self.folder_create_queue.put(None)
        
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
        
        print(f"📊 Progress: {self.files_copied:,} copied | "
              f"{self.folders_processed:,} folders processed | "
              f"Rate: {rate:.1f} files/sec | "
              f"Runtime: {elapsed/3600:.1f}h | "
              f"Errors: {len(self.errors)}")
    
    def _generate_final_report(self):
        """Generate final completion report"""
        end_time = time.time()
        duration = end_time - self.start_time
        
        print("\n" + "=" * 70)
        print("🏁 ON-DEMAND SNAPSHOT BACKUP COMPLETED")
        print("=" * 70)
        print(f"📊 FINAL STATISTICS:")
        print(f"   📄 Files copied: {self.files_copied:,}")
        print(f"   📁 Folders processed: {self.folders_processed:,}")
        print(f"   📁 Folders created: {self.folders_created:,}")
        print(f"   ❌ Errors: {len(self.errors):,}")
        print(f"   ⏱️  Duration: {duration/3600:.1f} hours")
        print(f"   📈 Average rate: {self.files_copied/duration:.1f} files/sec")

def main():
    print("🚀 LED On-Demand Snapshot Copier")
    print("=" * 70)
    
    # Auto-confirm for background execution
    if len(sys.argv) > 1 and sys.argv[1] == '--auto-confirm':
        print("✅ Auto-confirmed for background execution")
    else:
        confirm = input("⚠️  Start immediate copying with 10 workers? (y/N): ")
        if confirm.lower() != 'y':
            print("❌ Operation cancelled")
            return
    
    copier = OnDemandSnapshotCopier()
    copier.start_copying()

if __name__ == "__main__":
    main()