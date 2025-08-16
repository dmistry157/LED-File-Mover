#!/usr/bin/env python3
"""
LED Enhanced Snapshot Copier - Improved logging, resilience, and performance
Key improvements:
- Real-time inventory updates for all file operations
- Pre-filtering against inventory and failed files
- Enhanced worker error recovery
- Better SharePoint API rate limiting
- Accurate progress tracking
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
from typing import List, Dict, Set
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

# Enhanced multiprocess configuration - Optimized for D4ads_v5
NUM_WORKERS = 24  # Increased for D4ads_v5 (4 vCPUs, 16GB RAM, 50Gbps network)
BATCH_SIZE = 25   # Update inventory every 25 files instead of 50

@dataclass
class FolderTask:
    """Folder to process"""
    folder_path: str
    depth: int

class SharePointAuth:
    """Enhanced authentication with better rate limiting"""
    def __init__(self):
        self.access_token = None
        self.token_expires_at = 0
        self.last_request_time = 0
        self.request_count = 0
        self.request_window_start = time.time()
        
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

    def _apply_rate_limiting(self):
        """Apply intelligent rate limiting"""
        current_time = time.time()
        
        # Reset counter every minute
        if current_time - self.request_window_start > 60:
            self.request_count = 0
            self.request_window_start = current_time
        
        # Limit to 300 requests per minute (5 per second average)
        if self.request_count >= 300:
            sleep_time = 60 - (current_time - self.request_window_start)
            if sleep_time > 0:
                time.sleep(sleep_time)
                self.request_count = 0
                self.request_window_start = time.time()
        
        # Ensure minimum 0.2 seconds between requests
        time_since_last = current_time - self.last_request_time
        if time_since_last < 0.2:
            time.sleep(0.2 - time_since_last)
        
        self.last_request_time = time.time()
        self.request_count += 1

    def make_graph_request(self, url, method="GET", data=None, timeout=60):
        """Enhanced Graph API request with better retry logic"""
        self._apply_rate_limiting()
        
        headers = {
            'Authorization': f'Bearer {self.get_access_token()}',
            'Content-Type': 'application/json'
        }
        
        for attempt in range(5):  # Increased retry attempts
            try:
                if method == "GET":
                    response = requests.get(url, headers=headers, timeout=timeout)
                elif method == "POST":
                    response = requests.post(url, headers=headers, json=data, timeout=timeout)
                elif method == "PUT":
                    response = requests.put(url, headers=headers, json=data, timeout=timeout)
                
                if response.status_code == 429:  # Rate limited
                    retry_after = int(response.headers.get('Retry-After', 30))
                    time.sleep(min(retry_after, 120))  # Cap at 2 minutes
                    continue
                elif response.status_code == 401:  # Token expired
                    self.token_expires_at = 0  # Force token refresh
                    headers['Authorization'] = f'Bearer {self.get_access_token()}'
                    continue
                
                return response
                
            except Exception as e:
                if attempt < 4:
                    # Exponential backoff
                    wait_time = min(2 ** attempt, 30)
                    time.sleep(wait_time)
                    continue
                raise e
        
        return None

class EnhancedInventoryManager:
    """Real-time inventory management with thread safety"""
    def __init__(self, inventory_file, failed_files_file):
        self.inventory_file = inventory_file
        self.failed_files_file = failed_files_file
        self.lock = threading.Lock()
        self.inventory_cache = set()
        self.failed_files_cache = set()
        self.pending_updates = []
        
        self._load_inventory()
        self._load_failed_files()
    
    def _load_inventory(self):
        """Load existing inventory into memory cache"""
        try:
            with open(self.inventory_file, 'r') as f:
                inventory = json.load(f)
                self.inventory_cache = set(inventory.get('files', []))
            print(f"📋 Loaded {len(self.inventory_cache)} files from inventory cache")
        except FileNotFoundError:
            print("📋 No existing inventory found, starting fresh")
            self.inventory_cache = set()
        except Exception as e:
            print(f"⚠️ Error loading inventory: {e}")
            self.inventory_cache = set()
    
    def _load_failed_files(self):
        """Load failed files list into memory cache"""
        try:
            with open(self.failed_files_file, 'r') as f:
                lines = f.readlines()
                # Extract file paths from failed files list
                for line in lines:
                    line = line.strip()
                    if line and not line.startswith(('Failed Files', '=', 'Copy these', 'Source:', 'Destination:')):
                        self.failed_files_cache.add(line)
            print(f"📋 Loaded {len(self.failed_files_cache)} failed files to skip")
        except FileNotFoundError:
            print("📋 No failed files list found")
            self.failed_files_cache = set()
        except Exception as e:
            print(f"⚠️ Error loading failed files: {e}")
            self.failed_files_cache = set()
    
    def should_skip_file(self, file_path):
        """Check if file should be skipped (already in inventory or failed)"""
        return file_path in self.inventory_cache or file_path in self.failed_files_cache
    
    def mark_file_copied(self, file_path):
        """Mark file as copied in cache"""
        with self.lock:
            self.inventory_cache.add(file_path)
            self.pending_updates.append(('copied', file_path, datetime.now().isoformat()))
    
    def mark_file_skipped(self, file_path, reason):
        """Mark file as skipped"""
        with self.lock:
            self.pending_updates.append(('skipped', file_path, reason))
    
    def mark_file_failed(self, file_path, error):
        """Mark file as failed"""
        with self.lock:
            self.pending_updates.append(('failed', file_path, error))
    
    def flush_updates(self):
        """Write pending updates to disk"""
        with self.lock:
            if not self.pending_updates:
                return 0
            
            try:
                # Load current inventory
                try:
                    with open(self.inventory_file, 'r') as f:
                        inventory = json.load(f)
                except FileNotFoundError:
                    inventory = {
                        'timestamp': datetime.now().isoformat(),
                        'files': [],
                        'sessions': [],
                        'stats': {'copied': 0, 'skipped': 0, 'failed': 0}
                    }
                
                # Process updates
                new_files = []
                stats = {'copied': 0, 'skipped': 0, 'failed': 0}
                
                for action, file_path, detail in self.pending_updates:
                    if action == 'copied' and file_path not in inventory['files']:
                        new_files.append(file_path)
                        inventory['files'].append(file_path)
                    stats[action] += 1
                
                # Update inventory metadata
                inventory['timestamp'] = datetime.now().isoformat()
                inventory['total_files'] = len(inventory['files'])
                
                # Add session info
                if 'sessions' not in inventory:
                    inventory['sessions'] = []
                
                session_info = {
                    'session_date': datetime.now().isoformat(),
                    'updates_processed': len(self.pending_updates),
                    'new_files_added': len(new_files),
                    'stats': stats,
                    'worker_count': NUM_WORKERS
                }
                inventory['sessions'].append(session_info)
                
                # Save inventory
                with open(self.inventory_file, 'w') as f:
                    json.dump(inventory, f, indent=2)
                
                update_count = len(self.pending_updates)
                self.pending_updates.clear()
                
                return update_count
                
            except Exception as e:
                print(f"⚠️ Error flushing inventory updates: {e}")
                return 0

def check_file_exists_in_destination(auth, dest_drive_id, file_path):
    """Check if file already exists in destination"""
    try:
        if file_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{file_path}"
        else:
            return False
            
        response = auth.make_graph_request(url)
        return response and response.status_code == 200
    except:
        return False

def enhanced_discover_and_copy_worker(worker_id, folder_work_queue, folder_create_queue, 
                                     result_queue, inventory_manager, stop_event):
    """Enhanced worker with better error handling and filtering"""
    auth = SharePointAuth()
    
    # Get drive IDs
    source_drive_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/sites/{SOURCE_SITE}:{SOURCE_SITE_PATH}:/drive")
    dest_drive_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive")
    
    if not source_drive_response or not dest_drive_response:
        result_queue.put(("worker_error", f"Worker {worker_id}: Failed to get drive IDs"))
        return
    
    source_drive_id = source_drive_response.json()["id"]
    dest_drive_id = dest_drive_response.json()["id"]
    
    files_copied = 0
    files_skipped = 0
    files_already_exist = 0
    folders_processed = 0
    consecutive_errors = 0
    
    result_queue.put(("worker_started", f"Worker {worker_id} started successfully"))
    
    while not stop_event.is_set():
        try:
            # Get next folder to process
            try:
                folder_task = folder_work_queue.get(timeout=10)
            except:
                # No work available, continue monitoring
                continue
            
            folder_path = folder_task.folder_path
            depth = folder_task.depth
            
            # Get folder contents from source
            if folder_path:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root:/{folder_path}:/children?$top=1000"
            else:
                url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/root/children?$top=1000"
            
            folders_processed += 1
            result_queue.put(("folder_processed", f"Worker {worker_id} processing: {folder_path or 'root'}"))
            
            while url and not stop_event.is_set():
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
                        
                        # Enhanced pre-filtering
                        if inventory_manager.should_skip_file(file_path):
                            files_skipped += 1
                            inventory_manager.mark_file_skipped(file_path, "already_processed")
                            continue
                        
                        # Check if already exists in destination
                        if check_file_exists_in_destination(auth, dest_drive_id, file_path):
                            files_already_exist += 1
                            inventory_manager.mark_file_copied(file_path)  # Add to inventory
                            result_queue.put(("file_already_exists", f"Worker {worker_id}: {file_path}"))
                            continue
                        
                        # Request folder creation if needed
                        if folder_path:
                            folder_create_queue.put(FolderTask(folder_path, depth))
                        
                        # Copy file
                        if copy_file_enhanced(auth, item, file_path, folder_path, 
                                            source_drive_id, dest_drive_id, result_queue, worker_id):
                            files_copied += 1
                            inventory_manager.mark_file_copied(file_path)
                            consecutive_errors = 0  # Reset error counter on success
                        else:
                            consecutive_errors += 1
                            inventory_manager.mark_file_failed(file_path, "copy_failed")
                            
                            # If too many consecutive errors, take a longer break
                            if consecutive_errors >= 5:
                                result_queue.put(("worker_warning", f"Worker {worker_id}: {consecutive_errors} consecutive errors, taking extended break"))
                                time.sleep(30)
                                consecutive_errors = 0
                        
                    elif 'folder' in item:
                        # Add subfolder to work queue
                        subfolder_name = item['name']
                        subfolder_path = f"{folder_path}/{subfolder_name}" if folder_path else subfolder_name
                        
                        if depth < 20:  # Increased depth limit
                            folder_work_queue.put(FolderTask(subfolder_path, depth + 1))
                
                url = data.get('@odata.nextLink')
            
        except Exception as e:
            consecutive_errors += 1
            result_queue.put(("worker_error", f"Worker {worker_id} error: {e}"))
            
            # Progressive backoff based on error count
            if consecutive_errors <= 3:
                time.sleep(5)
            elif consecutive_errors <= 10:
                time.sleep(15)
            else:
                time.sleep(60)  # Long break for persistent errors
                consecutive_errors = 0  # Reset after long break
    
    result_queue.put(("worker_done", f"Worker {worker_id}: {files_copied} copied, {files_skipped} skipped, {files_already_exist} already existed, {folders_processed} folders"))

def copy_file_enhanced(auth, file_info, dest_file_path, folder_path, 
                      source_drive_id, dest_drive_id, result_queue, worker_id):
    """Enhanced file copy with better error handling"""
    try:
        file_size = file_info.get('size', 0)
        
        # Copy file using Graph API
        copy_url = f"https://graph.microsoft.com/v1.0/drives/{source_drive_id}/items/{file_info['id']}/copy"
        
        # Get destination parent folder ID
        if folder_path:
            parent_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{folder_path}"
            parent_response = auth.make_graph_request(parent_url)
            if not parent_response or parent_response.status_code != 200:
                result_queue.put(("file_error", f"Worker {worker_id}: Failed to get parent folder for {dest_file_path}"))
                return False
            parent_id = parent_response.json()['id']
        else:
            root_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root")
            if not root_response or root_response.status_code != 200:
                result_queue.put(("file_error", f"Worker {worker_id}: Failed to get root folder"))
                return False
            parent_id = root_response.json()['id']
        
        copy_data = {
            "parentReference": {"driveId": dest_drive_id, "id": parent_id},
            "name": file_info['name']
        }
        
        # Progressive timeout based on file size
        if file_size > 500 * 1024 * 1024:  # 500MB+
            timeout = 600
        elif file_size > 100 * 1024 * 1024:  # 100MB+
            timeout = 300
        elif file_size > 10 * 1024 * 1024:   # 10MB+
            timeout = 120
        else:
            timeout = 60
        
        response = auth.make_graph_request(copy_url, method="POST", data=copy_data, timeout=timeout)
        
        if response and response.status_code in [200, 201, 202]:
            result_queue.put(("file_copied", f"Worker {worker_id}: {dest_file_path}"))
            return True
        else:
            error_msg = f"HTTP {response.status_code}" if response else "No response"
            result_queue.put(("file_error", f"Worker {worker_id}: Failed to copy {dest_file_path}: {error_msg}"))
            return False
            
    except Exception as e:
        result_queue.put(("file_error", f"Worker {worker_id}: Error copying {dest_file_path}: {str(e)}"))
        return False

def folder_coordinator_process(folder_create_queue, result_queue, stop_event):
    """Enhanced folder coordinator with better error handling"""
    auth = SharePointAuth()
    
    dest_drive_response = auth.make_graph_request(f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive")
    if not dest_drive_response:
        result_queue.put(("coordinator_error", "Failed to get destination drive ID"))
        return
    
    dest_drive_id = dest_drive_response.json()["id"]
    created_folders = set()
    
    while not stop_event.is_set():
        try:
            folder_task = folder_create_queue.get(timeout=5)
            folder_path = folder_task.folder_path
            
            if folder_path in created_folders:
                continue
                
            # Create folder if it doesn't exist
            folder_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{folder_path}"
            response = auth.make_graph_request(folder_url)
            
            if response and response.status_code == 200:
                created_folders.add(folder_path)
                continue
            
            # Folder doesn't exist, create it
            parent_path = "/".join(folder_path.split("/")[:-1]) if "/" in folder_path else ""
            folder_name = folder_path.split("/")[-1]
            
            if parent_path:
                parent_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root:/{parent_path}:/children"
            else:
                parent_url = f"https://graph.microsoft.com/v1.0/drives/{dest_drive_id}/root/children"
            
            create_data = {
                "name": folder_name,
                "folder": {},
                "@microsoft.graph.conflictBehavior": "rename"
            }
            
            create_response = auth.make_graph_request(parent_url, method="POST", data=create_data)
            
            if create_response and create_response.status_code in [200, 201]:
                created_folders.add(folder_path)
                result_queue.put(("folder_created", f"Created folder: {folder_path}"))
            
        except Exception as e:
            if "Empty" not in str(e):  # Ignore empty queue timeouts
                result_queue.put(("coordinator_error", f"Folder coordinator error: {e}"))
                time.sleep(1)

class EnhancedLEDSnapshotCopier:
    """Enhanced LED Snapshot Copier with improved logging and resilience"""
    
    def __init__(self):
        self.setup_logging()
        
        # Use Manager for thread-safe collections
        manager = Manager()
        self.folder_work_queue = Queue()
        self.folder_create_queue = Queue()
        self.result_queue = Queue()
        self.stop_event = mp.Event()
        
        # Enhanced inventory management
        self.inventory_manager = EnhancedInventoryManager(
            'destination_inventory_updated.json',
            'failed_files_to_copy_manually.txt'
        )
        
        # Progress tracking
        self.files_copied = 0
        self.files_skipped = 0
        self.files_already_exist = 0
        self.errors = []
        self.start_time = time.time()
        
    def setup_logging(self):
        """Setup enhanced logging"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        log_filename = f'led_enhanced_copier_{timestamp}.log'
        
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_filename),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        self.logger.info("🚀 Enhanced LED Snapshot Copier initialized")
    
    def start_copying(self):
        """Start enhanced copying process"""
        print("🚀 Starting Enhanced LED Snapshot Copier...")
        print(f"👥 Workers: {NUM_WORKERS}")
        print(f"📦 Batch size: {BATCH_SIZE}")
        print(f"📋 Files in inventory: {len(self.inventory_manager.inventory_cache)}")
        print(f"❌ Failed files to skip: {len(self.inventory_manager.failed_files_cache)}")
        
        # Seed the work queue with root folder
        self.folder_work_queue.put(FolderTask("", 0))
        
        # Start folder coordinator
        folder_coordinator = Process(
            target=folder_coordinator_process,
            args=(self.folder_create_queue, self.result_queue, self.stop_event)
        )
        folder_coordinator.start()
        
        # Start enhanced workers
        workers = []
        for i in range(NUM_WORKERS):
            worker = Process(
                target=enhanced_discover_and_copy_worker,
                args=(i+1, self.folder_work_queue, self.folder_create_queue, 
                     self.result_queue, self.inventory_manager, self.stop_event)
            )
            worker.start()
            workers.append(worker)
        
        # Enhanced signal handling
        def signal_handler(sig, frame):
            print("\n🛑 Shutdown requested...")
            self.stop_event.set()
        
        signal.signal(signal.SIGINT, signal_handler)
        signal.signal(signal.SIGTERM, signal_handler)
        
        # Enhanced progress monitoring
        last_report = time.time()
        last_inventory_flush = time.time()
        
        while not self.stop_event.is_set():
            try:
                result_type, message = self.result_queue.get(timeout=5)
                
                if result_type == "file_copied":
                    self.files_copied += 1
                    if ": " in message:
                        file_path = message.split(": ", 1)[1]
                        self.logger.info(f"📄 COPIED: {file_path}")
                
                elif result_type == "file_already_exists":
                    self.files_already_exist += 1
                    if ": " in message:
                        file_path = message.split(": ", 1)[1]
                        self.logger.info(f"✅ ALREADY EXISTS: {file_path}")
                
                elif result_type == "file_error":
                    self.errors.append(message)
                    if ": " in message:
                        parts = message.split(": ", 1)
                        if len(parts) >= 2:
                            self.logger.error(f"❌ FAILED: {parts[1]}")
                
                elif result_type == "worker_error":
                    self.logger.warning(f"⚠️ WORKER ERROR: {message}")
                
                elif result_type == "worker_warning":
                    self.logger.warning(f"⚠️ WORKER WARNING: {message}")
                
                elif result_type == "folder_created":
                    self.logger.info(f"📁 FOLDER CREATED: {message}")
                
                # Flush inventory updates periodically
                current_time = time.time()
                if current_time - last_inventory_flush > 30:  # Every 30 seconds
                    updates_written = self.inventory_manager.flush_updates()
                    if updates_written > 0:
                        self.logger.info(f"💾 Flushed {updates_written} inventory updates")
                    last_inventory_flush = current_time
                
                # Enhanced progress reporting
                if current_time - last_report > 60:  # Every minute
                    runtime = current_time - self.start_time
                    rate = (self.files_copied + self.files_already_exist) / (runtime / 60) if runtime > 0 else 0
                    total_processed = self.files_copied + self.files_already_exist + len(self.errors)
                    
                    print(f"📊 Progress: {self.files_copied} copied | {self.files_already_exist} already exist | Rate: {rate:.1f} files/min | Runtime: {runtime/3600:.1f}h | Errors: {len(self.errors)}")
                    self.logger.info(f"📊 Progress: {self.files_copied} copied | {self.files_already_exist} already existed | {len(self.errors)} errors | Rate: {rate:.1f} files/min | Runtime: {runtime/3600:.1f}h")
                    last_report = current_time
                
            except Exception as e:
                if "Empty" not in str(e):
                    self.logger.error(f"Monitor error: {e}")
        
        # Final cleanup
        print("🏁 Shutting down...")
        
        # Wait for workers to finish
        for worker in workers:
            worker.join(timeout=30)
            if worker.is_alive():
                worker.terminate()
        
        folder_coordinator.join(timeout=10)
        if folder_coordinator.is_alive():
            folder_coordinator.terminate()
        
        # Final inventory flush
        final_updates = self.inventory_manager.flush_updates()
        if final_updates > 0:
            self.logger.info(f"💾 Final flush: {final_updates} inventory updates")
        
        runtime = time.time() - self.start_time
        print(f"\n🏁 Enhanced copying completed!")
        print(f"📊 Final Stats:")
        print(f"   - Files copied: {self.files_copied}")
        print(f"   - Files already existed: {self.files_already_exist}")
        print(f"   - Errors: {len(self.errors)}")
        print(f"   - Runtime: {runtime/3600:.1f} hours")
        print(f"   - Average rate: {(self.files_copied + self.files_already_exist) / (runtime / 60):.1f} files/min")

def main():
    """Main execution function"""
    import argparse
    
    parser = argparse.ArgumentParser(description='Enhanced LED Snapshot Copier')
    parser.add_argument('--auto-confirm', action='store_true', help='Skip confirmation prompt')
    args = parser.parse_args()
    
    print("🔧 Enhanced LED Snapshot Copier - Production Mode")
    print("=" * 60)
    print("🎯 Key Enhancements:")
    print("   ✅ Real-time inventory updates")
    print("   ✅ Pre-filtering against inventory and failed files")
    print("   ✅ Enhanced worker error recovery")
    print("   ✅ Intelligent SharePoint API rate limiting")
    print("   ✅ Accurate progress tracking")
    print("=" * 60)
    
    if not args.auto_confirm:
        confirmation = input("\n🚀 Start enhanced copying? (y/N): ")
        if confirmation.lower() != 'y':
            print("❌ Cancelled")
            return
    
    try:
        copier = EnhancedLEDSnapshotCopier()
        copier.start_copying()
    except KeyboardInterrupt:
        print("\n🛑 Interrupted by user")
    except Exception as e:
        print(f"❌ Fatal error: {e}")

if __name__ == "__main__":
    main()