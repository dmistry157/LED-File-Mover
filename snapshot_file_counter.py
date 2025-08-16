#!/usr/bin/env python3
"""
Fast Multi-threaded SharePoint File Counter
Counts all files in sites/Documents-Snapshot-20250806 using multiple workers
"""

from dotenv import load_dotenv
import os
import requests
import json
import time
from datetime import datetime
from msal import ConfidentialClientApplication
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading
from collections import defaultdict

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

# Target SharePoint site
TARGET_SITE = "ledconnection2015.sharepoint.com"
TARGET_SITE_PATH = "/sites/Documents-Snapshot-20250806"

class FastSnapshotFileCounter:
    def __init__(self):
        self.access_token = None
        self.token_expires_at = 0
        self.drive_id = None
        
        # Thread-safe counters
        self.file_count = 0
        self.folder_count = 0
        self.processed_folders = 0
        self.total_size = 0
        
        # Thread safety
        self.count_lock = threading.Lock()
        self.folder_queue_lock = threading.Lock()
        
        # Folder processing queue
        self.folders_to_process = []
        self.processed_folder_paths = set()
        
        # File type breakdown
        self.file_types = defaultdict(int)
        
        # Timing
        self.start_time = time.time()
        
        print(f"🚀 Fast SharePoint File Counter")
        print(f"📂 Target: {TARGET_SITE}{TARGET_SITE_PATH}")
        print(f"🧵 Multi-threaded processing")
        print("=" * 60)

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

    def make_graph_request(self, url, timeout=30):
        """Make Graph API request with retry logic"""
        headers = {
            'Authorization': f'Bearer {self.get_access_token()}',
            'Content-Type': 'application/json'
        }
        
        for attempt in range(3):
            try:
                response = requests.get(url, headers=headers, timeout=timeout)
                
                if response.status_code == 429:  # Rate limited
                    retry_after = int(response.headers.get('Retry-After', 30))
                    print(f"⏳ Rate limited, waiting {retry_after}s...")
                    time.sleep(retry_after)
                    continue
                
                return response
                
            except Exception as e:
                if attempt < 2:
                    time.sleep(2 ** attempt)
                    continue
                print(f"❌ Request failed after 3 attempts: {e}")
                return None

    def initialize_drive(self):
        """Initialize target drive ID"""
        try:
            url = f"https://graph.microsoft.com/v1.0/sites/{TARGET_SITE}:{TARGET_SITE_PATH}:/drive"
            response = self.make_graph_request(url)
            
            if response and response.status_code == 200:
                self.drive_id = response.json()["id"]
                print(f"✅ Drive initialized: {self.drive_id}")
                return True
            else:
                print(f"❌ Failed to get drive ID: {response.status_code if response else 'No response'}")
                return False
                
        except Exception as e:
            print(f"❌ Error initializing drive: {e}")
            return False

    def get_folder_contents(self, folder_path=""):
        """Get files and subfolders in a specific folder"""
        files = []
        subfolders = []
        
        if folder_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.drive_id}/root:/{folder_path}:/children?$top=1000"
        else:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.drive_id}/root/children?$top=1000"
        
        while url:
            response = self.make_graph_request(url)
            
            if not response or response.status_code != 200:
                print(f"❌ Failed to get contents: {folder_path}")
                break
            
            data = response.json()
            items = data.get('value', [])
            
            for item in items:
                if 'file' in item:
                    files.append(item)
                elif 'folder' in item:
                    subfolders.append(item)
            
            url = data.get('@odata.nextLink')
        
        return files, subfolders

    def process_folder_worker(self, worker_id):
        """Worker function to process folders from queue"""
        processed_this_worker = 0
        
        while True:
            # Get next folder to process
            with self.folder_queue_lock:
                if not self.folders_to_process:
                    break
                
                folder_path = self.folders_to_process.pop(0)
                if folder_path in self.processed_folder_paths:
                    continue
                
                self.processed_folder_paths.add(folder_path)
            
            try:
                # Get folder contents
                files, subfolders = self.get_folder_contents(folder_path)
                
                # Count files and calculate sizes
                folder_file_count = len(files)
                folder_size = 0
                folder_types = defaultdict(int)
                
                for file_info in files:
                    folder_size += file_info.get('size', 0)
                    ext = os.path.splitext(file_info['name'])[1].lower()
                    if not ext:
                        ext = '[no extension]'
                    folder_types[ext] += 1
                
                # Update global counters (thread-safe)
                with self.count_lock:
                    self.file_count += folder_file_count
                    self.folder_count += len(subfolders)
                    self.processed_folders += 1
                    self.total_size += folder_size
                    
                    # Update file type counts
                    for ext, count in folder_types.items():
                        self.file_types[ext] += count
                
                # Add subfolders to processing queue
                with self.folder_queue_lock:
                    for subfolder in subfolders:
                        subfolder_name = subfolder['name']
                        new_path = f"{folder_path}/{subfolder_name}" if folder_path else subfolder_name
                        if new_path not in self.processed_folder_paths:
                            self.folders_to_process.append(new_path)
                
                processed_this_worker += 1
                
                # Progress update
                if processed_this_worker % 10 == 0:
                    elapsed = time.time() - self.start_time
                    with self.count_lock:
                        print(f"🧵 Worker {worker_id}: {processed_this_worker} folders | "
                              f"Total: {self.file_count:,} files, {self.processed_folders:,} folders | "
                              f"{elapsed:.1f}s")
                
            except Exception as e:
                print(f"❌ Worker {worker_id} error processing {folder_path}: {e}")
        
        print(f"✅ Worker {worker_id} completed: {processed_this_worker} folders processed")

    def count_all_files(self, max_workers=8):
        """Count all files using multiple workers"""
        print(f"🧵 Starting with {max_workers} workers...")
        
        # Initialize with root folder
        self.folders_to_process = [""]  # Root folder
        
        # Start worker threads
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            # Submit worker tasks
            futures = []
            for worker_id in range(max_workers):
                future = executor.submit(self.process_folder_worker, worker_id)
                futures.append(future)
            
            # Wait for all workers to complete
            for future in as_completed(futures):
                try:
                    future.result()
                except Exception as e:
                    print(f"❌ Worker error: {e}")
        
        return self.file_count, self.folder_count

    def save_results(self):
        """Save detailed results to JSON"""
        end_time = time.time()
        duration = end_time - self.start_time
        
        # Top file types
        top_file_types = sorted(self.file_types.items(), key=lambda x: x[1], reverse=True)[:20]
        
        results = {
            "scan_timestamp": datetime.now().isoformat(),
            "target_site": f"{TARGET_SITE}{TARGET_SITE_PATH}",
            "summary": {
                "total_files": self.file_count,
                "total_folders": self.folder_count,
                "total_size_bytes": self.total_size,
                "total_size_gb": self.total_size / (1024**3),
                "scan_duration_seconds": duration,
                "scan_duration_minutes": duration / 60
            },
            "top_file_types": dict(top_file_types),
            "all_file_types": dict(self.file_types)
        }
        
        result_file = f"Snapshot_File_Count_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
        with open(result_file, 'w') as f:
            json.dump(results, f, indent=2)
        
        return result_file, results

def main():
    counter = FastSnapshotFileCounter()
    
    # Initialize
    if not counter.initialize_drive():
        print("❌ Failed to initialize drive")
        return
    
    print("🚀 Starting file count...")
    start_time = time.time()
    
    try:
        # Count files with multiple workers
        file_count, folder_count = counter.count_all_files(max_workers=6)
        
        end_time = time.time()
        duration = end_time - start_time
        
        print("\n" + "=" * 60)
        print("📊 SNAPSHOT FILE COUNT COMPLETED")
        print("=" * 60)
        print(f"📂 Target: {TARGET_SITE}{TARGET_SITE_PATH}")
        print(f"📄 Total Files: {file_count:,}")
        print(f"📁 Total Folders: {folder_count:,}")
        print(f"💾 Total Size: {counter.total_size / (1024**3):.2f} GB")
        print(f"⏱️  Duration: {duration:.1f} seconds ({duration/60:.1f} minutes)")
        print(f"🚀 Speed: {file_count / duration:.1f} files/second")
        
        # Save detailed results
        result_file, results = counter.save_results()
        print(f"💾 Results saved: {result_file}")
        
        # Show top file types
        top_types = sorted(counter.file_types.items(), key=lambda x: x[1], reverse=True)[:10]
        if top_types:
            print(f"\n📋 Top File Types:")
            for ext, count in top_types:
                print(f"   {ext}: {count:,}")
        
    except KeyboardInterrupt:
        print("\n⏸️ Scan interrupted by user")
        # Still save partial results
        result_file, results = counter.save_results()
        print(f"💾 Partial results saved: {result_file}")
    except Exception as e:
        print(f"\n❌ Scan failed: {e}")

if __name__ == "__main__":
    main()