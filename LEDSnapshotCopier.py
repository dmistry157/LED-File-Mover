#!/usr/bin/env python3
"""
LED Snapshot Copier - Creates exact 1:1 backup of source SharePoint structure
This tool maintains the EXACT source folder structure for failsafe backup purposes
Unlike LEDFileCopier_Enhanced which reorganizes into departments, this preserves everything as-is
"""

from dotenv import load_dotenv
import os
import requests
import time
import json
import logging
from datetime import datetime, timedelta
from msal import ConfidentialClientApplication
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

load_dotenv()

TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

# SharePoint sites - PRODUCTION CONFIGURATION FOR SNAPSHOT BACKUP
SOURCE_SITE = "ledconnection2015.sharepoint.com"
SOURCE_SITE_PATH = "/sites/Documents"  # PRODUCTION Documents site
SOURCE_FOLDER = ""  # Base level - copy everything

# DESTINATION: Snapshot backup site
DEST_SITE = "ledconnection2015.sharepoint.com"
DEST_SITE_PATH = "/sites/Documents-Snapshot-20250806"  # Snapshot backup site
DEST_FOLDER = ""  # Base level - maintain exact structure

class LEDSnapshotCopier:
    def __init__(self):
        """Initialize snapshot copier with exact structure preservation"""
        self.access_token = None
        self.token_expires_at = 0
        self.source_drive_id = None
        self.dest_drive_id = None
        
        # No archive detection - copy everything
        
        # Tracking
        self.files_copied = 0
        self.files_skipped = 0  # Already exist
        self.files_failed = 0  # Failed to copy
        self.folders_created = 0
        self.folders_processed = 0
        self.total_files_found = 0  # Total files discovered in source
        self.total_folders_found = 0  # Total folders discovered in source
        self.errors = []
        self.large_file_errors = []  # Files that failed due to size/timeout
        
        # Detailed tracking for verification
        self.file_details = []  # List of all files processed
        self.folder_details = []  # List of all folders processed
        
        # Progress tracking
        self.start_time = time.time()
        
        # Thread safety
        self.stats_lock = threading.Lock()
        self.errors_lock = threading.Lock()
        self.details_lock = threading.Lock()
        
        # Caching
        self.existing_folders_cache = set()
        self.processed_files_cache = set()
        
        # Logging
        log_filename = f"led_snapshot_copier_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler(log_filename),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        print("📸 LED Snapshot Copier - Exact Structure Backup")
        print("=" * 60)
        print(f"📂 Source: {SOURCE_SITE}{SOURCE_SITE_PATH}/{SOURCE_FOLDER}")
        print(f"📁 Destination: {DEST_SITE}{DEST_SITE_PATH}/{DEST_FOLDER}")
        print("🗃️ Mode: Copy ALL files (no archive detection)")
        print(f"📝 Log file: {log_filename}")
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

    def make_graph_request(self, url, method="GET", data=None, timeout=30):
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
                    self.logger.warning(f"Rate limited, waiting {retry_after} seconds...")
                    time.sleep(retry_after)
                    continue
                
                return response
                
            except Exception as e:
                if attempt < 2:
                    time.sleep(2 ** attempt)
                    continue
                self.logger.error(f"Request failed after 3 attempts: {e}")
                return None

    def initialize_drives(self):
        """Initialize source and destination drive IDs"""
        try:
            # Get source drive ID
            source_url = f"https://graph.microsoft.com/v1.0/sites/{SOURCE_SITE}:{SOURCE_SITE_PATH}:/drive"
            response = self.make_graph_request(source_url)
            if response and response.status_code == 200:
                self.source_drive_id = response.json()["id"]
                self.logger.info(f"✅ Source drive initialized: {self.source_drive_id}")
            else:
                raise Exception("Failed to get source drive ID")
            
            # Get destination drive ID
            dest_url = f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive"
            response = self.make_graph_request(dest_url)
            if response and response.status_code == 200:
                self.dest_drive_id = response.json()["id"]
                self.logger.info(f"✅ Destination drive initialized: {self.dest_drive_id}")
            else:
                raise Exception("Failed to get destination drive ID")
            
            return True
            
        except Exception as e:
            self.logger.error(f"Failed to initialize drives: {e}")
            return False

    def ensure_folder_exists(self, folder_path):
        """Ensure folder path exists in destination, maintaining exact structure"""
        # Handle root level (empty path) - always exists
        if not folder_path or folder_path.strip() == "":
            return True
            
        # Clean folder path
        folder_path = folder_path.strip('/')
        if not folder_path:
            return True
            
        if folder_path in self.existing_folders_cache:
            return True
        
        # Check if folder already exists
        check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{folder_path}"
        response = self.make_graph_request(check_url)
        
        if response and response.status_code == 200:
            self.existing_folders_cache.add(folder_path)
            return True
        
        # Create folder path (create parent folders if needed)
        path_parts = [part for part in folder_path.split('/') if part.strip()]
        if not path_parts:
            return True
            
        current_path = ""
        
        for part in path_parts:
            parent_path = current_path
            current_path = f"{current_path}/{part}" if current_path else part
            
            if current_path in self.existing_folders_cache:
                continue
            
            # Check if this level exists
            check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{current_path}"
            response = self.make_graph_request(check_url)
            
            if response and response.status_code == 200:
                self.existing_folders_cache.add(current_path)
                continue
            
            # Create this folder level
            if parent_path:
                create_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{parent_path}:/children"
            else:
                create_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root/children"
            
            folder_data = {
                "name": part,
                "folder": {}
            }
            
            response = self.make_graph_request(create_url, method="POST", data=folder_data)
            
            if response and response.status_code == 201:
                self.existing_folders_cache.add(current_path)
                with self.stats_lock:
                    self.folders_created += 1
                self.logger.info(f"📁 Created folder: {current_path}")
            else:
                self.logger.error(f"Failed to create folder: {current_path}")
                return False
        
        return True

    def is_large_file_error(self, error_msg, file_size=0):
        """Check if error is related to file size or timeout"""
        error_lower = error_msg.lower()
        # Check for timeout/size related errors
        is_size_error = any(keyword in error_lower for keyword in [
            'timeout', 'size', 'large', 'too big', 'payload', 'request entity', 
            'content length', '413', '408', '504', 'gateway timeout', 'timed out'
        ])
        # Also consider files over 100MB that fail as potentially large file errors
        is_large_file = file_size > 100 * 1024 * 1024  # 100MB threshold
        return is_size_error or is_large_file

    def file_exists_in_destination(self, dest_file_path):
        """Check if file already exists in destination"""
        if dest_file_path in self.processed_files_cache:
            return True
        
        # Clean file path
        dest_file_path = dest_file_path.strip('/')
        if not dest_file_path:
            return False
            
        check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{dest_file_path}"
        response = self.make_graph_request(check_url)
        
        if response and response.status_code == 200:
            self.processed_files_cache.add(dest_file_path)
            return True
        
        return False

    def copy_file(self, file_info, dest_folder_path, source_folder_path):
        """Copy a single file maintaining exact structure"""
        try:
            file_name = file_info['name']
            # Handle root level paths properly
            if source_folder_path:
                source_file_path = f"{source_folder_path}/{file_name}"
            else:
                source_file_path = file_name
                
            if dest_folder_path:
                dest_file_path = f"{dest_folder_path}/{file_name}"
            else:
                dest_file_path = file_name
            file_size = file_info.get('size', 0)
            last_modified = file_info.get('lastModifiedDateTime', '')
            
            # Record file details for verification
            file_detail = {
                'name': file_name,
                'source_path': source_file_path,
                'dest_path': dest_file_path,
                'size': file_size,
                'last_modified': last_modified,
                'status': 'pending'
            }
            
            # Check if already exists
            if self.file_exists_in_destination(dest_file_path):
                file_detail['status'] = 'skipped_exists'
                with self.stats_lock:
                    self.files_skipped += 1
                with self.details_lock:
                    self.file_details.append(file_detail)
                self.logger.debug(f"⏭️  Skipped (exists): {dest_file_path}")
                return True
            
            # Ensure destination folder exists
            if not self.ensure_folder_exists(dest_folder_path):
                raise Exception(f"Failed to create destination folder: {dest_folder_path}")
            
            # Copy file using Graph API with longer timeout for large files
            source_file_id = file_info['id']
            copy_url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/items/{source_file_id}/copy"
            
            # Find parent folder ID for destination
            if dest_folder_path:
                parent_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{dest_folder_path}"
                parent_response = self.make_graph_request(parent_url)
                
                if not parent_response or parent_response.status_code != 200:
                    raise Exception(f"Failed to get destination parent folder: {dest_folder_path}")
                
                parent_id = parent_response.json()['id']
            else:
                # For root level, get the root folder ID
                root_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root"
                root_response = self.make_graph_request(root_url)
                
                if not root_response or root_response.status_code != 200:
                    raise Exception("Failed to get destination root folder")
                
                parent_id = root_response.json()['id']
            
            copy_data = {
                "parentReference": {
                    "driveId": self.dest_drive_id,
                    "id": parent_id
                },
                "name": file_name
            }
            
            # Use longer timeout for large files (>100MB)
            timeout = 300 if file_size > 100 * 1024 * 1024 else 60
            response = self.make_graph_request(copy_url, method="POST", data=copy_data, timeout=timeout)
            
            if response and response.status_code == 202:
                # Copy operation started successfully
                self.processed_files_cache.add(dest_file_path)
                file_detail['status'] = 'copied_success'
                
                with self.stats_lock:
                    self.files_copied += 1
                
                with self.details_lock:
                    self.file_details.append(file_detail)
                
                self.logger.info(f"📄 COPIED: {dest_file_path}")
                return True
            else:
                error_msg = f"Status {response.status_code}: {response.text if response else 'No response'}"
                file_detail['status'] = 'copy_failed'
                file_detail['error'] = error_msg
                with self.details_lock:
                    self.file_details.append(file_detail)
                raise Exception(f"Copy failed with {error_msg}")
                
        except Exception as e:
            error_msg = f"Failed to copy {file_info.get('name', 'unknown')}: {e}"
            file_detail['status'] = 'copy_error'
            file_detail['error'] = str(e)
            
            # Check if this is a large file error for separate tracking
            if self.is_large_file_error(str(e), file_size):
                large_file_error = {
                    'file_name': file_name,
                    'file_size_mb': file_size / (1024 * 1024),
                    'source_path': source_file_path,
                    'dest_path': dest_file_path,
                    'error': str(e),
                    'timestamp': datetime.now().isoformat()
                }
                with self.errors_lock:
                    self.large_file_errors.append(large_file_error)
                self.logger.warning(f"🔶 LARGE FILE ERROR: {file_name} ({file_size / (1024 * 1024):.1f}MB) - {e}")
            
            with self.details_lock:
                self.file_details.append(file_detail)
            with self.errors_lock:
                self.errors.append(error_msg)
                self.files_failed += 1
            self.logger.error(error_msg)
            return False

    def get_folder_contents(self, folder_path):
        """Get all files and subfolders in a folder"""
        files = []
        subfolders = []
        
        if folder_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root:/{folder_path}:/children?$top=1000"
        else:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root/children?$top=1000"
        
        while url:
            response = self.make_graph_request(url)
            
            if not response or response.status_code != 200:
                self.logger.error(f"Failed to get folder contents: {folder_path}")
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

    def copy_folder_recursive(self, source_folder_path, dest_folder_path):
        """Recursively copy folder maintaining exact structure"""
        try:
            self.logger.info(f"📁 Processing: {source_folder_path}")
            
            # Record folder details for verification
            folder_detail = {
                'name': source_folder_path.split('/')[-1],
                'source_path': source_folder_path,
                'dest_path': dest_folder_path,
                'files_found': 0,
                'subfolders_found': 0,
                'status': 'processed'
            }
            
            # Get folder contents
            files, subfolders = self.get_folder_contents(source_folder_path)
            
            # Update counts
            folder_detail['files_found'] = len(files)
            folder_detail['subfolders_found'] = len(subfolders)
            
            with self.stats_lock:
                self.total_files_found += len(files)
                self.total_folders_found += len(subfolders)
                self.folders_processed += 1
            
            if files:
                # Ensure destination folder exists
                self.ensure_folder_exists(dest_folder_path)
                
                # Copy all files in this folder
                success_count = 0
                for file_info in files:
                    if self.copy_file(file_info, dest_folder_path, source_folder_path):
                        success_count += 1
                
                self.logger.info(f"✅ Copied {success_count}/{len(files)} files from {source_folder_path}")
            
            with self.details_lock:
                self.folder_details.append(folder_detail)
            
            # Recursively process subfolders
            for subfolder in subfolders:
                subfolder_name = subfolder['name']
                # Handle root level paths properly
                if source_folder_path:
                    new_source_path = f"{source_folder_path}/{subfolder_name}"
                else:
                    new_source_path = subfolder_name
                    
                if dest_folder_path:
                    new_dest_path = f"{dest_folder_path}/{subfolder_name}"
                else:
                    new_dest_path = subfolder_name
                
                # Recursive call to maintain exact structure
                self.copy_folder_recursive(new_source_path, new_dest_path)
                
        except Exception as e:
            error_msg = f"Error processing folder {source_folder_path}: {e}"
            folder_detail['status'] = 'error'
            folder_detail['error'] = str(e)
            with self.details_lock:
                self.folder_details.append(folder_detail)
            with self.errors_lock:
                self.errors.append(error_msg)
            self.logger.error(error_msg)

    def create_snapshot_backup(self):
        """Create complete snapshot backup of source SharePoint"""
        self.logger.info("🚀 Starting LED Snapshot Backup")
        
        if not self.initialize_drives():
            self.logger.error("Failed to initialize drives")
            return False
        
        try:
            # Start recursive copy from root folder
            self.copy_folder_recursive(SOURCE_FOLDER, DEST_FOLDER)
            
            # Generate completion report
            end_time = time.time()
            duration = end_time - self.start_time
            
            print("\n" + "=" * 70)
            print("📸 LED SNAPSHOT BACKUP COMPLETED")
            print("=" * 70)
            print(f"📊 VERIFICATION COUNTS:")
            print(f"   📁 Total folders processed: {self.folders_processed:,}")
            print(f"   📁 Total folders found in source: {self.total_folders_found:,}")
            print(f"   📁 Folders created in destination: {self.folders_created:,}")
            print(f"   📄 Total files found in source: {self.total_files_found:,}")
            print(f"   📄 Files copied: {self.files_copied:,}")
            print(f"   📄 Files skipped (existed): {self.files_skipped:,}")
            print(f"   ❌ Files failed: {self.files_failed:,}")
            print(f"   🔶 Large file errors: {len(self.large_file_errors):,}")
            print(f"   ❌ Errors: {len(self.errors):,}")
            print(f"⏱️  Duration: {duration/3600:.1f} hours")
            
            # Calculate verification metrics
            total_files_processed = self.files_copied + self.files_skipped
            files_match = total_files_processed == self.total_files_found
            
            print(f"\n🔍 VERIFICATION STATUS:")
            print(f"   Files processed: {total_files_processed:,}")
            print(f"   Files expected: {self.total_files_found:,}")
            print(f"   Match status: {'✅ MATCH' if files_match else '❌ MISMATCH'}")
            
            if not files_match:
                missing = self.total_files_found - total_files_processed
                print(f"   Missing files: {missing:,}")
                print("   ⚠️  Check errors and log file for missing files")
            
            if self.large_file_errors:
                print(f"\n🔶 LARGE FILE ERRORS ({len(self.large_file_errors)}):")
                print("   (These files need manual copying due to size/timeout)")
                for lf_error in self.large_file_errors[:5]:  # Show first 5 large file errors
                    print(f"   • {lf_error['file_name']} ({lf_error['file_size_mb']:.1f}MB)")
                if len(self.large_file_errors) > 5:
                    print(f"   • ... and {len(self.large_file_errors) - 5} more large files")
            
            if self.errors:
                print(f"\n❌ OTHER ERRORS ({len(self.errors)}):")
                for error in self.errors[:10]:  # Show first 10 errors
                    print(f"   • {error}")
                if len(self.errors) > 10:
                    print(f"   • ... and {len(self.errors) - 10} more errors")
            
            # Calculate file type breakdown
            file_types = {}
            for file_detail in self.file_details:
                ext = os.path.splitext(file_detail['name'])[1].lower()
                if not ext:
                    ext = '[no extension]'
                file_types[ext] = file_types.get(ext, 0) + 1
            
            # Top file types
            top_file_types = sorted(file_types.items(), key=lambda x: x[1], reverse=True)[:10]
            
            # Save detailed results
            results = {
                "snapshot_timestamp": datetime.now().isoformat(),
                "source": f"{SOURCE_SITE}{SOURCE_SITE_PATH}/{SOURCE_FOLDER}",
                "destination": f"{DEST_SITE}{DEST_SITE_PATH}/{DEST_FOLDER}",
                "verification_summary": {
                    "total_files_found_in_source": self.total_files_found,
                    "total_folders_found_in_source": self.total_folders_found,
                    "files_copied": self.files_copied,
                    "files_skipped": self.files_skipped,
                    "files_processed_total": total_files_processed,
                    "folders_created": self.folders_created,
                    "folders_processed": self.folders_processed,
                    "verification_passed": files_match,
                    "missing_files": self.total_files_found - total_files_processed if not files_match else 0
                },
                "stats": {
                    "files_copied": self.files_copied,
                    "files_skipped": self.files_skipped,
                    "files_failed": self.files_failed,
                    "large_file_errors": len(self.large_file_errors),
                    "folders_created": self.folders_created,
                    "folders_processed": self.folders_processed,
                    "errors": len(self.errors)
                },
                "file_type_breakdown": dict(top_file_types),
                "duration_hours": duration / 3600,
                "errors": self.errors,
                "large_file_errors": self.large_file_errors,  # Full list for manual handling
                "detailed_folder_info": self.folder_details[:100],  # First 100 folders for sample
                "detailed_file_info_sample": self.file_details[:50]  # First 50 files for sample
            }
            
            result_file = f"LED_Snapshot_Backup_Results_{datetime.now().strftime('%Y%m%d_%H%M%S')}.json"
            with open(result_file, 'w') as f:
                json.dump(results, f, indent=2)
            
            print(f"💾 Detailed results saved: {result_file}")
            
            return len(self.errors) == 0
            
        except Exception as e:
            self.logger.error(f"Snapshot backup failed: {e}")
            return False

def main():
    print("📸 LED Snapshot Copier - Exact Structure Backup")
    print("=" * 70)
    print("🎯 Purpose: Create failsafe backup maintaining exact source structure")
    print("📂 Unlike LEDFileCopier_Enhanced, this preserves original folder hierarchy")
    print("🔄 Useful for pre-migration backup and rollback scenarios")
    print("=" * 70)
    
    # Confirm destination before starting
    print(f"\n📍 DESTINATION CONFIRMATION:")
    print(f"   Target Site: {DEST_SITE}{DEST_SITE_PATH}")
    print(f"   Target Folder: {DEST_FOLDER}")
    print(f"   Source: {SOURCE_SITE}{SOURCE_SITE_PATH}/{SOURCE_FOLDER}")
    
    # Auto-confirm for background execution
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == '--auto-confirm':
        print("✅ Auto-confirmed for background execution")
    else:
        confirm = input(f"\n⚠️  This will copy ALL files to the destination. Continue? (y/N): ")
        if confirm.lower() != 'y':
            print("❌ Snapshot backup cancelled")
            return
    
    # Create snapshot copier and run backup
    copier = LEDSnapshotCopier()
    success = copier.create_snapshot_backup()
    
    if success:
        print("\n✅ Snapshot backup completed successfully!")
        print("🛡️  Your source SharePoint structure has been preserved as backup")
    else:
        print("\n❌ Snapshot backup completed with errors")
        print("📋 Check the log file for detailed error information")

if __name__ == "__main__":
    main()