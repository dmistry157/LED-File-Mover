#!/usr/bin/env python3
"""
LED Migration Planner - Complete Migration Plan Generator
Generates comprehensive JSON plan of all files and folders for migration validation

Based on LEDFileMover.py logic but performs NO actual moves - only planning
- Same archive detection and folder mapping
- Same hierarchical processing logic
- Complete dry-run with detailed action plan
"""

from dotenv import load_dotenv
import os
import requests
import json
import logging
import time
from datetime import datetime, timedelta
from msal import ConfidentialClientApplication
import pandas as pd
from urllib.parse import quote
from concurrent.futures import ThreadPoolExecutor, as_completed
import threading

load_dotenv()

# Environment variables
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

# SharePoint sites - PRODUCTION DOCUMENTS FOLDER
SOURCE_SITE = "ledconnection2015.sharepoint.com"
SOURCE_SITE_PATH = "/sites/Documents"  # ⚠️ PRODUCTION DOCUMENTS FOLDER
SOURCE_FOLDER = "LED Main - 2019"  # Production Documents folder structure (directly at root)
DEST_SITE = "ledconnection2015.sharepoint.com"
DEST_SITE_PATH = "/sites/DhilenTestProjectPage"

class LEDMigrationPlanner:
    def __init__(self, mapping_file_path=None):
        """Initialize LED Migration Planner - DRY RUN ONLY"""
        self.mapping_file_path = mapping_file_path
        self.folder_mapping = {}
        self.access_token = None
        self.token_expires_at = 0
        
        # SharePoint drive IDs
        self.source_drive_id = None
        self.dest_drive_id = None
        
        # Archive detection (same as LEDFileMover)
        self.archive_threshold_days = 730  # 2 years
        self.archive_threshold_date = datetime.now() - timedelta(days=self.archive_threshold_days)
        
        # Migration plan storage with thread safety
        self.migration_actions = []
        self.migration_actions_lock = threading.Lock()
        self.plan_stats = {
            "total_actions": 0,
            "files_to_move": 0,
            "files_to_archive": 0,
            "folders_to_archive": 0,
            "folders_processed": 0,
            "total_file_size_bytes": 0,
            "move_file_size_bytes": 0,
            "archive_file_size_bytes": 0
        }
        self.plan_stats_lock = threading.Lock()
        
        # Performance settings for planning
        self.max_workers = 10  # Higher for read-only operations
        
        # Setup logging
        self.setup_logging()
        
        # Load folder mapping
        self.load_folder_mapping()
        
        self.logger.info(f"🗓️ MIGRATION PLANNER - Loaded {len(self.folder_mapping)} folder mappings")
    
    def setup_logging(self):
        """Setup logging for migration planner"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('led_migration_planner.log'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
    
    def load_folder_mapping(self):
        """Load folder mapping from Excel file - PRODUCTION MODE"""
        try:
            if not self.mapping_file_path:
                self.logger.warning("⚠️ No mapping file provided - will discover folders automatically")
                return
                
            df = pd.read_excel(self.mapping_file_path)
            for _, row in df.iterrows():
                source_folder = row['Current Folder (LED Main - 2019)'].strip()
                dest_folder = row['Destination'].strip()
                self.folder_mapping[source_folder] = dest_folder
                
            self.logger.info(f"📋 PRODUCTION MODE: Loaded {len(self.folder_mapping)} folder mappings from Excel")
        except Exception as e:
            self.logger.error(f"Error loading folder mapping: {e}")
            raise
    
    def get_access_token(self, force_refresh=False):
        """Get Microsoft Graph API access token"""
        current_time = time.time()
        
        if not force_refresh and self.access_token and current_time < self.token_expires_at - 300:
            return self.access_token
        
        try:
            authority = f"https://login.microsoftonline.com/{TENANT_ID}"
            app = ConfidentialClientApplication(
                CLIENT_ID,
                authority=authority,
                client_credential=CLIENT_SECRET
            )
            
            scopes = ["https://graph.microsoft.com/.default"]
            result = app.acquire_token_for_client(scopes=scopes)
            
            if "access_token" in result:
                self.access_token = result["access_token"]
                self.token_expires_at = current_time + result.get("expires_in", 3600)
                self.logger.info("✅ Access token obtained for planning")
                return self.access_token
            else:
                self.logger.error(f"Error getting token: {result}")
                return None
                
        except Exception as e:
            self.logger.error(f"Exception getting access token: {e}")
            return None
    
    def initialize_drives(self):
        """Initialize SharePoint drive IDs"""
        try:
            if not self.get_access_token():
                return False
            
            # Get source drive ID - Use correct URL format with colon
            source_url = f"https://graph.microsoft.com/v1.0/sites/{SOURCE_SITE}:{SOURCE_SITE_PATH}:/drive"
            response = self.make_graph_request(source_url)
            if response and response.status_code == 200:
                self.source_drive_id = response.json()["id"]
            else:
                self.logger.error(f"Failed to get source drive ID - Status: {response.status_code if response else 'No response'}")
                if response:
                    self.logger.error(f"Response: {response.text}")
                return False
            
            # Get destination drive ID - Use correct URL format with colon
            dest_url = f"https://graph.microsoft.com/v1.0/sites/{DEST_SITE}:{DEST_SITE_PATH}:/drive"
            response = self.make_graph_request(dest_url)
            if response and response.status_code == 200:
                self.dest_drive_id = response.json()["id"]
            else:
                self.logger.error("Failed to get destination drive ID")
                return False
            
            self.logger.info(f"✅ Drives initialized for planning - Source: {self.source_drive_id}")
            
            # PRODUCTION: Discover folders and create mappings if needed
            self.discover_and_create_production_mappings()
            return True
            
        except Exception as e:
            self.logger.error(f"Error initializing drives: {e}")
            return False
    
    def discover_and_create_production_mappings(self):
        """PRODUCTION: Discover folders in Documents and create mappings if Excel not available"""
        try:
            if len(self.folder_mapping) > 0:
                self.logger.info(f"✅ Using {len(self.folder_mapping)} Excel mappings - skipping discovery")
                return
                
            self.logger.info("🔍 Discovering folders in PRODUCTION Documents for mapping...")
            
            # Get immediate folders in the source
            immediate_files, immediate_folders = self.get_immediate_folder_contents(SOURCE_FOLDER)
            
            self.logger.info(f"📁 Found {len(immediate_folders)} top-level folders in Documents:")
            
            for folder_name in immediate_folders:
                # Create mapping: source folder -> LED/[folder_name] 
                dest_mapping = f"LED/{folder_name}"
                self.folder_mapping[folder_name] = dest_mapping
                self.logger.info(f"   📂 {folder_name} → {dest_mapping}")
            
            if not immediate_folders and not immediate_files:
                self.logger.warning("⚠️ No content found in Documents folder")
                return
            
            self.logger.info(f"✅ Created {len(self.folder_mapping)} discovered mappings")
            
        except Exception as e:
            self.logger.error(f"Error discovering production folders: {e}")
            raise
    
    def make_graph_request(self, url, method="GET", timeout=60):
        """Make Microsoft Graph API request - READ ONLY for planning"""
        self.logger.info(f"📡 API Request: {method} {url}")
        max_retries = 3
        
        for attempt in range(max_retries):
            try:
                headers = {
                    'Authorization': f'Bearer {self.access_token}',
                    'Content-Type': 'application/json'
                }
                
                if method == "GET":
                    response = requests.get(url, headers=headers, timeout=timeout)
                else:
                    self.logger.error(f"PLANNER ERROR: Attempted non-GET request: {method}")
                    return None
                
                if response.status_code == 429:  # Rate limited
                    retry_after = int(response.headers.get('Retry-After', 1))
                    self.logger.warning(f"Rate limited, waiting {retry_after} seconds")
                    time.sleep(retry_after)
                    continue
                elif response.status_code == 401:  # Token expired
                    self.logger.warning("Token expired, refreshing...")
                    if self.get_access_token(force_refresh=True):
                        headers['Authorization'] = f'Bearer {self.access_token}'
                        continue
                    else:
                        break
                else:
                    return response
                    
            except requests.exceptions.Timeout:
                self.logger.warning(f"Request timeout after {timeout}s, retrying... ({attempt+1}/{max_retries})")
                if attempt == max_retries - 1:
                    self.logger.error(f"Final timeout failure for: {url}")
                    return None
            except Exception as e:
                self.logger.error(f"Request error for {url}: {e}")
                if attempt == max_retries - 1:
                    return None
        
        return None
    
    def plan_all_mapped_folders(self):
        """Generate complete migration plan for all folders using ThreadPool"""
        self.logger.info(f"🗓️ Starting MIGRATION PLANNING with {self.max_workers} workers")
        self.logger.info(f"📁 Planning {len(self.folder_mapping)} folders")
        self.logger.info(f"🗃️ Archive threshold: Files older than {self.archive_threshold_date.strftime('%Y-%m-%d')}")
        
        # Use ThreadPoolExecutor for concurrent processing
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            # Submit all folder planning tasks
            future_to_folder = {}
            for source_folder, dest_folder in self.folder_mapping.items():
                future = executor.submit(self.plan_folder_with_archive_detection, source_folder, dest_folder)
                future_to_folder[future] = (source_folder, dest_folder)
            
            # Process completed tasks
            folders_completed = 0
            for future in as_completed(future_to_folder):
                source_folder, dest_folder = future_to_folder[future]
                folders_completed += 1
                
                try:
                    future.result()  # Get result to catch any exceptions
                    self.logger.info(f"✅ Completed planning {folders_completed}/{len(self.folder_mapping)}: {source_folder}")
                except Exception as e:
                    self.logger.error(f"❌ Error planning folder {source_folder}: {e}")
        
        # Generate final plan summary
        self.plan_stats["total_actions"] = len(self.migration_actions)
        
        self.logger.info(f"🏁 MIGRATION PLANNING COMPLETED")
        self.logger.info(f"📊 Plan Stats: {self.plan_stats['total_actions']} total actions")
        self.logger.info(f"📦 Files to move: {self.plan_stats['files_to_move']}")
        self.logger.info(f"🗃️ Files to archive: {self.plan_stats['files_to_archive']}")
        self.logger.info(f"📁 Folders to archive: {self.plan_stats['folders_to_archive']}")
        
        return self.generate_plan_json()
    
    def plan_folder_with_archive_detection(self, source_folder, dest_folder):
        """Plan folder migration with archive detection - same logic as LEDFileMover"""
        source_path = f"{SOURCE_FOLDER}/{source_folder}" if SOURCE_FOLDER else source_folder
        is_archived, archive_reason = self.is_folder_archived(source_path)
        
        if is_archived:
            # Plan to archive entire folder
            folder_action = {
                "type": "folder",
                "name": source_folder,
                "source_path": source_path,
                "dest_path": None,
                "action": "archive",
                "archived": True,
                "archive_reason": archive_reason,
                "contains_files": self.count_files_in_folder(source_path),
                "contains_subfolders": self.count_subfolders_in_folder(source_path)
            }
            
            with self.migration_actions_lock:
                self.migration_actions.append(folder_action)
            with self.plan_stats_lock:
                self.plan_stats["folders_to_archive"] += 1
                self.plan_stats["folders_processed"] += 1
            
            # Plan to archive all files in this folder
            all_files = self.get_files_in_folder_with_dates(source_path)
            for file_info in all_files:
                file_action = {
                    "type": "file",
                    "name": file_info['name'],
                    "source_path": file_info['path'],
                    "dest_path": None,
                    "action": "archive",
                    "archived": True,
                    "file_size": file_info.get('size', 0),
                    "last_modified": file_info.get('last_modified'),
                    "file_id": file_info['id'],
                    "parent_folder": source_folder,
                    "is_old_file": self.is_file_old(file_info),
                    "archive_reason": "parent_folder_archived"
                }
                
                with self.migration_actions_lock:
                    self.migration_actions.append(file_action)
                with self.plan_stats_lock:
                    self.plan_stats["files_to_archive"] += 1
                    file_size = file_info.get('size', 0)
                    self.plan_stats["total_file_size_bytes"] += file_size
                    self.plan_stats["archive_file_size_bytes"] += file_size
            
            self.logger.info(f"📁 PLANNED ARCHIVE: {source_folder} - {archive_reason}")
        else:
            # Plan granular processing
            self.logger.info(f"🔄 Planning ACTIVE folder processing: {source_folder} -> {dest_folder}")
            self.plan_folder_recursively(source_path, dest_folder, source_folder, "")
    
    def plan_folder_recursively(self, current_folder_path, dest_base_folder, source_folder_name, relative_path):
        """Recursively plan folder processing - mirrors LEDFileMover logic"""
        try:
            # STEP 1: Check if THIS folder should be archived
            all_files_in_folder = self.get_files_in_folder_with_dates(current_folder_path)
            
            if all_files_in_folder:
                is_this_folder_archived = self.check_if_all_files_archived(all_files_in_folder)
                
                if is_this_folder_archived:
                    # Plan to archive this subfolder
                    folder_display_name = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
                    oldest_file = min(all_files_in_folder, key=lambda x: x.get('last_modified', ''))
                    youngest_file = max(all_files_in_folder, key=lambda x: x.get('last_modified', ''))
                    
                    folder_action = {
                        "type": "folder",
                        "name": folder_display_name,
                        "source_path": current_folder_path,
                        "dest_path": None,
                        "action": "archive",
                        "archived": True,
                        "archive_reason": f"Subfolder archived: All {len(all_files_in_folder)} files older than 2 years. Oldest: {oldest_file['last_modified']}, Youngest: {youngest_file['last_modified']}",
                        "contains_files": len(all_files_in_folder),
                        "contains_subfolders": self.count_subfolders_in_folder(current_folder_path)
                    }
                    
                    with self.migration_actions_lock:
                        self.migration_actions.append(folder_action)
                    with self.plan_stats_lock:
                        self.plan_stats["folders_to_archive"] += 1
                    
                    # Plan to archive all files in this subfolder
                    for file_info in all_files_in_folder:
                        file_action = {
                            "type": "file",
                            "name": file_info['name'],
                            "source_path": file_info['path'],
                            "dest_path": None,
                            "action": "archive",
                            "archived": True,
                            "file_size": file_info.get('size', 0),
                            "last_modified": file_info.get('last_modified'),
                            "file_id": file_info['id'],
                            "parent_folder": folder_display_name,
                            "is_old_file": self.is_file_old(file_info),
                            "archive_reason": "parent_folder_archived"
                        }
                        
                        with self.migration_actions_lock:
                            self.migration_actions.append(file_action)
                        with self.plan_stats_lock:
                            self.plan_stats["files_to_archive"] += 1
                            file_size = file_info.get('size', 0)
                            self.plan_stats["total_file_size_bytes"] += file_size
                            self.plan_stats["archive_file_size_bytes"] += file_size
                    
                    self.logger.info(f"📁 PLANNED ARCHIVE SUBFOLDER: {folder_display_name}")
                    return
            
            # STEP 2: This folder is active, plan to process contents
            # Create folder entry for ALL folders (top-level and nested)
            folder_display_name = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
            folder_dest_path = f"{dest_base_folder}/{relative_path}" if relative_path else dest_base_folder
            
            immediate_file_count = self.count_immediate_files(current_folder_path)
            immediate_subfolder_count = self.count_immediate_subfolders(current_folder_path)
            
            folder_action = {
                "type": "folder", 
                "name": folder_display_name,
                "source_path": current_folder_path,
                "dest_path": folder_dest_path,
                "action": "process_contents",
                "archived": False,
                "archive_reason": None,
                "contains_files": immediate_file_count,
                "contains_subfolders": immediate_subfolder_count,
                "folder_depth": len(relative_path.split('/')) if relative_path else 0,
                "is_empty_folder": immediate_file_count == 0 and immediate_subfolder_count == 0
            }
            
            with self.migration_actions_lock:
                self.migration_actions.append(folder_action)
            with self.plan_stats_lock:
                self.plan_stats["folders_processed"] += 1
            
            # STEP 3: Plan to move immediate files
            immediate_files, immediate_subfolders = self.get_immediate_folder_contents(current_folder_path)
            
            if immediate_files:
                dest_path = f"{dest_base_folder}/{relative_path}" if relative_path else dest_base_folder
                for file_info in immediate_files:
                    file_dest_path = f"{dest_path}/{file_info['name']}"
                    
                    file_action = {
                        "type": "file",
                        "name": file_info['name'],
                        "source_path": file_info['path'],
                        "dest_path": file_dest_path,
                        "action": "move",
                        "archived": False,
                        "file_size": file_info.get('size', 0),
                        "last_modified": file_info.get('last_modified'),
                        "file_id": file_info['id'],
                        "parent_folder": f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name,
                        "is_old_file": self.is_file_old(file_info),
                        "archive_reason": None
                    }
                    
                    with self.migration_actions_lock:
                        self.migration_actions.append(file_action)
                    with self.plan_stats_lock:
                        self.plan_stats["files_to_move"] += 1
                        file_size = file_info.get('size', 0)
                        self.plan_stats["total_file_size_bytes"] += file_size
                        self.plan_stats["move_file_size_bytes"] += file_size
            
            # STEP 4: Recursively plan each immediate subfolder
            for subfolder_name in immediate_subfolders:
                new_relative_path = f"{relative_path}/{subfolder_name}" if relative_path else subfolder_name
                new_current_path = f"{current_folder_path}/{subfolder_name}"
                
                self.plan_folder_recursively(
                    current_folder_path=new_current_path,
                    dest_base_folder=dest_base_folder,
                    source_folder_name=source_folder_name,
                    relative_path=new_relative_path
                )
            
        except Exception as e:
            self.logger.error(f"Error in recursive planning for {current_folder_path}: {e}")
    
    def is_file_old(self, file_info):
        """Check if file is older than archive threshold"""
        try:
            last_modified_str = file_info.get('last_modified')
            if last_modified_str:
                last_modified = datetime.fromisoformat(last_modified_str.replace('Z', '+00:00'))
                last_modified_naive = last_modified.replace(tzinfo=None)
                return last_modified_naive <= self.archive_threshold_date
        except:
            pass
        return False
    
    def count_files_in_folder(self, folder_path):
        """Count total files in folder recursively"""
        files = self.get_files_in_folder_with_dates(folder_path)
        return len(files) if files else 0
    
    def count_subfolders_in_folder(self, folder_path):
        """Count subfolders in folder recursively"""
        try:
            count = 0
            _, immediate_subfolders = self.get_immediate_folder_contents(folder_path)
            count += len(immediate_subfolders)
            
            for subfolder in immediate_subfolders:
                subfolder_path = f"{folder_path}/{subfolder}"
                count += self.count_subfolders_in_folder(subfolder_path)
            
            return count
        except:
            return 0
    
    def count_immediate_files(self, folder_path):
        """Count immediate files only (not recursive)"""
        immediate_files, _ = self.get_immediate_folder_contents(folder_path)
        return len(immediate_files)
    
    def count_immediate_subfolders(self, folder_path):
        """Count immediate subfolders only (not recursive)"""
        _, immediate_subfolders = self.get_immediate_folder_contents(folder_path)
        return len(immediate_subfolders)
    
    # Include all archive detection methods from LEDFileMover.py
    # (Copy exact methods for consistent logic)
    
    def is_folder_archived(self, folder_path):
        """Check if a folder should be archived based on file modification dates"""
        try:
            files = self.get_files_in_folder_with_dates(folder_path)
            
            if not files:
                return True, "Empty folder"
            
            recent_files = []
            for file_info in files:
                try:
                    last_modified_str = file_info.get('last_modified')
                    if last_modified_str:
                        last_modified = datetime.fromisoformat(last_modified_str.replace('Z', '+00:00'))
                        last_modified_naive = last_modified.replace(tzinfo=None)
                        
                        if last_modified_naive > self.archive_threshold_date:
                            recent_files.append({
                                'name': file_info['name'],
                                'last_modified': last_modified_str,
                                'days_old': (datetime.now() - last_modified_naive).days
                            })
                except Exception as e:
                    self.logger.warning(f"Error parsing date for {file_info.get('name', 'unknown')}: {e}")
            
            if not recent_files:
                oldest_file = min(files, key=lambda x: x.get('last_modified', ''))
                youngest_file = max(files, key=lambda x: x.get('last_modified', ''))
                return True, f"All {len(files)} files older than 2 years. Oldest: {oldest_file.get('last_modified', 'unknown')}, Youngest: {youngest_file.get('last_modified', 'unknown')}"
            else:
                return False, f"{len(recent_files)} files modified within 2 years (out of {len(files)} total)"
                
        except Exception as e:
            self.logger.error(f"Error checking archive status for {folder_path}: {e}")
            return False, f"Error checking archive status: {e}"
    
    def get_files_in_folder_with_dates(self, folder_path):
        """Get all files recursively with modification dates"""
        files = []
        visited_folders = set()
        return self._get_files_recursive_with_dates(folder_path, files, visited_folders)
    
    def _get_files_recursive_with_dates(self, current_path, files, visited_folders):
        """Recursively get all files with dates - WITH COMPLETION TRACKING"""
        # Prevent infinite loops with completion tracking
        if current_path in visited_folders:
            return files
            
        visited_folders.add(current_path)
        
        if current_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root:/{current_path}:/children?$top=1000"
        else:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root/children?$top=1000"
        
        while url:
            response = self.make_graph_request(url)
            
            if not response or response.status_code != 200:
                break
            
            data = response.json()
            items = data.get('value', [])
            
            for item in items:
                if 'folder' in item:
                    folder_path = f"{current_path}/{item['name']}" if current_path else item['name']
                    self._get_files_recursive_with_dates(folder_path, files, visited_folders)
                else:
                    item_path = f"{current_path}/{item['name']}" if current_path else item['name']
                    file_info = {
                        'name': item['name'],
                        'path': item_path,
                        'id': item['id'],
                        'size': item.get('size', 0),
                        'last_modified': item.get('lastModifiedDateTime'),
                        'created': item.get('createdDateTime')
                    }
                    files.append(file_info)
            
            url = data.get('@odata.nextLink')
        
        return files
    
    def get_immediate_folder_contents(self, folder_path):
        """Get immediate files and subfolders (not recursive)"""
        immediate_files = []
        immediate_subfolders = []
        
        try:
            if folder_path:
                encoded_path = quote(folder_path)
                url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root:/{encoded_path}:/children?$top=1000"
            else:
                url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root/children?$top=1000"
            
            while url:
                response = self.make_graph_request(url)
                
                if not response or response.status_code != 200:
                    break
                
                data = response.json()
                items = data.get('value', [])
                
                for item in items:
                    if 'folder' in item:
                        immediate_subfolders.append(item['name'])
                    else:
                        item_path = f"{folder_path}/{item['name']}" if folder_path else item['name']
                        file_info = {
                            'name': item['name'],
                            'path': item_path,
                            'id': item['id'],
                            'size': item.get('size', 0),
                            'last_modified': item.get('lastModifiedDateTime'),
                            'created': item.get('createdDateTime')
                        }
                        immediate_files.append(file_info)
                
                url = data.get('@odata.nextLink')
            
            return immediate_files, immediate_subfolders
            
        except Exception as e:
            self.logger.error(f"Error getting immediate contents for {folder_path}: {e}")
            return [], []
    
    def check_if_all_files_archived(self, files):
        """Check if all files in the list are archived (older than threshold)"""
        if not files:
            return True
        
        recent_files = []
        for file_info in files:
            try:
                last_modified_str = file_info.get('last_modified')
                if last_modified_str:
                    last_modified = datetime.fromisoformat(last_modified_str.replace('Z', '+00:00'))
                    last_modified_naive = last_modified.replace(tzinfo=None)
                    
                    if last_modified_naive > self.archive_threshold_date:
                        recent_files.append(file_info)
            except Exception as e:
                self.logger.warning(f"Error parsing date for {file_info.get('name', 'unknown')}: {e}")
        
        return len(recent_files) == 0
    
    def generate_plan_json(self):
        """Generate final migration plan JSON"""
        migration_plan = {
            "migration_plan": {
                "generated_timestamp": datetime.now().isoformat(),
                "archive_threshold_date": self.archive_threshold_date.isoformat(),
                "source_site": f"{SOURCE_SITE}{SOURCE_SITE_PATH}",
                "destination_site": f"{DEST_SITE}{DEST_SITE_PATH}",
                "total_actions": self.plan_stats["total_actions"],
                "files_to_move": self.plan_stats["files_to_move"],
                "files_to_archive": self.plan_stats["files_to_archive"],
                "folders_to_archive": self.plan_stats["folders_to_archive"],
                "folders_processed": self.plan_stats["folders_processed"],
                "total_file_size_bytes": self.plan_stats["total_file_size_bytes"],
                "move_file_size_bytes": self.plan_stats["move_file_size_bytes"],
                "archive_file_size_bytes": self.plan_stats["archive_file_size_bytes"],
                "total_file_size_gb": round(self.plan_stats["total_file_size_bytes"] / (1024**3), 2),
                "move_file_size_gb": round(self.plan_stats["move_file_size_bytes"] / (1024**3), 2),
                "archive_file_size_gb": round(self.plan_stats["archive_file_size_bytes"] / (1024**3), 2)
            },
            "actions": self.migration_actions
        }
        
        return migration_plan
    
    def save_plan_to_file(self, plan_data, filename="migration_plan.json"):
        """Save migration plan to JSON file"""
        try:
            with open(filename, 'w') as f:
                json.dump(plan_data, f, indent=2)
            
            self.logger.info(f"✅ Migration plan saved to: {filename}")
            self.logger.info(f"📊 Plan contains {len(plan_data['actions'])} actions")
            return filename
            
        except Exception as e:
            self.logger.error(f"Error saving plan to file: {e}")
            return None

def main():
    print("🗓️ LED Migration Planner - PRODUCTION Documents Analysis")
    print("=" * 80)
    print("⚠️  PRODUCTION MODE - Analyzing /sites/Documents")
    print("🔍 100% READ-ONLY - NO CHANGES to source folder")
    print("📋 Generates comprehensive plan for validation and review")
    print("=" * 80)
    print("🛡️  SAFETY FEATURES:")
    print("   ✅ READ-ONLY operations only")
    print("   ✅ NO write/move/delete operations")
    print("   ✅ Source folder completely protected")
    print("   ✅ Only generates planning JSON")
    print("=" * 80)
    print("📊 Plan Output Features:")
    print("   ✅ Complete file and folder action plan")
    print("   ✅ Archive detection same as LEDFileMover.py")
    print("   ✅ Hierarchical processing order preserved")
    print("   ✅ Ready for validation against actual results")
    print("=" * 80)
    
    # Initialize the planner with Excel mapping
    print("\n🔧 Initializing LED Migration Planner (PRODUCTION MODE)...")
    mapping_file = "Onedrive folder mapping.xlsx"
    planner = LEDMigrationPlanner(mapping_file)
    
    # Authenticate
    if not planner.get_access_token():
        print("❌ Failed to authenticate")
        return
    
    print("✅ Authentication successful")
    
    # Initialize drives
    if not planner.initialize_drives():
        print("❌ Failed to initialize SharePoint drives")
        return
    
    print("✅ SharePoint drives initialized")
    
    print(f"\n🔍 Planning Settings:")
    print(f"   - Archive threshold: {planner.archive_threshold_days} days ({planner.archive_threshold_days/365:.1f} years)")
    print(f"   - Archive date cutoff: {planner.archive_threshold_date.strftime('%Y-%m-%d')}")
    print(f"   - Folder mappings: {len(planner.folder_mapping)}")
    
    print(f"\n🗓️ Ready to analyze PRODUCTION Documents folder")
    print(f"📁 Will analyze {len(planner.folder_mapping)} folder mappings")
    print("⚠️  REMINDER: This is 100% READ-ONLY - NO changes to Documents")
    
    print("\n✅ Auto-confirming PRODUCTION Documents analysis...")
    print("   (Interactive prompt bypassed for automated execution)")
    
    print("\n🗓️ Starting PRODUCTION Documents analysis...")
    print("   📋 Scanning all folders and files in Documents")
    print("   🗃️ Applying archive detection logic")
    print("   📊 Generating comprehensive action plan")
    print("   🛡️ READ-ONLY mode - NO changes to source")
    
    try:
        # Generate the complete migration plan
        start_time = time.time()
        migration_plan = planner.plan_all_mapped_folders()
        elapsed_time = time.time() - start_time
        
        # Save plan to file with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"PRODUCTION_Documents_Plan_{timestamp}.json"
        saved_file = planner.save_plan_to_file(migration_plan, filename)
        
        # Final statistics
        print(f"\n🏁 MIGRATION PLANNING COMPLETED")
        print(f"📊 Plan Statistics:")
        print(f"   - Total actions: {migration_plan['migration_plan']['total_actions']:,}")
        print(f"   - Files to move: {migration_plan['migration_plan']['files_to_move']:,}")
        print(f"   - Files to archive: {migration_plan['migration_plan']['files_to_archive']:,}")
        print(f"   - Folders to archive: {migration_plan['migration_plan']['folders_to_archive']:,}")
        print(f"   - Folders processed: {migration_plan['migration_plan']['folders_processed']:,}")
        print(f"💾 File Size Statistics:")
        print(f"   - Total data: {migration_plan['migration_plan']['total_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['total_file_size_bytes']:,} bytes)")
        print(f"   - Data to move: {migration_plan['migration_plan']['move_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['move_file_size_bytes']:,} bytes)")
        print(f"   - Data to archive: {migration_plan['migration_plan']['archive_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['archive_file_size_bytes']:,} bytes)")
        print(f"⏱️ Planning time: {elapsed_time:.1f} seconds")
        
        if saved_file:
            print(f"\n📁 Migration plan saved to: {saved_file}")
            
            # Auto-generate Excel version for team review
            print(f"📊 Generating Excel version for team review...")
            try:
                from excel_log_converter import ExcelLogConverter
                converter = ExcelLogConverter()
                excel_file = converter.convert_migration_plan_json(saved_file)
                if excel_file:
                    print(f"✅ Excel version created: {excel_file}")
                else:
                    print(f"⚠️ Excel conversion failed")
            except Exception as e:
                print(f"⚠️ Excel conversion error: {e}")
            
            print(f"💡 Use these files to:")
            print(f"   • Review planned actions before migration")
            print(f"   • Validate actual results against plan")  
            print(f"   • Share migration scope with stakeholders")
            print(f"   • Troubleshoot discrepancies")
        
    except KeyboardInterrupt:
        print(f"\n⏸️ Planning interrupted by user")
    except Exception as e:
        print(f"\n❌ Planning error: {e}")

if __name__ == "__main__":
    main()