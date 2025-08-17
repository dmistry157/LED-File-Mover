#!/usr/bin/env python3
"""
LED Migration Planner - Files Only Analysis
Generates comprehensive JSON plan of ONLY files (no folder actions) for migration validation

Based on LEDFileMover.py logic but performs NO actual moves - only planning
- Same archive detection and folder mapping
- Same hierarchical processing logic
- Complete dry-run with detailed action plan
- ONLY FILES - no folder creation actions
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
        """Initialize LED Migration Planner - DRY RUN ONLY - FILES ONLY"""
        self.mapping_file_path = mapping_file_path
        self.folder_mapping = {}
        self.access_token = None
        self.token_expires_at = 0
        
        # SharePoint drive IDs
        self.source_drive_id = None
        self.dest_drive_id = None
        
        # Archive detection (same as LEDFileMover)
        # Fixed archive threshold date: 7/30/2023
        self.archive_threshold_date = datetime(2023, 7, 30)
        
        # Migration plan storage with thread safety - FILES ONLY
        self.migration_actions = []
        self.migration_actions_lock = threading.Lock()
        self.plan_stats = {
            "total_actions": 0,
            "files_to_move": 0,
            "files_to_archive": 0,
            "folders_to_archive": 0,  # Keep for compatibility but won't be used
            "folders_processed": 0,   # Keep for compatibility but won't be used
            "total_file_size_bytes": 0,
            "move_file_size_bytes": 0,
            "archive_file_size_bytes": 0
        }
        self.plan_stats_lock = threading.Lock()
        
        # Performance settings for planning - OPTIMIZED FOR D4ads_v5
        self.max_workers = 35  # Optimized for D4ads_v5 (4 vCPUs, 16GB RAM) + SharePoint API limits
        
        # Setup logging
        self.setup_logging()
        
        # Load folder mapping
        self.load_folder_mapping()
        
        self.logger.info(f"🗓️ MIGRATION PLANNER (FILES ONLY) - Loaded {len(self.folder_mapping)} folder mappings")
    
    def setup_logging(self):
        """Setup logging for migration planner"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('led_migration_planner_onlyfiles.log'),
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
                source_folder = row['Current Folder (LED Main)'].strip()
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
        """Generate complete migration plan for all folders using ThreadPool - FILES ONLY"""
        self.logger.info(f"🗓️ Starting MIGRATION PLANNING (FILES ONLY) with {self.max_workers} workers")
        self.logger.info(f"📁 Planning {len(self.folder_mapping)} folders")
        self.logger.info(f"🗃️ Archive threshold: Files older than {self.archive_threshold_date.strftime('%Y-%m-%d')}")
        self.logger.info(f"📄 MODE: FILES ONLY - No folder actions will be generated")
        
        # Use ThreadPoolExecutor for concurrent processing
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            # Submit all folder planning tasks
            future_to_folder = {}
            for source_folder, dest_folder in self.folder_mapping.items():
                future = executor.submit(self.plan_folder_files_only, source_folder, dest_folder)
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
        
        self.logger.info(f"🏁 MIGRATION PLANNING (FILES ONLY) COMPLETED")
        self.logger.info(f"📊 Plan Stats: {self.plan_stats['total_actions']} total file actions")
        self.logger.info(f"📦 Files to move: {self.plan_stats['files_to_move']}")
        self.logger.info(f"🗃️ Files to archive: {self.plan_stats['files_to_archive']}")
        
        return self.generate_plan_json()
    
    def plan_folder_files_only(self, source_folder, dest_folder):
        """Plan folder files only using folder-level archiving logic like LEDFileMover"""
        source_path = f"{SOURCE_FOLDER}/{source_folder}" if SOURCE_FOLDER else source_folder
        
        self.logger.info(f"📄 Planning FILES ONLY for: {source_folder} -> {dest_folder}")
        self.logger.info(f"🔧 SPECIAL RULE: All files under 'Jobs' folder will be moved (never archived)")
        
        # Use folder-level archiving logic - start recursive processing from root
        self.plan_folder_recursively(source_path, dest_folder, source_folder, "")
    
    def plan_folder_recursively(self, current_folder_path, dest_base_folder, source_folder_name, relative_path):
        """Recursively plan folder with folder-level archive detection (same logic as LEDFileMover)"""
        try:
            # Jobs folder special rule - always move everything under Jobs
            is_jobs_folder = current_folder_path.startswith('LED Main - 2019/Jobs')
            
            if is_jobs_folder:
                self.logger.info(f"🔧 JOBS FOLDER: {current_folder_path} - All files will be moved regardless of age")
                # Get immediate files and process all as move
                immediate_files, immediate_subfolders = self.get_immediate_folder_contents(current_folder_path)
                
                if immediate_files:
                    dest_path = f"{dest_base_folder}/{relative_path}" if relative_path else dest_base_folder
                    self.plan_subfolder_files_as_move(immediate_files, dest_path, source_folder_name, "jobs_folder_always_move")
                
                # Recursively process subfolders
                for subfolder_name in immediate_subfolders:
                    subfolder_relative_path = f"{relative_path}/{subfolder_name}" if relative_path else subfolder_name
                    subfolder_full_path = f"{current_folder_path}/{subfolder_name}"
                    self.plan_folder_recursively(subfolder_full_path, dest_base_folder, source_folder_name, subfolder_relative_path)
                
                return
            
            # STEP 1: Check if THIS folder (including all subfolders) should be archived
            all_files_in_folder = self.get_files_in_folder_with_dates(current_folder_path)
            
            if all_files_in_folder:
                is_this_folder_archived = self.check_if_all_files_archived(all_files_in_folder)
                
                if is_this_folder_archived:
                    # This entire folder is archived - plan as archived
                    folder_display_name = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
                    
                    oldest_file = min(all_files_in_folder, key=lambda x: x.get('last_modified', ''))
                    youngest_file = max(all_files_in_folder, key=lambda x: x.get('last_modified', ''))
                    
                    # Plan all files in this folder as archived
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
                            "is_old_file": True,
                            "archive_reason": f"folder_archived_all_files_old"
                        }
                        
                        with self.migration_actions_lock:
                            self.migration_actions.append(file_action)
                        with self.plan_stats_lock:
                            self.plan_stats["files_to_archive"] += 1
                            file_size = file_info.get('size', 0)
                            self.plan_stats["total_file_size_bytes"] += file_size
                            self.plan_stats["archive_file_size_bytes"] += file_size
                    
                    self.logger.info(f"📁 ARCHIVED FOLDER: {folder_display_name} - All {len(all_files_in_folder)} files older than threshold")
                    return  # Skip processing this archived folder
            
            # STEP 2: This folder is NOT archived, plan its contents
            # Get immediate files and subfolders
            immediate_files, immediate_subfolders = self.get_immediate_folder_contents(current_folder_path)
            
            # STEP 3: Plan immediate files in this folder as moves
            if immediate_files:
                dest_path = f"{dest_base_folder}/{relative_path}" if relative_path else dest_base_folder
                self.plan_subfolder_files_as_move(immediate_files, dest_path, source_folder_name)
            
            # STEP 4: Recursively plan each subfolder
            for subfolder_name in immediate_subfolders:
                subfolder_relative_path = f"{relative_path}/{subfolder_name}" if relative_path else subfolder_name
                subfolder_full_path = f"{current_folder_path}/{subfolder_name}"
                self.plan_folder_recursively(subfolder_full_path, dest_base_folder, source_folder_name, subfolder_relative_path)
                
        except Exception as e:
            self.logger.error(f"Error planning folder {current_folder_path}: {e}")
    
    def plan_subfolder_files_as_move(self, files, dest_path, source_folder_name, special_rule=None):
        """Plan a list of files as move operations"""
        for file_info in files:
            relative_path = file_info['path'].replace(f"{SOURCE_FOLDER}/", "") if SOURCE_FOLDER else file_info['path']
            dest_file_path = f"{dest_path}/{file_info['name']}"
            
            file_action = {
                "type": "file",
                "name": file_info['name'],
                "source_path": file_info['path'],
                "dest_path": dest_file_path,
                "action": "move",
                "archived": False,
                "file_size": file_info.get('size', 0),
                "last_modified": file_info.get('last_modified'),
                "file_id": file_info['id'],
                "parent_folder": source_folder_name,
                "is_old_file": False,
                "archive_reason": None
            }
            
            if special_rule:
                file_action["special_rule"] = special_rule
            
            with self.migration_actions_lock:
                self.migration_actions.append(file_action)
            with self.plan_stats_lock:
                self.plan_stats["files_to_move"] += 1
                file_size = file_info.get('size', 0)
                self.plan_stats["total_file_size_bytes"] += file_size
                self.plan_stats["move_file_size_bytes"] += file_size
    
    def check_if_all_files_archived(self, files):
        """Check if all files in the list are archived (older than threshold) - from LEDFileMover"""
        if not files:
            return True  # Empty folder is considered archived
        
        recent_files = []
        for file_info in files:
            try:
                last_modified_str = file_info.get('last_modified')
                if last_modified_str:
                    # Parse SharePoint date format
                    last_modified = datetime.fromisoformat(last_modified_str.replace('Z', '+00:00'))
                    # Convert to naive datetime for comparison
                    last_modified_naive = last_modified.replace(tzinfo=None)
                    
                    if last_modified_naive > self.archive_threshold_date:
                        recent_files.append(file_info)
            except Exception as e:
                self.logger.warning(f"Error parsing date for {file_info.get('name', 'unknown')}: {e}")
        
        # If no recent files, all are archived
        return len(recent_files) == 0
    
    def get_immediate_folder_contents(self, folder_path):
        """Get immediate files and subfolders (not recursive) for granular processing - from LEDFileMover"""
        immediate_files = []
        immediate_subfolders = []
        
        try:
            # Encode folder path for URL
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
                    if 'file' in item:
                        # It's a file
                        file_info = {
                            'id': item['id'],
                            'name': item['name'],
                            'path': f"{folder_path}/{item['name']}" if folder_path else item['name'],
                            'size': item.get('size', 0),
                            'last_modified': item.get('lastModifiedDateTime')
                        }
                        immediate_files.append(file_info)
                    elif 'folder' in item:
                        # It's a subfolder
                        immediate_subfolders.append(item['name'])
                
                # Check for next page
                url = data.get('@odata.nextLink')
                
        except Exception as e:
            self.logger.error(f"Error getting immediate folder contents for {folder_path}: {e}")
        
        return immediate_files, immediate_subfolders
    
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
    
    def generate_plan_json(self):
        """Generate final migration plan JSON - FILES ONLY"""
        migration_plan = {
            "migration_plan": {
                "generated_timestamp": datetime.now().isoformat(),
                "archive_threshold_date": self.archive_threshold_date.isoformat(),
                "source_site": f"{SOURCE_SITE}{SOURCE_SITE_PATH}",
                "destination_site": f"{DEST_SITE}{DEST_SITE_PATH}",
                "plan_type": "files_only",
                "total_actions": self.plan_stats["total_actions"],
                "files_to_move": self.plan_stats["files_to_move"],
                "files_to_archive": self.plan_stats["files_to_archive"],
                "folders_to_archive": 0,  # Always 0 for files-only mode
                "folders_processed": 0,   # Always 0 for files-only mode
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
    
    def save_plan_to_file(self, plan_data, filename="migration_plan_only_files.json"):
        """Save migration plan to JSON file"""
        try:
            with open(filename, 'w') as f:
                json.dump(plan_data, f, indent=2)
            
            self.logger.info(f"✅ Migration plan (FILES ONLY) saved to: {filename}")
            self.logger.info(f"📊 Plan contains {len(plan_data['actions'])} file actions")
            return filename
            
        except Exception as e:
            self.logger.error(f"Error saving plan to file: {e}")
            return None

def main():
    print("🗓️ LED Migration Planner - FILES ONLY Analysis")
    print("=" * 80)
    print("⚠️  PRODUCTION MODE - Analyzing /sites/Documents")
    print("🔍 100% READ-ONLY - NO CHANGES to source folder")
    print("📄 FILES ONLY - No folder actions generated")
    print("🔧 SPECIAL RULE: All 'Jobs' folder files will be moved (never archived)")
    print("📋 Generates comprehensive FILE plan for validation and review")
    print("=" * 80)
    print("🛡️  SAFETY FEATURES:")
    print("   ✅ READ-ONLY operations only")
    print("   ✅ NO write/move/delete operations")
    print("   ✅ Source folder completely protected")
    print("   ✅ Only generates planning JSON")
    print("=" * 80)
    print("📊 Plan Output Features:")
    print("   ✅ Complete FILE action plan (no folders)")
    print("   ✅ Archive detection same as LEDFileMover.py")
    print("   ✅ File-level processing only")
    print("   ✅ Ready for validation against actual results")
    print("=" * 80)
    
    # Initialize the planner with Excel mapping
    print("\n🔧 Initializing LED Migration Planner (FILES ONLY MODE)...")
    mapping_file = "Onedrive folder mapping - DW Approved.xlsx"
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
    print(f"   - Archive date cutoff: {planner.archive_threshold_date.strftime('%Y-%m-%d')}")
    print(f"   - Files newer than 7/30/2023 will be moved, older files archived")
    print(f"   - Folder mappings: {len(planner.folder_mapping)}")
    print(f"   - Workers: {planner.max_workers} (optimized for D4ads_v5)")
    
    print(f"\n🗓️ Ready to analyze PRODUCTION Documents folder (FILES ONLY)")
    print(f"📁 Will analyze {len(planner.folder_mapping)} folder mappings")
    print("⚠️  REMINDER: This is 100% READ-ONLY - NO changes to Documents")
    
    print("\n✅ Auto-confirming PRODUCTION Documents analysis...")
    print("   (Interactive prompt bypassed for automated execution)")
    
    print("\n🗓️ Starting PRODUCTION Documents analysis (FILES ONLY)...")
    print("   📋 Scanning all FILES in Documents (skipping folder actions)")
    print("   🗃️ Applying archive detection logic to files")
    print("   📊 Generating comprehensive FILE action plan")
    print("   🛡️ READ-ONLY mode - NO changes to source")
    
    try:
        # Generate the complete migration plan
        start_time = time.time()
        migration_plan = planner.plan_all_mapped_folders()
        elapsed_time = time.time() - start_time
        
        # Save plan to file with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"PRODUCTION_Documents_Plan_{timestamp}_only_files.json"
        saved_file = planner.save_plan_to_file(migration_plan, filename)
        
        # Final statistics
        print(f"\n🏁 MIGRATION PLANNING (FILES ONLY) COMPLETED")
        print(f"📊 Plan Statistics:")
        print(f"   - Total file actions: {migration_plan['migration_plan']['total_actions']:,}")
        print(f"   - Files to move: {migration_plan['migration_plan']['files_to_move']:,}")
        print(f"   - Files to archive: {migration_plan['migration_plan']['files_to_archive']:,}")
        print(f"   - Folders to archive: {migration_plan['migration_plan']['folders_to_archive']:,} (always 0 for files-only)")
        print(f"   - Folders processed: {migration_plan['migration_plan']['folders_processed']:,} (always 0 for files-only)")
        print(f"💾 File Size Statistics:")
        print(f"   - Total data: {migration_plan['migration_plan']['total_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['total_file_size_bytes']:,} bytes)")
        print(f"   - Data to move: {migration_plan['migration_plan']['move_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['move_file_size_bytes']:,} bytes)")
        print(f"   - Data to archive: {migration_plan['migration_plan']['archive_file_size_gb']:.2f} GB ({migration_plan['migration_plan']['archive_file_size_bytes']:,} bytes)")
        print(f"⏱️ Planning time: {elapsed_time:.1f} seconds")
        
        if saved_file:
            print(f"\n📁 Migration plan (FILES ONLY) saved to: {saved_file}")
            print(f"💡 Use this file to:")
            print(f"   • Review planned FILE actions before migration")
            print(f"   • Validate actual results against file plan")  
            print(f"   • Share file migration scope with stakeholders")
            print(f"   • Troubleshoot file-level discrepancies")
        
    except KeyboardInterrupt:
        print(f"\n⏸️ Planning interrupted by user")
    except Exception as e:
        print(f"\n❌ Planning error: {e}")

if __name__ == "__main__":
    main()