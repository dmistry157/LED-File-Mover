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
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
import queue

load_dotenv()

# Environment variables
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")

# SharePoint sites
SOURCE_SITE = "ledconnection2015.sharepoint.com"
SOURCE_SITE_PATH = "/sites/Documents"
SOURCE_FOLDER = "LED Main - 2019"
DEST_SITE = "ledconnection2015.sharepoint.com"
DEST_SITE_PATH = "/sites/DhilenTestProjectPage"

class LEDFileCopierEnhanced:
    def __init__(self, mapping_file_path):
        self.app = ConfidentialClientApplication(
            CLIENT_ID,
            authority=f"https://login.microsoftonline.com/{TENANT_ID}",
            client_credential=CLIENT_SECRET
        )
        self.access_token = None
        self.access_token_expires = None
        self.source_drive_id = None
        self.dest_drive_id = None
        
        # Set up logging first
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.FileHandler('led_file_copier_enhanced.log'),
                logging.StreamHandler()
            ]
        )
        self.logger = logging.getLogger(__name__)
        
        # Load configuration
        self.folder_mapping = self.load_folder_mapping(mapping_file_path)
        
        # Progress tracking - enhanced with file mapping
        self.processed_files_db = "led_copier_progress_enhanced.json"
        self.processed_files = self.load_processed_files()
        
        # Failed files tracking
        self.failed_files_report = "failed_files_enhanced.json"
        self.failed_files = self.load_failed_files()
        
        # NEW: Archive detection and file mapping
        self.archive_threshold_days = 730  # 2 years
        self.archive_threshold_date = datetime.now() - timedelta(days=self.archive_threshold_days)
        self.archived_folders_log = "archived_folders_log.json"
        self.archived_folders = self.load_archived_folders()
        self.file_mapping_log = "file_mapping_log.json"
        self.file_mappings = self.load_file_mappings()
        
        # Performance settings for 200K files
        self.batch_save_frequency = 50  # Save progress every 50 files instead of 10
        self.file_delay = 0.1  # Reduced from 0.5 seconds to 0.1 seconds
        self.max_workers = 3   # Parallel processing (conservative to avoid rate limits)
        self.retry_attempts = 3
        self.request_timeout = 30
        
        # Rate limiting and token refresh
        self.last_token_refresh = 0
        self.token_refresh_interval = 3000  # Refresh token every 50 minutes
        self.request_count = 0
        self.rate_limit_delay = 0.05  # Very small delay between requests
        
        # Statistics
        self.start_time = time.time()
        self.files_processed_this_session = 0
        self.folders_archived_this_session = 0
        
        # NEW: Folder existence cache to prevent duplicates
        self.existing_folders_cache = set()
        
    def load_folder_mapping(self, mapping_file_path):
        """Load folder mapping from Excel file"""
        try:
            df = pd.read_excel(mapping_file_path)
            mapping = {}
            for _, row in df.iterrows():
                source_folder = row['Current Folder (LED Main - 2019)']
                dest_folder = row['Destination']
                mapping[source_folder] = dest_folder
            self.logger.info(f"Loaded {len(mapping)} folder mappings for enhanced operation")
            return mapping
        except Exception as e:
            self.logger.error(f"Error loading folder mapping: {e}")
            return {}
    
    def load_archived_folders(self):
        """Load archived folders log"""
        if os.path.exists(self.archived_folders_log):
            try:
                with open(self.archived_folders_log, 'r') as f:
                    return json.load(f)
            except Exception as e:
                self.logger.error(f"Error loading archived folders: {e}")
                return {"archived_folders": [], "summary": {"total_archived": 0}}
        return {"archived_folders": [], "summary": {"total_archived": 0}}
    
    def load_file_mappings(self):
        """Load file mapping log"""
        if os.path.exists(self.file_mapping_log):
            try:
                with open(self.file_mapping_log, 'r') as f:
                    return json.load(f)
            except Exception as e:
                self.logger.error(f"Error loading file mappings: {e}")
                return {"file_mappings": [], "summary": {"total_mapped": 0, "total_archived": 0, "total_copied": 0}}
        return {"file_mappings": [], "summary": {"total_mapped": 0, "total_archived": 0, "total_copied": 0}}
    
    def save_archived_folders(self):
        """Save archived folders log"""
        try:
            self.archived_folders["summary"] = {
                "total_archived": len(self.archived_folders["archived_folders"]),
                "last_updated": datetime.now().isoformat(),
                "archive_threshold_date": self.archive_threshold_date.isoformat(),
                "folders_archived_this_session": self.folders_archived_this_session
            }
            
            with open(self.archived_folders_log, 'w') as f:
                json.dump(self.archived_folders, f, indent=2)
        except Exception as e:
            self.logger.error(f"Error saving archived folders: {e}")
    
    def save_file_mappings(self):
        """Save file mapping log"""
        try:
            file_mappings_list = self.file_mappings["file_mappings"]
            archived_count = sum(1 for fm in file_mappings_list if fm.get("action") == "archived")
            copied_count = sum(1 for fm in file_mappings_list if fm.get("action") == "copied")
            
            self.file_mappings["summary"] = {
                "total_mapped": len(file_mappings_list),
                "total_archived": archived_count,
                "total_copied": copied_count,
                "last_updated": datetime.now().isoformat()
            }
            
            with open(self.file_mapping_log, 'w') as f:
                json.dump(self.file_mappings, f, indent=2)
        except Exception as e:
            self.logger.error(f"Error saving file mappings: {e}")
    
    def is_folder_archived(self, folder_path):
        """Check if a folder should be archived based on file modification dates"""
        try:
            # Get all files in the folder recursively
            files = self.get_files_in_folder_with_dates(folder_path)
            
            if not files:
                # Empty folder - consider as archived
                return True, "Empty folder"
            
            # Check if ALL files are older than threshold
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
                            recent_files.append({
                                'name': file_info['name'],
                                'last_modified': last_modified_str,
                                'days_old': (datetime.now() - last_modified_naive).days
                            })
                except Exception as e:
                    self.logger.warning(f"Error parsing date for {file_info.get('name', 'unknown')}: {e}")
                    # If we can't parse the date, assume it's recent to be safe
                    recent_files.append({'name': file_info.get('name', 'unknown'), 'error': str(e)})
            
            if not recent_files:
                # All files are older than 2 years
                oldest_file = min(files, key=lambda x: x.get('last_modified', ''))
                return True, f"All {len(files)} files older than 2 years. Oldest: {oldest_file.get('last_modified', 'unknown')}"
            else:
                return False, f"{len(recent_files)} files modified within 2 years (out of {len(files)} total)"
                
        except Exception as e:
            self.logger.error(f"Error checking archive status for {folder_path}: {e}")
            # On error, don't archive to be safe
            return False, f"Error checking dates: {e}"
    
    def get_files_in_folder_with_dates(self, folder_path):
        """Get all files recursively with modification dates - enhanced for archive detection"""
        files = []
        return self._get_files_recursive_with_dates(folder_path, files)
    
    def _get_files_recursive_with_dates(self, current_path, files):
        """Recursively get all files with dates - enhanced"""
        if current_path:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root:/{current_path}:/children?$top=1000"
        else:
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root/children?$top=1000"
        
        while url:
            response = self.make_graph_request(url)
            
            if not response or response.status_code != 200:
                self.logger.error(f"Failed to get files from {current_path}: {response.status_code if response else 'No response'}")
                break
            
            data = response.json()
            items = data.get('value', [])
            
            for item in items:
                item_name = item.get('name', '')
                item_path = f"{current_path}/{item_name}" if current_path else item_name
                
                if 'folder' in item:
                    # Recursively process subfolder
                    self._get_files_recursive_with_dates(item_path, files)
                else:
                    # Add file to list with enhanced info
                    file_info = {
                        'name': item_name,
                        'path': item_path,
                        'id': item['id'],
                        'size': item.get('size', 0),
                        'last_modified': item.get('lastModifiedDateTime'),
                        'created': item.get('createdDateTime'),
                        'relative_path': item_path.replace(f"{current_path.split('/')[0]}/", "") if '/' in current_path else item_name
                    }
                    files.append(file_info)
            
            # Handle pagination
            url = data.get('@odata.nextLink')
        
        return files
    
    def log_file_mapping(self, source_path, dest_path, action, status, additional_info=None):
        """Log file mapping for comprehensive tracking"""
        mapping_entry = {
            "timestamp": datetime.now().isoformat(),
            "source_path": source_path,
            "destination_path": dest_path,
            "action": action,  # "copied", "archived", "failed"
            "status": status,  # "success", "error", "skipped"
            "additional_info": additional_info or {}
        }
        
        self.file_mappings["file_mappings"].append(mapping_entry)
    
    def folder_exists_in_destination(self, folder_path):
        """Check if folder already exists in destination - FIXED to prevent duplicates"""
        if folder_path in self.existing_folders_cache:
            return True
        
        try:
            check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{folder_path}"
            response = self.make_graph_request(check_url)
            
            if response and response.status_code == 200:
                self.existing_folders_cache.add(folder_path)
                return True
            return False
            
        except Exception as e:
            self.logger.warning(f"Error checking folder existence {folder_path}: {e}")
            return False
    
    def create_folder_if_not_exists(self, parent_path, folder_name):
        """Create folder in destination if it doesn't exist - FIXED to prevent duplicates"""
        # Build full path to check
        if parent_path:
            full_folder_path = f"{parent_path}/{folder_name}"
            check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{parent_path}/{folder_name}"
        else:
            full_folder_path = folder_name
            check_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{folder_name}"
        
        # Check cache first
        if full_folder_path in self.existing_folders_cache:
            return "cached"  # Return special value to indicate cached existence
        
        # Check if folder exists
        response = self.make_graph_request(check_url)
        if response and response.status_code == 200:
            # Folder exists, add to cache and return its ID
            self.existing_folders_cache.add(full_folder_path)
            return response.json()['id']
        
        # Create folder - REMOVED conflictBehavior to prevent automatic renaming
        folder_data = {
            "name": folder_name,
            "folder": {}
            # NO conflictBehavior - let it fail if duplicate instead of auto-renaming
        }
        
        if parent_path:
            create_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{parent_path}:/children"
        else:
            create_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root/children"
        
        response = self.make_graph_request(create_url, method="POST", data=folder_data)
        if response and response.status_code == 201:
            folder_id = response.json()['id']
            self.existing_folders_cache.add(full_folder_path)
            self.logger.info(f"✅ Created folder: {full_folder_path}")
            return folder_id
        elif response and response.status_code == 409:
            # Conflict - folder already exists, try to get its ID
            response = self.make_graph_request(check_url)
            if response and response.status_code == 200:
                self.existing_folders_cache.add(full_folder_path)
                self.logger.info(f"📁 Folder exists: {full_folder_path}")
                return response.json()['id']
        else:
            error_text = response.text if response else "No response"
            self.logger.error(f"❌ Failed to create folder {full_folder_path}: {response.status_code if response else 'No response'} - {error_text}")
            return None
    
    def get_site_id(self, site_url, site_path):
        """Get SharePoint site ID"""
        url = f"https://graph.microsoft.com/v1.0/sites/{site_url}:{site_path}"
        response = self.make_graph_request(url)
        
        if response and response.status_code == 200:
            return response.json()['id']
        else:
            error_text = response.text if response else "No response"
            self.logger.error(f"Error getting site ID: {response.status_code if response else 'No response'} - {error_text}")
            return None
    
    def initialize_drives(self):
        """Initialize source and destination drive IDs"""
        # Get source site and drive
        source_site_id = self.get_site_id(SOURCE_SITE, SOURCE_SITE_PATH)
        if not source_site_id:
            return False
        
        # Get destination site and drive
        dest_site_id = self.get_site_id(DEST_SITE, DEST_SITE_PATH)
        if not dest_site_id:
            return False
        
        # Get source drive
        source_drives_url = f"https://graph.microsoft.com/v1.0/sites/{source_site_id}/drives"
        source_response = self.make_graph_request(source_drives_url)
        if source_response and source_response.status_code == 200:
            drives = source_response.json()['value']
            for drive in drives:
                if drive.get('name') == 'Documents' or 'document' in drive.get('name', '').lower():
                    self.source_drive_id = drive['id']
                    break
        
        # Get destination drive
        dest_drives_url = f"https://graph.microsoft.com/v1.0/sites/{dest_site_id}/drives"
        dest_response = self.make_graph_request(dest_drives_url)
        if dest_response and dest_response.status_code == 200:
            drives = dest_response.json()['value']
            for drive in drives:
                if drive.get('name') == 'Documents' or 'document' in drive.get('name', '').lower():
                    self.dest_drive_id = drive['id']
                    break
        
        if not self.source_drive_id or not self.dest_drive_id:
            self.logger.error("Failed to get source or destination drive IDs")
            return False
        
        self.logger.info(f"Initialized drives - Source: {self.source_drive_id}, Dest: {self.dest_drive_id}")
        return True

    def ensure_folder_path_exists(self, full_path):
        """Ensure entire folder path exists - enhanced with caching"""
        if not full_path:
            return True
        
        # Check if full path already exists in cache
        if full_path in self.existing_folders_cache:
            return True
        
        path_parts = full_path.split('/')
        current_path = ""
        
        for part in path_parts:
            folder_id = self.create_folder_if_not_exists(current_path, part)
            if not folder_id:
                return False
            current_path = f"{current_path}/{part}" if current_path else part
        
        return True

    def copy_folder_with_granular_archive_detection(self, source_path, dest_folder, source_folder_name):
        """Copy folder with TRUE recursive granular archive detection"""
        success_count = 0
        error_count = 0
        
        try:
            # Use the new truly recursive approach
            return self.process_folder_recursively_with_archive_detection(
                source_path, dest_folder, source_folder_name, ""
            )
            
        except Exception as e:
            self.logger.error(f"Error in granular archive detection for {source_path}: {e}")
            return 0, 1
    
    def process_folder_recursively_with_archive_detection(self, current_folder_path, dest_base_folder, source_folder_name, relative_path):
        """Recursively process folders with proper hierarchical archive detection"""
        success_count = 0
        error_count = 0
        
        try:
            # Get direct children of this folder (files and subfolders)
            url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/root:/{current_folder_path}:/children?$top=1000"
            
            response = self.make_graph_request(url)
            if not response or response.status_code != 200:
                self.logger.warning(f"Could not access folder: {current_folder_path}")
                return 0, 1
            
            data = response.json()
            items = data.get('value', [])
            
            # Separate files and subfolders
            direct_files = []
            subfolders = []
            
            for item in items:
                if 'folder' in item:
                    subfolders.append(item)
                else:
                    # This is a direct file in this folder
                    file_info = {
                        'name': item['name'],
                        'id': item['id'],
                        'size': item.get('size', 0),
                        'last_modified': item.get('lastModifiedDateTime'),
                        'path': f"{current_folder_path}/{item['name']}"
                    }
                    direct_files.append(file_info)
            
            # STEP 1: Check if THIS folder (including all subfolders) should be archived
            all_files_in_folder = self.get_files_in_folder_with_dates(current_folder_path)
            
            if all_files_in_folder:
                is_this_folder_archived = self.check_if_all_files_archived(all_files_in_folder)
                
                if is_this_folder_archived:
                    # This entire folder (including all subfolders) is archived
                    oldest_file = min(all_files_in_folder, key=lambda x: x.get('last_modified', ''))
                    display_path = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
                    
                    archive_reason = f"Recursive folder archived: All {len(all_files_in_folder)} files older than 2 years. Oldest: {oldest_file.get('last_modified', 'unknown')}"
                    
                    # Log archived folder
                    archived_entry = {
                        "folder_name": display_path,
                        "source_path": current_folder_path,
                        "archive_reason": archive_reason,
                        "archive_threshold_date": self.archive_threshold_date.isoformat(),
                        "timestamp": datetime.now().isoformat(),
                        "type": "recursive_folder_archive"
                    }
                    
                    self.archived_folders["archived_folders"].append(archived_entry)
                    self.folders_archived_this_session += 1
                    
                    # Log file mapping for archived folder
                    self.log_file_mapping(
                        source_path=current_folder_path,
                        dest_path="ARCHIVED (not moved)",
                        action="recursive_archived",
                        status="skipped",
                        additional_info={
                            "reason": archive_reason,
                            "threshold_date": self.archive_threshold_date.isoformat(),
                            "files_count": len(all_files_in_folder),
                            "subfolders_count": len(subfolders)
                        }
                    )
                    
                    self.logger.info(f"📁 RECURSIVE ARCHIVED: {display_path} - {len(all_files_in_folder)} files, {len(subfolders)} subfolders")
                    
                    # Return here - this entire branch is archived
                    return 0, 0
            
            # STEP 2: This folder is not fully archived, process contents
            
            # Handle direct files in this folder
            if direct_files:
                # Check if the direct files in this folder should be archived
                are_direct_files_archived = self.check_if_all_files_archived(direct_files)
                
                if are_direct_files_archived:
                    # Direct files are archived, but we still need to check subfolders
                    display_path = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
                    oldest_file = min(direct_files, key=lambda x: x.get('last_modified', ''))
                    
                    self.logger.info(f"📁 DIRECT FILES ARCHIVED: {display_path} - {len(direct_files)} files")
                    
                    # Log the direct files as archived
                    self.log_file_mapping(
                        source_path=current_folder_path,
                        dest_path="ARCHIVED (not moved)",
                        action="direct_files_archived",
                        status="skipped",
                        additional_info={
                            "reason": f"Direct files archived: All {len(direct_files)} files older than 2 years",
                            "threshold_date": self.archive_threshold_date.isoformat(),
                            "files_count": len(direct_files)
                        }
                    )
                else:
                    # Copy the direct files
                    dest_path = f"{dest_base_folder}/{relative_path}" if relative_path else dest_base_folder
                    display_name = f"{source_folder_name}/{relative_path}" if relative_path else source_folder_name
                    
                    file_success, file_errors = self.copy_subfolder_files(
                        direct_files, dest_path, display_name
                    )
                    success_count += file_success
                    error_count += file_errors
            
            # STEP 3: Recursively process each subfolder
            for subfolder in subfolders:
                subfolder_name = subfolder['name']
                subfolder_path = f"{current_folder_path}/{subfolder_name}"
                new_relative_path = f"{relative_path}/{subfolder_name}" if relative_path else subfolder_name
                
                # Recursively process this subfolder
                sub_success, sub_errors = self.process_folder_recursively_with_archive_detection(
                    subfolder_path, dest_base_folder, source_folder_name, new_relative_path
                )
                
                success_count += sub_success
                error_count += sub_errors
            
            return success_count, error_count
            
        except Exception as e:
            self.logger.error(f"Error in recursive processing for {current_folder_path}: {e}")
            return 0, 1
    
    def check_if_all_files_archived(self, files):
        """Check if all files in a list should be archived"""
        if not files:
            return True  # Empty = archived
        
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
                # If we can't parse date, assume it's recent to be safe
                recent_files.append(file_info)
                self.logger.warning(f"Error parsing date for {file_info.get('name', 'unknown')}: {e}")
        
        return len(recent_files) == 0  # True if no recent files (all archived)
    
    def get_folder_structure_with_files(self, folder_path):
        """Get folder structure organized by ALL subfolders at ANY depth with their files"""
        try:
            all_files = self.get_files_in_folder_with_dates(folder_path)
            if not all_files:
                return {}
            
            # Organize files by their EXACT subfolder paths (fully recursive)
            folder_structure = {}
            
            for file_info in all_files:
                file_path = file_info.get('path', '')
                file_relative_path = file_path.replace(f"{folder_path}/", "") if folder_path in file_path else file_path
                
                # Determine the EXACT subfolder this file belongs to
                if '/' in file_relative_path:
                    # File is in a subfolder - preserve FULL nested path
                    subfolder_parts = file_relative_path.split('/')[:-1]  # Remove filename
                    subfolder_path = '/'.join(subfolder_parts)
                    full_subfolder_path = f"{folder_path}/{subfolder_path}"
                    
                    # ALSO create entries for ALL parent subfolders in the path
                    # This ensures we check every nested level individually
                    path_parts = subfolder_parts
                    for i in range(1, len(path_parts) + 1):
                        partial_subfolder = '/'.join(path_parts[:i])
                        partial_full_path = f"{folder_path}/{partial_subfolder}"
                        
                        if partial_full_path not in folder_structure:
                            folder_structure[partial_full_path] = {
                                'files': [],
                                'subfolders': []
                            }
                        
                        # Only add file to the DEEPEST subfolder it actually belongs to
                        if partial_full_path == full_subfolder_path:
                            folder_structure[partial_full_path]['files'].append(file_info)
                else:
                    # File is directly in the main folder
                    full_subfolder_path = folder_path
                    
                    if full_subfolder_path not in folder_structure:
                        folder_structure[full_subfolder_path] = {
                            'files': [],
                            'subfolders': []
                        }
                    
                    folder_structure[full_subfolder_path]['files'].append(file_info)
            
            return folder_structure
            
        except Exception as e:
            self.logger.error(f"Error getting folder structure for {folder_path}: {e}")
            return {}
    
    def copy_subfolder_files(self, files, dest_path, subfolder_name):
        """Copy files from a specific subfolder"""
        success_count = 0
        error_count = 0
        completed = 0
        
        # Filter out already processed files
        unprocessed_files = [f for f in files if not self.is_file_processed(f)]
        
        if not unprocessed_files:
            self.logger.info(f"✅ All files in {subfolder_name} already processed")
            return len(files), 0
        
        self.logger.info(f"📂 Copying subfolder: {subfolder_name} - {len(unprocessed_files)} files")
        
        # Use ThreadPoolExecutor for parallel processing
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            # Submit all file copy tasks
            future_to_file = {}
            for file_info in unprocessed_files:
                future = executor.submit(self.copy_file_enhanced, file_info, dest_path, subfolder_name)
                future_to_file[future] = file_info
            
            # Process completed tasks
            for future in as_completed(future_to_file):
                file_info = future_to_file[future]
                completed += 1
                
                try:
                    success = future.result()
                    if success:
                        success_count += 1
                        self.mark_file_processed(file_info, dest_path, "success")
                        self.files_processed_this_session += 1
                        self.logger.info(f"✅ Copied: {file_info['name']}")
                    else:
                        error_count += 1
                        self.mark_file_processed(file_info, dest_path, "error")
                        self.logger.warning(f"❌ Failed: {file_info['name']}")
                    
                    # Save progress periodically
                    if completed % self.batch_save_frequency == 0:
                        self.save_all_progress()
                        self.print_progress_stats(completed, len(unprocessed_files), subfolder_name)
                    
                    # Small delay to avoid overwhelming the API
                    time.sleep(self.file_delay)
                    
                except Exception as e:
                    error_count += 1
                    self.mark_file_processed(file_info, dest_path, "error")
                    self.logger.error(f"Exception processing {file_info['name']}: {e}")
        
        # Final save for this subfolder
        self.save_all_progress()
        
        self.logger.info(f"✅ Completed subfolder: {subfolder_name} - Success: {success_count}, Errors: {error_count}")
        return success_count, error_count

    def copy_folder_with_archive_detection(self, source_folder, dest_folder):
        """Copy folder with GRANULAR archive detection - ENHANCED VERSION"""
        self.logger.info(f"🔍 Starting ENHANCED copy with granular archive detection: {source_folder} -> {dest_folder}")
        
        # Step 1: Check if entire top-level folder should be archived
        source_path = f"{SOURCE_FOLDER}/{source_folder}"
        is_archived, archive_reason = self.is_folder_archived(source_path)
        
        if is_archived:
            # Log archived folder
            archived_entry = {
                "folder_name": source_folder,
                "source_path": source_path,
                "archive_reason": archive_reason,
                "archive_threshold_date": self.archive_threshold_date.isoformat(),
                "timestamp": datetime.now().isoformat()
            }
            
            self.archived_folders["archived_folders"].append(archived_entry)
            self.folders_archived_this_session += 1
            
            # Log file mapping for archived folder
            self.log_file_mapping(
                source_path=source_path,
                dest_path="ARCHIVED (not moved)",
                action="archived",
                status="skipped",
                additional_info={
                    "reason": archive_reason,
                    "threshold_date": self.archive_threshold_date.isoformat()
                }
            )
            
            self.logger.info(f"📁 ARCHIVED: {source_folder} - {archive_reason}")
            return 0, 0  # No files copied
        
        # Step 2: Top-level folder is not archived, use granular subfolder processing
        self.logger.info(f"🔄 Processing ACTIVE folder with granular archive detection: {source_folder} -> {dest_folder}")
        return self.copy_folder_with_granular_archive_detection(source_path, dest_folder, source_folder)

    def copy_file_enhanced(self, source_file_info, dest_path, source_folder_name):
        """Copy a single file with enhanced file mapping logging"""
        try:
            # Ensure destination folder exists
            if not self.ensure_folder_path_exists(dest_path):
                self.log_file_mapping(
                    source_path=source_file_info['path'],
                    dest_path=dest_path,
                    action="copy_failed",
                    status="error",
                    additional_info={"error": "Failed to create destination folder"}
                )
                return False
            
            # Get file content from source
            source_url = f"https://graph.microsoft.com/v1.0/drives/{self.source_drive_id}/items/{source_file_info['id']}/content"
            source_response = self.make_graph_request(source_url)
            
            if not source_response or source_response.status_code != 200:
                error_msg = f"Failed to download: {source_response.status_code if source_response else 'No response'}"
                self.log_file_mapping(
                    source_path=source_file_info['path'],
                    dest_path=f"{dest_path}/{source_file_info['name']}",
                    action="copy_failed",
                    status="error",
                    additional_info={
                        "error": error_msg,
                        "stage": "download"
                    }
                )
                return False
            
            # Upload to destination
            file_name = source_file_info['name']
            if dest_path:
                upload_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{dest_path}/{file_name}:/content"
                final_dest_path = f"{dest_path}/{file_name}"
            else:
                upload_url = f"https://graph.microsoft.com/v1.0/drives/{self.dest_drive_id}/root:/{file_name}:/content"
                final_dest_path = file_name
            
            upload_headers = {
                'Authorization': f'Bearer {self.access_token}',
                'Content-Type': 'application/octet-stream'
            }
            
            upload_response = self.make_graph_request(upload_url, method="PUT", data=source_response.content, headers=upload_headers)
            
            if upload_response and upload_response.status_code in [200, 201]:
                # SUCCESS - Log successful file mapping
                self.log_file_mapping(
                    source_path=source_file_info['path'],
                    dest_path=final_dest_path,
                    action="copied",
                    status="success",
                    additional_info={
                        "source_folder": source_folder_name,
                        "file_size_bytes": source_file_info.get('size', 0),
                        "last_modified": source_file_info.get('last_modified'),
                        "copy_timestamp": datetime.now().isoformat()
                    }
                )
                return True
            else:
                error_msg = f"Upload failed: {upload_response.status_code if upload_response else 'No response'}"
                self.log_file_mapping(
                    source_path=source_file_info['path'],
                    dest_path=final_dest_path,
                    action="copy_failed",
                    status="error",
                    additional_info={
                        "error": error_msg,
                        "stage": "upload"
                    }
                )
                return False
                
        except Exception as e:
            self.log_file_mapping(
                source_path=source_file_info['path'],
                dest_path=f"{dest_path}/{source_file_info.get('name', 'unknown')}",
                action="copy_failed",
                status="error",
                additional_info={
                    "error": str(e),
                    "stage": "exception"
                }
            )
            return False

    def save_all_progress(self):
        """Save all progress files"""
        self.save_processed_files()
        self.save_failed_files()
        self.save_archived_folders()
        self.save_file_mappings()

    def print_progress_stats(self, completed, total, current_folder):
        """Print detailed progress statistics with archive info"""
        elapsed_time = time.time() - self.start_time
        files_per_hour = int((self.files_processed_this_session / elapsed_time) * 3600) if elapsed_time > 0 else 0
        
        self.logger.info(f"📊 Progress: {completed}/{total} files in {current_folder} | "
                        f"Session: {self.files_processed_this_session} files | "
                        f"Archived: {self.folders_archived_this_session} folders | "
                        f"Rate: {files_per_hour} files/hour")

    def copy_all_mapped_folders_enhanced(self):
        """Copy all folders with enhanced archive detection and file mapping"""
        self.logger.info(f"🚀 Starting ENHANCED copy operation with archive detection")
        self.logger.info(f"📁 Processing {len(self.folder_mapping)} folders")
        self.logger.info(f"🗃️ Archive threshold: Files older than {self.archive_threshold_date.strftime('%Y-%m-%d')}")
        
        total_success = 0
        total_errors = 0
        folders_completed = 0
        
        for source_folder, dest_folder in self.folder_mapping.items():
            folders_completed += 1
            self.logger.info(f"🔄 Processing folder {folders_completed}/{len(self.folder_mapping)}: {source_folder}")
            
            try:
                success, errors = self.copy_folder_with_archive_detection(source_folder, dest_folder)
                total_success += success
                total_errors += errors
                
            except Exception as e:
                self.logger.error(f"❌ Error processing folder {source_folder}: {e}")
                total_errors += 1
        
        # Final statistics
        elapsed_time = time.time() - self.start_time
        
        self.logger.info(f"🏁 ENHANCED COPY OPERATION COMPLETED")
        self.logger.info(f"📊 Results: {total_success} files copied, {total_errors} errors")
        self.logger.info(f"🗃️ Archived: {self.folders_archived_this_session} folders")
        self.logger.info(f"⏱️ Time: {elapsed_time/3600:.1f} hours")
        
        return total_success, total_errors

    # Include persistence methods from original...
    def load_processed_files(self):
        """Load processed files database"""
        if os.path.exists(self.processed_files_db):
            try:
                with open(self.processed_files_db, 'r') as f:
                    return json.load(f)
            except Exception as e:
                self.logger.error(f"Error loading processed files: {e}")
                return {}
        return {}
    
    def save_processed_files(self):
        """Save processed files database"""
        try:
            temp_file = f"{self.processed_files_db}.tmp"
            with open(temp_file, 'w') as f:
                json.dump(self.processed_files, f, indent=2)
            os.rename(temp_file, self.processed_files_db)
        except Exception as e:
            self.logger.error(f"Error saving processed files: {e}")
    
    def load_failed_files(self):
        """Load failed files database"""
        if os.path.exists(self.failed_files_report):
            try:
                with open(self.failed_files_report, 'r') as f:
                    return json.load(f)
            except Exception as e:
                self.logger.error(f"Error loading failed files: {e}")
                return {"failed_files": [], "summary": {}}
        return {"failed_files": [], "summary": {}}
    
    def save_failed_files(self):
        """Save failed files database"""
        try:
            with open(self.failed_files_report, 'w') as f:
                json.dump(self.failed_files, f, indent=2)
        except Exception as e:
            self.logger.error(f"Error saving failed files: {e}")
    
    def mark_file_processed(self, file_info, dest_path, status):
        """Mark file as processed"""
        file_id = file_info['id']
        self.processed_files[file_id] = {
            'file_name': file_info['name'],
            'source_path': file_info['path'],
            'dest_path': dest_path,
            'status': status,
            'processed_timestamp': datetime.now().isoformat(),
            'file_size': file_info.get('size', 0),
            'last_modified': file_info.get('last_modified')
        }
    
    def is_file_processed(self, file_info):
        """Check if file already processed"""
        file_id = file_info['id']
        return file_id in self.processed_files and self.processed_files[file_id].get('status') == 'success'

    def get_access_token(self, force_refresh=False):
        """Get Microsoft Graph API access token with automatic refresh"""
        current_time = time.time()
        
        # Check if we need to refresh token
        if (force_refresh or 
            self.access_token is None or 
            current_time - self.last_token_refresh > self.token_refresh_interval):
            
            scopes = ["https://graph.microsoft.com/.default"]
            result = self.app.acquire_token_for_client(scopes=scopes)
            
            if "access_token" in result:
                self.access_token = result["access_token"]
                self.last_token_refresh = current_time
                self.logger.info("Access token refreshed")
                return True
            else:
                self.logger.error(f"Error acquiring token: {result.get('error_description', 'Unknown error')}")
                return False
        
        return True  # Token still valid
    
    def make_graph_request(self, url, method="GET", data=None, headers=None, retry_count=0):
        """Make Microsoft Graph API request with retry logic and rate limiting"""
        if not self.get_access_token():
            return None
        
        # Rate limiting
        time.sleep(self.rate_limit_delay)
        self.request_count += 1
        
        if headers is None:
            headers = {
                'Authorization': f'Bearer {self.access_token}',
                'Content-Type': 'application/json'
            }
        
        try:
            if method == "GET":
                response = requests.get(url, headers=headers, timeout=self.request_timeout)
            elif method == "POST":
                response = requests.post(url, headers=headers, json=data, timeout=self.request_timeout)
            elif method == "PUT":
                response = requests.put(url, headers=headers, data=data, timeout=self.request_timeout)
            
            # Handle rate limiting
            if response.status_code == 429:
                retry_after = int(response.headers.get('Retry-After', 60))
                self.logger.warning(f"Rate limited. Waiting {retry_after} seconds...")
                time.sleep(retry_after)
                return self.make_graph_request(url, method, data, headers, retry_count)
            
            # Handle token expiration
            if response.status_code == 401 and retry_count < self.retry_attempts:
                self.logger.warning("Token expired, refreshing...")
                if self.get_access_token(force_refresh=True):
                    headers['Authorization'] = f'Bearer {self.access_token}'
                    return self.make_graph_request(url, method, data, headers, retry_count + 1)
            
            return response
            
        except requests.exceptions.Timeout:
            if retry_count < self.retry_attempts:
                self.logger.warning(f"Request timeout, retrying... ({retry_count + 1}/{self.retry_attempts})")
                time.sleep(2 ** retry_count)  # Exponential backoff
                return self.make_graph_request(url, method, data, headers, retry_count + 1)
            else:
                self.logger.error("Max retries reached for request")
                return None
        
        except Exception as e:
            self.logger.error(f"Request failed: {e}")
            return None


    def get_files_in_folder(self, folder_path):
        """Get all files recursively in a folder - using enhanced version with dates"""
        return self.get_files_in_folder_with_dates(folder_path)

def main():
    print("🚀 LED File Copier - ENHANCED with Archive Detection & File Mapping")
    print("=" * 80)
    print("🆕 New Features:")
    print("   ✅ Archive detection (folders older than 2 years)")
    print("   ✅ Comprehensive file mapping logs")
    print("   ✅ Fixed duplicate folder creation")
    print("   ✅ All existing optimizations")
    print("=" * 80)
    
    # Initialize the enhanced copier
    mapping_file = "/Users/dhilen/Documents/Coding/LED File Copier/Onedrive folder mapping.xlsx"
    
    print("\n🔧 Initializing Enhanced LED File Copier...")
    copier = LEDFileCopierEnhanced(mapping_file)
    
    # Authenticate
    if not copier.get_access_token():
        print("❌ Failed to authenticate")
        return
    
    print("✅ Authentication successful")
    
    # Initialize drives
    if not copier.initialize_drives():
        print("❌ Failed to initialize SharePoint drives")
        return
    
    print("✅ SharePoint drives initialized")
    
    # Show enhanced settings
    print(f"\n🔍 Archive Detection Settings:")
    print(f"   - Archive threshold: {copier.archive_threshold_days} days ({copier.archive_threshold_days/365:.1f} years)")
    print(f"   - Archive date cutoff: {copier.archive_threshold_date.strftime('%Y-%m-%d')}")
    print(f"   - Folders with ALL files older than this date will be archived")
    
    print(f"\n⚙️ Optimization Settings:")
    print(f"   - Parallel workers: {copier.max_workers}")
    print(f"   - File delay: {copier.file_delay}s")
    print(f"   - Progress save frequency: every {copier.batch_save_frequency} files")
    print(f"   - Fixed duplicate folder handling: ✅")
    
    # Check existing progress
    existing_progress = len(copier.processed_files)
    existing_archived = len(copier.archived_folders.get("archived_folders", []))
    existing_mappings = len(copier.file_mappings.get("file_mappings", []))
    
    if existing_progress > 0 or existing_archived > 0 or existing_mappings > 0:
        print(f"\n📊 Existing Progress Found:")
        print(f"   - Files already processed: {existing_progress:,}")
        print(f"   - Folders already archived: {existing_archived:,}")
        print(f"   - File mappings logged: {existing_mappings:,}")
        print(f"   - Resuming from where we left off...")
    
    # Show log files that will be created
    print(f"\n📁 Enhanced Log Files:")
    print(f"   - Operation log: led_file_copier_enhanced.log")
    print(f"   - Progress tracking: led_copier_progress_enhanced.json")
    print(f"   - Archived folders: archived_folders_log.json")
    print(f"   - File mappings: file_mapping_log.json")
    print(f"   - Failed files: failed_files_enhanced.json")
    
    # Ask for confirmation
    print(f"\n🎯 Ready to process {len(copier.folder_mapping)} folders with ENHANCED features")
    response = input("\n❓ Start ENHANCED copy operation with archive detection? (y/N): ")
    if response.lower() != 'y':
        print("❌ Operation cancelled")
        return
    
    # Start the enhanced copy operation
    print("\n🚀 Starting ENHANCED copy operation...")
    print("   💡 Features active:")
    print("   🗃️ Archive detection for old folders")
    print("   📋 Comprehensive file mapping")
    print("   📁 No duplicate folder creation")
    print("   ⚡ Optimized parallel processing")
    print("   💾 You can stop anytime (Ctrl+C) and resume later")
    
    try:
        success_count, error_count = copier.copy_all_mapped_folders_enhanced()
        
        # Print final summary
        elapsed_time = time.time() - copier.start_time
        
        print("\n" + "="*80)
        print("🏁 ENHANCED COPY OPERATION COMPLETED")
        print("="*80)
        print(f"📊 Results:")
        print(f"   Files successfully copied: {success_count:,}")
        print(f"   Failed copies: {error_count:,}")
        print(f"   Folders archived (not moved): {copier.folders_archived_this_session:,}")
        print(f"   Session time: {elapsed_time/3600:.1f} hours")
        print(f"   Processing rate: {copier.files_processed_this_session/(elapsed_time/3600):.0f} files/hour")
        
        print(f"\n📋 Enhanced Logs Created:")
        print(f"   - Archive log: {copier.archived_folders_log}")
        print(f"   - File mapping log: {copier.file_mapping_log}")
        print(f"   - Operation log: led_file_copier_enhanced.log")
        
        if copier.folders_archived_this_session > 0:
            print(f"\n🗃️ ARCHIVE SUMMARY:")
            print(f"   {copier.folders_archived_this_session:,} folders were archived (not copied)")
            print(f"   These folders contain only files older than {copier.archive_threshold_date.strftime('%Y-%m-%d')}")
            print(f"   Check {copier.archived_folders_log} for details")
            
    except KeyboardInterrupt:
        print(f"\n⏸️ Operation paused by user")
        elapsed_time = time.time() - copier.start_time
        print(f"📊 Session Stats:")
        print(f"   Files processed: {copier.files_processed_this_session:,}")
        print(f"   Folders archived: {copier.folders_archived_this_session:,}")
        print(f"   Session time: {elapsed_time/3600:.1f} hours")
        print(f"🔄 Resume anytime with: python3 LEDFileCopier_Enhanced.py")

if __name__ == "__main__":
    main()