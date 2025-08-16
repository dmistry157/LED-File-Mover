#!/usr/bin/env python3
"""
Update inventory from copier log file
Extracts successfully copied files from log and adds them to destination_inventory_updated.json
"""

import json
import re
from datetime import datetime

def extract_copied_files_from_log(log_file_path):
    """Extract file paths from 'COPIED:' log entries"""
    copied_files = []
    
    # Pattern to match: 2025-08-12 20:31:56,761 - INFO - 📄 COPIED: filepath
    pattern = r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2},\d{3} - INFO - 📄 COPIED: (.+)$'
    
    with open(log_file_path, 'r', encoding='utf-8') as f:
        for line in f:
            match = re.search(pattern, line.strip())
            if match:
                file_path = match.group(1).strip()
                copied_files.append(file_path)
    
    return copied_files

def update_inventory_json(inventory_file_path, new_files):
    """Add new files to existing inventory JSON"""
    
    # Load existing inventory
    with open(inventory_file_path, 'r', encoding='utf-8') as f:
        inventory = json.load(f)
    
    # Get existing files set for deduplication
    existing_files = set(inventory.get('files', []))
    
    # Add new files (avoiding duplicates)
    new_unique_files = []
    for file_path in new_files:
        if file_path not in existing_files:
            new_unique_files.append(file_path)
            existing_files.add(file_path)
    
    # Update inventory
    inventory['files'].extend(new_unique_files)
    inventory['files_found'] = len(inventory['files'])
    
    # Add session info
    session_info = {
        "session_date": datetime.now().isoformat(),
        "files_added_this_session": len(new_unique_files),
        "log_source": "led_ondemand_copier_20250812_202903.log",
        "total_files_after_update": len(inventory['files'])
    }
    
    # Update or add session info
    if 'sessions' not in inventory:
        inventory['sessions'] = []
    inventory['sessions'].append(session_info)
    
    # Update timestamp
    inventory['timestamp'] = datetime.now().isoformat()
    
    # Save updated inventory
    with open(inventory_file_path, 'w', encoding='utf-8') as f:
        json.dump(inventory, f, indent=2, ensure_ascii=False)
    
    return len(new_unique_files), len(inventory['files'])

def main():
    log_file = "led_ondemand_copier_20250812_202903.log"
    inventory_file = "destination_inventory_updated.json"
    
    print(f"📋 Extracting copied files from {log_file}...")
    
    # Extract files from log
    copied_files = extract_copied_files_from_log(log_file)
    print(f"📄 Found {len(copied_files)} copied files in log")
    
    # Update inventory
    print(f"📝 Updating inventory {inventory_file}...")
    new_files_added, total_files = update_inventory_json(inventory_file, copied_files)
    
    print(f"✅ Inventory updated successfully!")
    print(f"   - New files added: {new_files_added}")
    print(f"   - Total files in inventory: {total_files}")
    print(f"   - Duplicates skipped: {len(copied_files) - new_files_added}")

if __name__ == "__main__":
    main()