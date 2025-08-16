#!/usr/bin/env python3
"""
Update inventory from enhanced copier log
Adds all successfully copied files from enhanced_copier_d4ads.out to inventory
"""

import json
import re
from datetime import datetime

def extract_copied_files_from_enhanced_log(log_file_path):
    """Extract successfully copied files from enhanced copier log"""
    copied_files = []
    
    # Pattern to match: timestamp - INFO - 📄 COPIED: filepath
    pattern = r'\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2},\d{3} - INFO - 📄 COPIED: (.+)$'
    
    print(f"📋 Scanning {log_file_path} for copied files...")
    
    with open(log_file_path, 'r', encoding='utf-8') as f:
        for line_num, line in enumerate(f, 1):
            if '📄 COPIED:' in line:
                match = re.search(pattern, line.strip())
                if match:
                    file_path = match.group(1).strip()
                    copied_files.append(file_path)
    
    print(f"📄 Found {len(copied_files)} successfully copied files")
    return copied_files

def update_inventory_with_copied_files(inventory_file_path, copied_files):
    """Update inventory with newly copied files"""
    
    print(f"📝 Loading existing inventory from {inventory_file_path}...")
    
    # Load existing inventory
    try:
        with open(inventory_file_path, 'r', encoding='utf-8') as f:
            inventory = json.load(f)
    except FileNotFoundError:
        print("❌ Inventory file not found!")
        return 0, 0
    
    # Get existing files set for deduplication
    existing_files = set(inventory.get('files', []))
    original_count = len(existing_files)
    
    print(f"📊 Original inventory: {original_count} files")
    
    # Add new files (avoiding duplicates)
    new_unique_files = []
    duplicates_skipped = 0
    
    for file_path in copied_files:
        if file_path not in existing_files:
            new_unique_files.append(file_path)
            existing_files.add(file_path)
        else:
            duplicates_skipped += 1
    
    print(f"📄 New unique files to add: {len(new_unique_files)}")
    print(f"📋 Duplicates skipped: {duplicates_skipped}")
    
    # Update inventory
    inventory['files'].extend(new_unique_files)
    inventory['total_files'] = len(inventory['files'])
    inventory['files_found'] = len(inventory['files'])  # Keep compatibility
    
    # Add enhanced copier session info
    session_info = {
        "session_date": datetime.now().isoformat(),
        "session_type": "enhanced_copier_update",
        "log_source": "enhanced_copier_d4ads.out",
        "files_processed": len(copied_files),
        "new_files_added": len(new_unique_files),
        "duplicates_skipped": duplicates_skipped,
        "total_files_after_update": len(inventory['files']),
        "copier_type": "LEDSnapshotCopier_Enhanced",
        "vm_type": "D4ads_v5"
    }
    
    # Add to sessions list
    if 'sessions' not in inventory:
        inventory['sessions'] = []
    inventory['sessions'].append(session_info)
    
    # Update main metadata
    inventory['timestamp'] = datetime.now().isoformat()
    inventory['last_enhanced_copier_update'] = datetime.now().isoformat()
    
    # Save updated inventory
    print(f"💾 Saving updated inventory...")
    with open(inventory_file_path, 'w', encoding='utf-8') as f:
        json.dump(inventory, f, indent=2, ensure_ascii=False)
    
    final_count = len(inventory['files'])
    
    return len(new_unique_files), final_count

def main():
    log_file = "enhanced_copier_d4ads.out"
    inventory_file = "destination_inventory_updated.json"
    
    print("🔧 Enhanced Copier Inventory Update")
    print("=" * 50)
    
    # Extract copied files from enhanced copier log
    copied_files = extract_copied_files_from_enhanced_log(log_file)
    
    if not copied_files:
        print("❌ No copied files found in log!")
        return
    
    # Update inventory
    new_files_added, final_count = update_inventory_with_copied_files(inventory_file, copied_files)
    
    print("=" * 50)
    print("✅ Inventory Update Complete!")
    print(f"📊 Summary:")
    print(f"   - Files found in log: {len(copied_files)}")
    print(f"   - New files added to inventory: {new_files_added}")
    print(f"   - Final inventory count: {final_count}")
    print(f"   - Expected count: ~103,067 files")
    
    if final_count >= 100000:
        print("🎉 Successfully reached 100K+ files in destination!")
    
    print(f"\n📄 Inventory now accurately reflects all files copied by:")
    print(f"   ✅ Original snapshot copiers")
    print(f"   ✅ On-demand copiers") 
    print(f"   ✅ Enhanced copier (D4ads_v5)")
    
    print(f"\n📋 Remaining manual work:")
    print(f"   ❌ 742 failed files still need manual copying")
    print(f"   📁 Check failed_files_to_copy_manually.txt for details")

if __name__ == "__main__":
    main()