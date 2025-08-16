#!/usr/bin/env python3
"""
Extract new failed files from enhanced copier log with timestamps and full details
"""

import re
from datetime import datetime

def extract_failed_files_from_log(log_file_path):
    """Extract failed file paths with timestamps and error details"""
    failed_files = []
    
    # Pattern to match: timestamp - ERROR - ❌ FAILED: error details
    pattern = r'(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2},\d{3}) - ERROR - ❌ FAILED: (.+)$'
    
    with open(log_file_path, 'r', encoding='utf-8') as f:
        for line in f:
            if '❌ FAILED:' in line:
                match = re.search(pattern, line.strip())
                if match:
                    timestamp = match.group(1)
                    error_details = match.group(2)
                    
                    # Extract file path from different error patterns
                    file_path = None
                    
                    if 'Failed to get parent folder for' in error_details:
                        file_path = error_details.replace('Failed to get parent folder for ', '')
                    elif 'Failed to copy' in error_details and ':' in error_details:
                        # Format: "Failed to copy filepath: error reason"
                        parts = error_details.split(': ', 1)
                        if len(parts) >= 1:
                            file_path = parts[0].replace('Failed to copy ', '')
                    elif error_details:
                        # Generic failure, try to extract path
                        file_path = error_details
                    
                    if file_path:
                        failed_files.append({
                            'timestamp': timestamp,
                            'file_path': file_path.strip(),
                            'error_details': error_details,
                            'attempt_time': timestamp
                        })
    
    return failed_files

def append_to_failed_files_list(failed_files_txt, new_failures):
    """Append new failures to the existing failed files list with full details"""
    
    # Read existing content
    with open(failed_files_txt, 'r', encoding='utf-8') as f:
        existing_content = f.read()
    
    # Remove trailing newlines and add new section
    existing_content = existing_content.rstrip()
    
    # Add new failures section with detailed format
    extraction_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    new_section = f"""

=== NEW FAILURES FROM ENHANCED COPIER ===
Extracted: {extraction_time}
Total new failures: {len(new_failures)}
Format: [Attempt Time] Filepath - Error Details

"""
    
    for failure in new_failures:
        new_section += f"[{failure['attempt_time']}] {failure['file_path']} - {failure['error_details']}\n"
    
    new_section += f"""

=== SUMMARY FOR MANUAL COPYING ===
Copy these {len(new_failures)} files manually from source to destination:

"""
    
    # Add clean list for easy copying
    for failure in new_failures:
        new_section += f"{failure['file_path']}\n"
    
    # Write updated content
    with open(failed_files_txt, 'w', encoding='utf-8') as f:
        f.write(existing_content + new_section)
    
    return len(new_failures)

def main():
    log_file = "enhanced_copier_d4ads.out"
    failed_files_txt = "failed_files_to_copy_manually.txt"
    
    print(f"📋 Extracting failed files from {log_file}...")
    
    # Extract new failures with timestamps
    new_failures = extract_failed_files_from_log(log_file)
    print(f"📄 Found {len(new_failures)} new failed files with timestamps")
    
    if new_failures:
        # Show sample of what was found
        print(f"\n📝 Sample failures found:")
        for i, failure in enumerate(new_failures[:3]):
            print(f"   {i+1}. [{failure['attempt_time']}] {failure['file_path']}")
        if len(new_failures) > 3:
            print(f"   ... and {len(new_failures) - 3} more")
        
        # Add to failed files list
        print(f"\n📝 Appending to {failed_files_txt}...")
        added_count = append_to_failed_files_list(failed_files_txt, new_failures)
        
        print(f"✅ Added {added_count} new failures to failed files list")
        print(f"📋 Updated failed files list now contains:")
        print(f"   - 139 original failures")
        print(f"   - {added_count} new failures")
        print(f"   - {139 + added_count} total files to copy manually")
        
        print(f"\n📄 The failed files list includes:")
        print(f"   ✅ Timestamps of when each file failed")
        print(f"   ✅ Full file paths for manual copying") 
        print(f"   ✅ Error details for troubleshooting")
        print(f"   ✅ Clean summary list for easy reference")
    else:
        print("No new failures found in log")

if __name__ == "__main__":
    main()