#!/usr/bin/env python3
"""
Excel Log Converter - Convert JSON logs and migration plans to Excel format
Provides human-readable Excel files for team review and production documentation
"""

import json
import pandas as pd
from datetime import datetime
import os
import glob

class ExcelLogConverter:
    def __init__(self):
        self.timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    
    def convert_led_file_mover_logs(self):
        """Convert LEDFileMover JSON logs to Excel format"""
        print("🔍 Converting LEDFileMover logs to Excel...")
        
        # Find all LEDFileMover JSON log files
        log_files = {
            "moved_files_database.json": "Moved Files Database",
            "move_audit_trail.json": "Move Audit Trail", 
            "archived_folders_registry.json": "Archived Folders Registry"
        }
        
        excel_file = f"LEDFileMover_Logs_{self.timestamp}.xlsx"
        
        with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
            summary_data = []
            
            for json_file, sheet_name in log_files.items():
                if os.path.exists(json_file):
                    print(f"  📄 Processing {json_file}...")
                    
                    try:
                        with open(json_file, 'r') as f:
                            data = json.load(f)
                        
                        if json_file == "moved_files_database.json":
                            df = self.convert_moved_files_database(data)
                        elif json_file == "move_audit_trail.json":
                            df = self.convert_move_audit_trail(data)
                        elif json_file == "archived_folders_registry.json":
                            df = self.convert_archived_folders(data)
                        
                        # Write to Excel sheet
                        df.to_excel(writer, sheet_name=sheet_name, index=False)
                        
                        # Add to summary
                        summary_data.append({
                            "Log File": json_file,
                            "Sheet Name": sheet_name,
                            "Records": len(df),
                            "Status": "✅ Converted"
                        })
                        
                    except Exception as e:
                        print(f"  ❌ Error processing {json_file}: {e}")
                        summary_data.append({
                            "Log File": json_file,
                            "Sheet Name": sheet_name,
                            "Records": 0,
                            "Status": f"❌ Error: {e}"
                        })
                else:
                    print(f"  ⚠️ File not found: {json_file}")
                    summary_data.append({
                        "Log File": json_file,
                        "Sheet Name": sheet_name,
                        "Records": 0,
                        "Status": "⚠️ File not found"
                    })
            
            # Create summary sheet
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name="Summary", index=False)
        
        print(f"✅ LEDFileMover logs converted to: {excel_file}")
        return excel_file
    
    def convert_moved_files_database(self, data):
        """Convert moved files database to DataFrame"""
        records = []
        
        for file_id, file_info in data.items():
            records.append({
                "File ID": file_id,
                "Original Name": file_info.get("original_name", ""),
                "Source Path": file_info.get("source_path", ""),
                "Destination Path": file_info.get("destination_path", ""),
                "Move Status": file_info.get("move_status", ""),
                "Move Timestamp": file_info.get("move_timestamp", ""),
                "File Size (bytes)": file_info.get("file_size", 0),
                "File Size (MB)": round(file_info.get("file_size", 0) / (1024*1024), 2),
                "Operation Type": file_info.get("operation_type", ""),
                "Source Drive ID": file_info.get("source_drive_id", ""),
                "Dest Drive ID": file_info.get("dest_drive_id", "")
            })
        
        return pd.DataFrame(records)
    
    def convert_move_audit_trail(self, data):
        """Convert move audit trail to DataFrame"""
        records = []
        
        for entry in data:
            records.append({
                "Timestamp": entry.get("timestamp", ""),
                "Operation": entry.get("operation", ""),
                "File Name": entry.get("file_name", ""),
                "Source Path": entry.get("source_path", ""),
                "Destination Path": entry.get("destination_path", ""),
                "Status": entry.get("status", ""),
                "File ID": entry.get("file_id", ""),
                "File Size (bytes)": entry.get("file_size", 0),
                "File Size (MB)": round(entry.get("file_size", 0) / (1024*1024), 2),
                "Duration (seconds)": entry.get("duration_seconds", 0),
                "Error Message": entry.get("error_message", ""),
                "Folder": entry.get("folder", ""),
                "Archive Reason": entry.get("archive_reason", "")
            })
        
        return pd.DataFrame(records)
    
    def convert_archived_folders(self, data):
        """Convert archived folders registry to DataFrame"""
        records = []
        
        for folder_path, folder_info in data.items():
            records.append({
                "Folder Path": folder_path,
                "Archive Status": folder_info.get("archived", False),
                "Archive Reason": folder_info.get("archive_reason", ""),
                "Files Count": folder_info.get("file_count", 0),
                "Total Size (bytes)": folder_info.get("total_size_bytes", 0),
                "Total Size (MB)": round(folder_info.get("total_size_bytes", 0) / (1024*1024), 2),
                "Total Size (GB)": round(folder_info.get("total_size_bytes", 0) / (1024*1024*1024), 2),
                "Last Check": folder_info.get("last_check", ""),
                "Oldest File Date": folder_info.get("oldest_file_date", ""),
                "Newest File Date": folder_info.get("newest_file_date", ""),
                "Archive Decision Date": folder_info.get("archive_decision_date", "")
            })
        
        return pd.DataFrame(records)
    
    def convert_migration_plan_json(self, json_file_path):
        """Convert LEDMigrationPlanner JSON to Excel format"""
        print(f"🔍 Converting migration plan to Excel: {json_file_path}")
        
        try:
            with open(json_file_path, 'r') as f:
                plan_data = json.load(f)
            
            # Extract base filename for Excel file
            base_name = os.path.splitext(os.path.basename(json_file_path))[0]
            excel_file = f"{base_name}_Excel_{self.timestamp}.xlsx"
            
            with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
                
                # Sheet 1: Migration Plan Summary
                summary_data = plan_data.get('migration_plan', {})
                summary_df = pd.DataFrame([{
                    "Generated Timestamp": summary_data.get('generated_timestamp', ''),
                    "Archive Threshold Date": summary_data.get('archive_threshold_date', ''),
                    "Source Site": summary_data.get('source_site', ''),
                    "Destination Site": summary_data.get('destination_site', ''),
                    "Total Actions": summary_data.get('total_actions', 0),
                    "Files to Move": summary_data.get('files_to_move', 0),
                    "Files to Archive": summary_data.get('files_to_archive', 0),
                    "Folders to Archive": summary_data.get('folders_to_archive', 0),
                    "Folders Processed": summary_data.get('folders_processed', 0),
                    "Total File Size (GB)": summary_data.get('total_file_size_gb', 0),
                    "Move File Size (GB)": summary_data.get('move_file_size_gb', 0),
                    "Archive File Size (GB)": summary_data.get('archive_file_size_gb', 0),
                    "Total File Size (bytes)": summary_data.get('total_file_size_bytes', 0),
                    "Move File Size (bytes)": summary_data.get('move_file_size_bytes', 0),
                    "Archive File Size (bytes)": summary_data.get('archive_file_size_bytes', 0)
                }])
                summary_df.to_excel(writer, sheet_name="Migration Summary", index=False)
                
                # Sheet 2: All Actions (Files and Folders)
                actions = plan_data.get('actions', [])
                actions_records = []
                
                for action in actions:
                    actions_records.append({
                        "Type": action.get('type', ''),
                        "Name": action.get('name', ''),
                        "Source Path": action.get('source_path', ''),
                        "Destination Path": action.get('dest_path', ''),
                        "Action": action.get('action', ''),
                        "Archived": action.get('archived', False),
                        "Archive Reason": action.get('archive_reason', ''),
                        "File Size (bytes)": action.get('file_size', 0),
                        "File Size (MB)": round(action.get('file_size', 0) / (1024*1024), 2) if action.get('file_size') else 0,
                        "File Size (GB)": round(action.get('file_size', 0) / (1024*1024*1024), 3) if action.get('file_size') else 0,
                        "Last Modified": action.get('last_modified', ''),
                        "File ID": action.get('file_id', ''),
                        "Parent Folder": action.get('parent_folder', ''),
                        "Is Old File": action.get('is_old_file', False),
                        "Contains Files": action.get('contains_files', 0),
                        "Contains Subfolders": action.get('contains_subfolders', 0)
                    })
                
                actions_df = pd.DataFrame(actions_records)
                actions_df.to_excel(writer, sheet_name="All Actions", index=False)
                
                # Sheet 3: Files to Move
                files_to_move = [action for action in actions if action.get('type') == 'file' and action.get('action') == 'move']
                if files_to_move:
                    move_records = []
                    for action in files_to_move:
                        move_records.append({
                            "File Name": action.get('name', ''),
                            "Source Path": action.get('source_path', ''),
                            "Destination Path": action.get('dest_path', ''),
                            "File Size (MB)": round(action.get('file_size', 0) / (1024*1024), 2),
                            "Last Modified": action.get('last_modified', ''),
                            "Parent Folder": action.get('parent_folder', ''),
                            "File ID": action.get('file_id', '')
                        })
                    
                    move_df = pd.DataFrame(move_records)
                    move_df.to_excel(writer, sheet_name="Files to Move", index=False)
                
                # Sheet 4: Files to Archive
                files_to_archive = [action for action in actions if action.get('type') == 'file' and action.get('action') == 'archive']
                if files_to_archive:
                    archive_records = []
                    for action in files_to_archive:
                        archive_records.append({
                            "File Name": action.get('name', ''),
                            "Source Path": action.get('source_path', ''),
                            "Archive Reason": action.get('archive_reason', ''),
                            "File Size (MB)": round(action.get('file_size', 0) / (1024*1024), 2),
                            "Last Modified": action.get('last_modified', ''),
                            "Parent Folder": action.get('parent_folder', ''),
                            "Is Old File": action.get('is_old_file', False),
                            "File ID": action.get('file_id', '')
                        })
                    
                    archive_df = pd.DataFrame(archive_records)
                    archive_df.to_excel(writer, sheet_name="Files to Archive", index=False)
                
                # Sheet 5: Folders Summary
                folders = [action for action in actions if action.get('type') == 'folder']
                if folders:
                    folder_records = []
                    for action in folders:
                        folder_records.append({
                            "Folder Name": action.get('name', ''),
                            "Source Path": action.get('source_path', ''),
                            "Destination Path": action.get('dest_path', ''),
                            "Action": action.get('action', ''),
                            "Archived": action.get('archived', False),
                            "Archive Reason": action.get('archive_reason', ''),
                            "Contains Files": action.get('contains_files', 0),
                            "Contains Subfolders": action.get('contains_subfolders', 0)
                        })
                    
                    folders_df = pd.DataFrame(folder_records)
                    folders_df.to_excel(writer, sheet_name="Folders Summary", index=False)
            
            print(f"✅ Migration plan converted to Excel: {excel_file}")
            return excel_file
            
        except Exception as e:
            print(f"❌ Error converting migration plan: {e}")
            return None

def main():
    converter = ExcelLogConverter()
    
    print("📊 Excel Log Converter")
    print("=" * 50)
    
    # Convert LEDFileMover logs
    print("\n1. Converting LEDFileMover logs...")
    mover_excel = converter.convert_led_file_mover_logs()
    
    # Look for migration plan JSON files
    print("\n2. Looking for migration plan files...")
    plan_files = glob.glob("PRODUCTION_Documents_Plan_*.json")
    
    if plan_files:
        for plan_file in plan_files:
            print(f"  📄 Found: {plan_file}")
            converter.convert_migration_plan_json(plan_file)
    else:
        print("  ⚠️ No migration plan files found yet")
        print("  💡 Run this script again when the background migration planner completes")
    
    print("\n🎉 Excel conversion completed!")
    print("📁 Excel files are ready for team review and production documentation")

if __name__ == "__main__":
    main()