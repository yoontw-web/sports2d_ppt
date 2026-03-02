import os
import shutil
import re

source_base = r'C:\Users\yto11\Desktop\sports2d\output'
dest_base = r'C:\Users\yto11\Desktop\sports2d_PPT\input'

# 1. Clear Destination Folders (student_1 to student_35)
print("--- Cleaning Destination Folders ---")
if os.path.exists(dest_base):
    for item in os.listdir(dest_base):
        # Match student_1, student_2, ..., student_35
        if re.match(r'student_\d+$', item):
            dest_dir = os.path.join(dest_base, item)
            if os.path.isdir(dest_dir):
                # Delete all files and subdirectories in this folder
                for filename in os.listdir(dest_dir):
                    file_path = os.path.join(dest_dir, filename)
                    try:
                        if os.path.isfile(file_path) or os.path.islink(file_path):
                            os.unlink(file_path)
                        elif os.path.isdir(file_path):
                            shutil.rmtree(file_path)
                    except Exception as e:
                        print(f'Failed to delete {file_path}. Reason: {e}')
                print(f"Cleared: {item}")

# 2. Copy Files
print("\n--- Copying Files ---")
def get_dest_folder_name(source_folder_name):
    # Match student1_... -> student_1
    match = re.match(r'student(\d+)_', source_folder_name)
    if match:
        num = match.group(1)
        return f'student_{num}'
    return None

if not os.path.exists(source_base):
    print(f"Source base not found: {source_base}")
    exit(1)

folders = os.listdir(source_base)
for folder in folders:
    source_folder_path = os.path.join(source_base, folder)
    if not os.path.isdir(source_folder_path):
        continue
    
    dest_name = get_dest_folder_name(folder)
    if not dest_name:
        continue
        
    # Only process up to student_35 if needed, or all matching students
    # User said "student1~35", so we assume the output has these.
    
    dest_folder_path = os.path.join(dest_base, dest_name)
    if not os.path.exists(dest_folder_path):
        os.makedirs(dest_folder_path)

    # Look into the subfolder studentN_TIMESTAMP_Sports2D
    # The output structure is typically: output/student1_.../student1_..._Sports2D/files...
    subfolders = [f for f in os.listdir(source_folder_path) if os.path.isdir(os.path.join(source_folder_path, f)) and 'Sports2D' in f]
    
    for sub in subfolders:
        sub_path = os.path.join(source_folder_path, sub)
        files = os.listdir(sub_path)
        
        for file in files:
            source_file = os.path.join(sub_path, file)
            lower_file = file.lower()
            
            should_copy = False
            
            # 1. Video file (*.mp4)
            if lower_file.endswith('.mp4'):
                should_copy = True
            
            # 2. MOT file (*.mot)
            elif lower_file.endswith('.mot'):
                should_copy = True
            
            # 3. TRC file (m unit only)
            # MUST contain '_m_' and end with '.trc'
            elif lower_file.endswith('.trc'):
                if '_m_' in lower_file:
                    should_copy = True
                else:
                    # Likely px unit, skip
                    pass
            
            if should_copy:
                dest_file = os.path.join(dest_folder_path, file)
                shutil.copy2(source_file, dest_file)
                print(f"[{dest_name}] Copied: {file}")

print("\nProcessing Complete.")
