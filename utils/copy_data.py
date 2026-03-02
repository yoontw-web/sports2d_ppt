import os
import shutil
import re

source_base = r'C:\Users\yto11\Desktop\sports2d\output'
dest_base = r'C:\Users\yto11\Desktop\sports2d_PPT\input'

# Ensure destination mapping student1 -> student_1
def get_dest_folder(source_folder_name):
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
    
    dest_name = get_dest_folder(folder)
    if not dest_name:
        continue
    
    dest_folder_path = os.path.join(dest_base, dest_name)
    if not os.path.exists(dest_folder_path):
        os.makedirs(dest_folder_path)
        print(f"Created destination: {dest_folder_path}")

    # Look into the subfolder studentN_TIMESTAMP_Sports2D
    subfolders = [f for f in os.listdir(source_folder_path) if os.path.isdir(os.path.join(source_folder_path, f)) and 'Sports2D' in f]
    
    for sub in subfolders:
        sub_path = os.path.join(source_folder_path, sub)
        files = os.listdir(sub_path)
        
        for file in files:
            # 1. Video file (*.mp4)
            # 2. MOT file (*.mot)
            # 3. TRC file (m unit, not px) - contains '_m_' and ends with '.trc'
            source_file = os.path.join(sub_path, file)
            
            should_copy = False
            if file.lower().endswith('.mp4'):
                should_copy = True
            elif file.lower().endswith('.mot'):
                should_copy = True
            elif file.lower().endswith('.trc') and '_m_' in file.lower():
                should_copy = True
            
            if should_copy:
                dest_file = os.path.join(dest_folder_path, file)
                shutil.copy2(source_file, dest_file)
                print(f"Copied {file} to {dest_name}")

print("File transfer complete.")
