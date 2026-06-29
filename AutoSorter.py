import os
import shutil
import tkinter as tk
from tkinter import filedialog, messagebox

# --- CONFIGURATION ---
# Define your categories and the file extensions that belong in them.
folders_and_extensions = {
    "Images": [".jpg", ".jpeg", ".png", ".gif", ".svg", ".bmp"],
    "Documents": [".pdf", ".doc", ".docx", ".txt", ".xlsx", ".csv", ".pptx"],
    "Videos": [".mp4", ".mkv", ".mov", ".avi"],
    "Audio": [".mp3", ".wav", ".flac", ".m4a"],
    "Archives": [".zip", ".tar", ".gz", ".rar", ".7z"],
    "Installers": [".exe", ".msi", ".dmg", ".pkg"],
}

def sort_files(source_folder):
    files_moved = 0
    
    # Loop through every item in the selected folder
    for filename in os.listdir(source_folder):
        file_path = os.path.join(source_folder, filename)

        # Skip if it's a directory
        if os.path.isdir(file_path):
            continue

        # Extract the file extension
        _, file_extension = os.path.splitext(filename)
        file_extension = file_extension.lower()

        moved = False

        # Check which category the extension belongs to
        for folder_name, extensions in folders_and_extensions.items():
            if file_extension in extensions:
                destination_folder = os.path.join(source_folder, folder_name)
                
                # Create category folder if it doesn't exist
                if not os.path.exists(destination_folder):
                    os.makedirs(destination_folder)

                # Move the file
                shutil.move(file_path, os.path.join(destination_folder, filename))
                files_moved += 1
                moved = True
                break
        
        # Catch-all for uncategorized files
        if not moved and file_extension != "":
            other_folder = os.path.join(source_folder, "Other")
            if not os.path.exists(other_folder):
                os.makedirs(other_folder)
            shutil.move(file_path, os.path.join(other_folder, filename))
            files_moved += 1

    return files_moved

def browse_and_sort():
    # Open a folder selection dialog
    selected_folder = filedialog.askdirectory(title="Select a Folder to Sort")
    
    # If the user selected a folder (didn't click cancel)
    if selected_folder:
        try:
            # Update the status label
            status_label.config(text="Sorting in progress...", fg="blue")
            root.update()
            
            # Run the sorting function
            total_moved = sort_files(selected_folder)
            
            # Show a success popup
            messagebox.showinfo("Success!", f"Successfully sorted {total_moved} files\nin:\n{selected_folder}")
            status_label.config(text="Waiting for a folder...", fg="black")
            
        except Exception as e:
            # Show an error popup if something goes wrong
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
            status_label.config(text="Error occurred.", fg="red")

# --- GUI SETUP ---
# Create the main window
root = tk.Tk()
root.title("Auto File Sorter")
root.geometry("350x200")
root.eval('tk::PlaceWindow . center') # Centers the window on your screen

# Add UI Elements
title_label = tk.Label(root, text="Select a folder to organize its files.", font=("Helvetica", 12))
title_label.pack(pady=20)

sort_button = tk.Button(root, text="Choose Folder & Sort", command=browse_and_sort, font=("Helvetica", 11, "bold"), bg="#4CAF50", fg="white", padx=10, pady=5)
sort_button.pack(pady=10)

status_label = tk.Label(root, text="Waiting for a folder...", font=("Helvetica", 9), fg="gray")
status_label.pack(pady=10)

# Run the application
if __name__ == "__main__":
    root.mainloop()