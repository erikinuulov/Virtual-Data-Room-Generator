import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import os
import sys
import subprocess
import hashlib
import pandas as pd
from shutil import copy2
import threading
from pathlib import Path
import queue
import time
import logging
from datetime import datetime


def install_required_packages():
    """Install required packages if they're not already installed"""
    required_packages = ['pandas', 'xlsxwriter', 'pywin32']
    for package in required_packages:
        try:
            if package == 'pywin32':
                try:
                    import win32api
                    import win32file
                except ImportError:
                    print(f"Installing {package}...")
                    subprocess.check_call([sys.executable, "-m", "pip", "install", package])
            else:
                __import__(package)
        except ImportError:
            print(f"Installing {package}...")
            subprocess.check_call([sys.executable, "-m", "pip", "install", package])

    # After installation, try importing again
    try:
        import win32api
        import win32file
    except ImportError:
        print("Warning: Unable to import win32api. Using alternative file handling method.")
        global win32api, win32file
        win32api = None
        win32file = None


class VDRCreator(tk.Tk):
    def __init__(self):
        super().__init__()

        # First, ensure required packages are installed
        install_required_packages()

        # Initialize main window
        self.title("VDR Creator")
        self.geometry("1000x800")

        # Initialize class variables
        self.input_directories = []
        self.output_directory = None
        self.file_collection = []
        self.progress_queue = queue.Queue()
        self.processing = False
        self.log_file = None

        # Setup logging
        self.setup_logging()

        # Create UI elements
        self.create_widgets()

        # Start progress update thread
        self.update_progress()

    def setup_logging(self):
        """Setup logging configuration"""
        logging.basicConfig(
            level=logging.INFO,
            format='%(asctime)s - %(levelname)s - %(message)s',
            handlers=[
                logging.StreamHandler(),
                logging.FileHandler('vdr_creator.log')
            ]
        )

    def create_widgets(self):
        """Create and arrange all GUI elements"""
        # Create main frame with padding
        self.main_frame = ttk.Frame(self, padding="10")
        self.main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))

        # Configure grid weight
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self.main_frame.grid_columnconfigure(0, weight=1)

        # Create sub-frames
        self.create_directory_selection_frame()
        self.create_directory_display_frame()
        self.create_output_selection_frame()
        self.create_progress_frame()
        self.create_log_display_frame()

    def create_directory_selection_frame(self):
        """Create frame for directory selection"""
        self.dir_frame = ttk.LabelFrame(self.main_frame, text="Directory Selection", padding="5")
        self.dir_frame.grid(row=0, column=0, pady=5, sticky=(tk.W, tk.E))

        self.input_btn = ttk.Button(
            self.dir_frame,
            text="Add Input Directory",
            command=self.select_input_directories
        )
        self.input_btn.grid(row=0, column=0, pady=5, padx=5)

        self.clear_btn = ttk.Button(
            self.dir_frame,
            text="Clear Input Directories",
            command=self.clear_input_directories
        )
        self.clear_btn.grid(row=0, column=1, pady=5, padx=5)

    def create_directory_display_frame(self):
        """Create frame for displaying selected directories"""
        self.dir_frame_scroll = ttk.LabelFrame(self.main_frame, text="Selected Directories", padding="5")
        self.dir_frame_scroll.grid(row=1, column=0, pady=5, sticky=(tk.W, tk.E))
        self.dir_frame_scroll.grid_columnconfigure(0, weight=1)

        self.dir_display = tk.Text(self.dir_frame_scroll, height=5, width=70)
        self.dir_scrollbar = ttk.Scrollbar(self.dir_frame_scroll, orient="vertical",
                                           command=self.dir_display.yview)
        self.dir_display.configure(yscrollcommand=self.dir_scrollbar.set)

        self.dir_display.grid(row=0, column=0, sticky=(tk.W, tk.E))
        self.dir_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

    def create_output_selection_frame(self):
        """Create frame for output directory selection"""
        self.output_frame = ttk.LabelFrame(self.main_frame, text="Output Location", padding="5")
        self.output_frame.grid(row=2, column=0, pady=5, sticky=(tk.W, tk.E))
        self.output_frame.grid_columnconfigure(0, weight=1)

        self.output_entry = ttk.Entry(self.output_frame)
        self.output_entry.grid(row=0, column=0, padx=5, pady=5, sticky=(tk.W, tk.E))

        self.output_btn = ttk.Button(
            self.output_frame,
            text="Browse...",
            command=self.select_output_directory
        )
        self.output_btn.grid(row=0, column=1, pady=5, padx=5)

    def create_progress_frame(self):
        """Create frame for progress bar and status"""
        self.progress_frame = ttk.LabelFrame(self.main_frame, text="Progress", padding="5")
        self.progress_frame.grid(row=3, column=0, pady=5, sticky=(tk.W, tk.E))
        self.progress_frame.grid_columnconfigure(0, weight=1)

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(
            self.progress_frame,
            variable=self.progress_var,
            maximum=100
        )
        self.progress_bar.grid(row=0, column=0, pady=5, sticky=(tk.W, tk.E))

        self.status_label = ttk.Label(self.progress_frame, text="Ready")
        self.status_label.grid(row=1, column=0, pady=5)

        self.start_btn = ttk.Button(
            self.progress_frame,
            text="Start Processing",
            command=self.start_processing
        )
        self.start_btn.grid(row=2, column=0, pady=5)

    def create_log_display_frame(self):
        """Create frame for log display"""
        self.log_frame = ttk.LabelFrame(self.main_frame, text="Processing Log", padding="5")
        self.log_frame.grid(row=4, column=0, pady=5, sticky=(tk.W, tk.E))
        self.log_frame.grid_columnconfigure(0, weight=1)

        self.log_display = tk.Text(self.log_frame, height=10, width=70)
        self.log_scrollbar = ttk.Scrollbar(self.log_frame, orient="vertical",
                                           command=self.log_display.yview)
        self.log_display.configure(yscrollcommand=self.log_scrollbar.set)

        self.log_display.grid(row=0, column=0, sticky=(tk.W, tk.E))
        self.log_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))

    def create_copyright_statement(self):
        self.copyright_statement = ttk.Label(text="Copyright 2025 Dongha Kim. Reach me at erikinuulov@outlook.com for inquiries.", font=("Times New Roman", 10, "normal"))
        self.copyright_statement.grid(row=5, column = 0)

    def select_input_directories(self):
        """Allow user to select input directories"""
        directory = filedialog.askdirectory(
            title='Select Input Directory',
            mustexist=True
        )
        if directory:
            if directory not in self.input_directories:
                self.input_directories.append(directory)
                self.update_directory_display()
                logging.info(f"Added input directory: {directory}")
            else:
                messagebox.showwarning("Warning", "This directory has already been added!")

    def clear_input_directories(self):
        """Clear all selected input directories"""
        self.input_directories = []
        self.update_directory_display()
        logging.info("Cleared all input directories")

    def select_output_directory(self):
        """Allow user to select output directory"""
        directory = filedialog.askdirectory(
            title='Select Output Directory',
            mustexist=True
        )
        if directory:
            self.output_directory = directory
            self.output_entry.delete(0, tk.END)
            self.output_entry.insert(0, directory)
            logging.info(f"Selected output directory: {directory}")

    def update_directory_display(self):
        """Update the text display with selected directories"""
        self.dir_display.delete(1.0, tk.END)
        if not self.input_directories:
            self.dir_display.insert(tk.END, "No directories selected\n")
        else:
            for directory in self.input_directories:
                self.dir_display.insert(tk.END, f"{directory}\n")

    def update_log_display(self, message):
        """Update the log display with new message"""
        self.log_display.insert(tk.END, f"{message}\n")
        self.log_display.see(tk.END)

    def get_long_path_name(self, short_path):
        """Convert short path to long path and handle extended-length paths"""
        try:
            # Normalize path separators
            normalized_path = os.path.normpath(short_path)
            abs_path = os.path.abspath(normalized_path)

            if os.name == 'nt':  # Windows system
                # Convert forward slashes to backslashes
                abs_path = abs_path.replace('/', '\\')

                if not abs_path.startswith('\\\\?\\'):
                    if abs_path.startswith('\\\\'):
                        abs_path = '\\\\?\\UNC\\' + abs_path[2:]
                    else:
                        abs_path = '\\\\?\\' + abs_path

            return abs_path
        except Exception as e:
            logging.error(f"Error converting path: {str(e)}")
            return short_path

    def safe_file_operations(self, filepath):
        """Safely handle file operations with long paths"""
        try:
            long_path = self.get_long_path_name(filepath)
            return os.path.exists(long_path), long_path
        except Exception as e:
            logging.error(f"Error checking file: {filepath} - {str(e)}")
            return False, filepath

    def calculate_file_hash(self, filepath):
        """Calculate MD5 hash of a file with detailed logging"""
        try:
            long_path = self.get_long_path_name(filepath)

            if not os.path.exists(long_path):
                logging.error(f"File not found: {filepath}")
                return None

            file_size = os.path.getsize(long_path)
            log_message = f"\nProcessing file: {filepath}\nSize: {file_size:,} bytes"
            logging.info(log_message)
            self.update_log_display(log_message)

            if file_size == 0:
                log_message = "Empty file found - skipping"
                logging.warning(log_message)
                self.update_log_display(log_message)
                return None

            md5_hash = hashlib.md5()
            with open(long_path, 'rb') as f:
                for byte_block in iter(lambda: f.read(8192), b""):
                    md5_hash.update(byte_block)

            file_hash = md5_hash.hexdigest()
            log_message = f"Generated MD5 hash: {file_hash}"
            logging.info(log_message)
            self.update_log_display(log_message)

            return file_hash

        except Exception as e:
            error_message = f"Error calculating hash for {filepath}: {str(e)}"
            logging.error(error_message)
            self.update_log_display(error_message)
            return None

    def verify_duplicate(self, file1_path, file2_path, chunk_size=8192):
        """Verify if two files are identical by comparing content"""
        try:
            long_path1 = self.get_long_path_name(file1_path)
            long_path2 = self.get_long_path_name(file2_path)

            if os.path.getsize(long_path1) != os.path.getsize(long_path2):
                log_message = "Files have different sizes - not duplicates"
                logging.info(log_message)
                self.update_log_display(log_message)
                return False

            with open(long_path1, 'rb') as f1, open(long_path2, 'rb') as f2:
                while True:
                    chunk1 = f1.read(chunk_size)
                    chunk2 = f2.read(chunk_size)

                    if chunk1 != chunk2:
                        log_message = "Content verification failed - not duplicates"
                        logging.info(log_message)
                        self.update_log_display(log_message)
                        return False
                    if not chunk1:  # EOF
                        log_message = "Content verification successful - confirmed duplicates"
                        logging.info(log_message)
                        self.update_log_display(log_message)
                        return True

        except Exception as e:
            error_message = f"Error comparing files: {str(e)}"
            logging.error(error_message)
            self.update_log_display(error_message)
            return False

    def process_files(self):
        """Main file processing logic with enhanced logging and error handling"""
        try:
            total_files = 0
            processed_files = 0
            successful_files = 0
            failed_files = 0
            file_number = 1
            hash_dict = {}  # Store unique files
            duplicate_pairs = []  # Store duplicate file pairs
            error_files = []  # Store files that had errors

            # Convert output directory to long path format
            self.output_directory = self.get_long_path_name(self.output_directory)

            # Create timestamp for this processing session
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

            # Count total files
            self.progress_queue.put((0, "Counting files..."))
            for directory in self.input_directories:
                for root, _, files in os.walk(directory):
                    total_files += len(files)

            log_message = f"Found total of {total_files} files to process"
            logging.info(log_message)
            self.update_log_display(log_message)

            # Process each file
            for directory in self.input_directories:
                for root, _, files in os.walk(directory):
                    for file in files:
                        try:
                            filepath = os.path.join(root, file)
                            processed_files += 1
                            progress = (processed_files / total_files) * 80

                            self.progress_queue.put((progress, f"Processing: {file}"))

                            # Check if file exists and get long path
                            file_exists, long_path = self.safe_file_operations(filepath)
                            if not file_exists:
                                error_message = f"File not found or inaccessible: {filepath}"
                                logging.error(error_message)
                                self.update_log_display(error_message)
                                error_files.append((filepath, "File not found"))
                                failed_files += 1
                                continue

                            # Calculate file hash
                            file_hash = self.calculate_file_hash(long_path)
                            if file_hash is None:
                                error_files.append((filepath, "Hash calculation failed"))
                                failed_files += 1
                                continue

                            # Check for duplicates
                            if file_hash in hash_dict:
                                # Handle potential duplicate
                                try:
                                    original_file = hash_dict[file_hash]
                                    log_message = f"\nPotential duplicate found:\nOriginal: {original_file[1]}\nDuplicate: {filepath}\nHash: {file_hash}"
                                    logging.info(log_message)
                                    self.update_log_display(log_message)

                                    if self.verify_duplicate(original_file[1], long_path):
                                        duplicate_pairs.append({
                                            'original_path': original_file[1],
                                            'duplicate_path': filepath,
                                            'file_size': os.path.getsize(long_path),
                                            'hash': file_hash
                                        })
                                    else:
                                        # Hash collision - treat as unique file
                                        hash_dict[file_hash + '_conflict'] = [
                                            file_number,
                                            filepath,
                                            file,
                                            [file],
                                            Path(root).parts
                                        ]
                                        file_number += 1
                                except Exception as e:
                                    error_message = f"Error processing potential duplicate: {filepath} - {str(e)}"
                                    logging.error(error_message)
                                    self.update_log_display(error_message)
                                    error_files.append((filepath, "Duplicate verification failed"))
                                    failed_files += 1
                                    continue
                            else:
                                # New unique file
                                hash_dict[file_hash] = [
                                    file_number,
                                    filepath,
                                    file,
                                    [file],
                                    Path(root).parts
                                ]
                                file_number += 1
                                successful_files += 1

                        except Exception as e:
                            error_message = f"Error processing file {filepath}: {str(e)}"
                            logging.error(error_message)
                            self.update_log_display(error_message)
                            error_files.append((filepath, str(e)))
                            failed_files += 1
                            continue

            # Copy unique files (use 10% of progress bar)
            copied_files, failed_copies = self.copy_unique_files(hash_dict)

            # Create Excel report (final 10% of progress bar)
            self.create_excel_report(hash_dict, duplicate_pairs, error_files)

            # Print final summary
            summary = f"""
            {'=' * 50}
            FINAL PROCESSING SUMMARY
            {'=' * 50}
            Total files analyzed: {total_files}
            Successfully processed: {successful_files}
            Failed to process: {failed_files}
            Unique files found: {len(hash_dict)}
            Duplicate files found: {len(duplicate_pairs)}
            Successfully copied: {copied_files}
            Failed to copy: {len(failed_copies)}
            {'=' * 50}

            PROCESSING ERRORS:
            {'-' * 30}
            """
            if error_files:
                for filepath, error in error_files:
                    summary += f"\nFile: {filepath}\nError: {error}\n{'-' * 30}"
            else:
                summary += "\nNo processing errors encountered."

            summary += f"\n\nCOPY ERRORS:\n{'-' * 30}"
            if failed_copies:
                for filepath, error in failed_copies:
                    summary += f"\nFile: {filepath}\nError: {error}\n{'-' * 30}"
            else:
                summary += "\nNo copy errors encountered."

            logging.info(summary)
            self.update_log_display(summary)

            # Set progress to 100% and update status
            self.progress_queue.put((100, "Processing completed successfully!"))

        except Exception as e:
            error_message = f"Critical error during processing: {str(e)}"
            logging.error(error_message)
            self.progress_queue.put((0, error_message))
            messagebox.showerror("Error", error_message)
        finally:
            self.start_btn.config(state='normal')

    def safe_file_copy(self, source, destination):
        """Safely copy file handling long paths"""
        try:
            # Normalize and convert paths
            source_long = self.get_long_path_name(source)
            dest_long = self.get_long_path_name(destination)

            # Ensure destination directory exists
            os.makedirs(os.path.dirname(dest_long), exist_ok=True)

            # Attempt copy using different methods
            try:
                if 'win32file' in globals() and win32file is not None:
                    win32file.CopyFile(source_long, dest_long, 0)
                else:
                    copy2(source_long, dest_long)
                return True, None
            except Exception as e:
                # Fallback to regular copy if win32file fails
                try:
                    copy2(source, destination)
                    return True, None
                except Exception as e2:
                    return False, str(e2)

        except Exception as e:
            return False, str(e)

    def copy_unique_files(self, hash_dict):
        """Copy unique files to output directory with error handling"""
        try:
            self.progress_queue.put((80, "Copying unique files..."))  # Start at 80%
            total_files = len(hash_dict)
            copied_files = 0
            failed_copies = []

            for idx, (file_hash, details) in enumerate(hash_dict.items(), 1):
                try:
                    # Calculate progress from 80% to 90%
                    progress = 80 + (idx / total_files) * 10
                    file_number, filepath, filename, _, _ = details

                    # Create destination path
                    destination = os.path.join(self.output_directory, f"{file_number}_{filename}")

                    # Copy file
                    self.progress_queue.put((progress, f"Copying: {filename}"))

                    log_message = f"\nCopying file {idx}/{total_files}:\nFrom: {filepath}\nTo: {destination}\nHash: {file_hash}"
                    logging.info(log_message)
                    self.update_log_display(log_message)

                    # Attempt to copy the file
                    success, error = self.safe_file_copy(filepath, destination)

                    if success:
                        copied_files += 1
                        log_message = "Copy successful"
                        logging.info(log_message)
                        self.update_log_display(log_message)
                    else:
                        failed_copies.append((filepath, error))
                        log_message = f"Copy failed: {error}"
                        logging.error(log_message)
                        self.update_log_display(log_message)

                except Exception as e:
                    failed_copies.append((filepath, str(e)))
                    log_message = f"Error copying file: {str(e)}"
                    logging.error(log_message)
                    self.update_log_display(log_message)
                    continue  # Continue with next file even if this one fails

            # Summary of copy operation
            summary = f"""
File Copy Summary:
Successfully copied: {copied_files}/{total_files} files
Failed copies: {len(failed_copies)}
"""
            if failed_copies:
                summary += "\nFailed Copy Details:\n"
                for failed_file, error in failed_copies:
                    summary += f"File: {failed_file}\nError: {error}\n{'-' * 30}\n"

            logging.info(summary)
            self.update_log_display(summary)

            return copied_files, failed_copies

        except Exception as e:
            error_message = f"Error in copy operation: {str(e)}"
            logging.error(error_message)
            self.update_log_display(error_message)
            return 0, [(None, error_message)]

    def create_excel_report(self, hash_dict, duplicate_pairs, error_files):
        """Create detailed Excel report of processed files"""
        try:
            self.progress_queue.put((90, "Creating Excel report..."))  # Start at 90%

            # Prepare data for unique files
            unique_files_data = []
            for file_hash, details in hash_dict.items():
                file_number, filepath, filename, alt_names, path_components = details
                unique_files_data.append({
                    'File Number': file_number,
                    'File Name': filename,
                    'Original Location': filepath,
                    'Path Components': ' > '.join(str(p) for p in path_components),
                    'Hash': file_hash
                })

            # Prepare data for duplicate files
            duplicate_files_data = []
            for pair in duplicate_pairs:
                duplicate_files_data.append({
                    'Original File': pair['original_path'],
                    'Duplicate File': pair['duplicate_path'],
                    'File Size': pair['file_size'],
                    'Hash': pair['hash']
                })

            # Prepare data for error files
            error_files_data = []
            for filepath, error in error_files:
                error_files_data.append({
                    'File Path': filepath,
                    'Error Description': error
                })

            # Create Excel writer
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            excel_path = os.path.join(self.output_directory, f'VDR_Report_{timestamp}.xlsx')

            log_message = f"\nCreating Excel report: {excel_path}"
            logging.info(log_message)
            self.update_log_display(log_message)

            # Create DataFrames
            unique_df = pd.DataFrame(unique_files_data)
            duplicate_df = pd.DataFrame(duplicate_files_data)
            error_df = pd.DataFrame(error_files_data)

            # Write to Excel with xlsxwriter
            with pd.ExcelWriter(excel_path, engine='xlsxwriter') as writer:
                # Write DataFrames
                unique_df.to_excel(writer, sheet_name='Unique Files', index=False)
                if not duplicate_df.empty:
                    duplicate_df.to_excel(writer, sheet_name='Duplicate Files', index=False)
                if not error_df.empty:
                    error_df.to_excel(writer, sheet_name='Error Files', index=False)

                # Get workbook and worksheet objects
                workbook = writer.book

                # Add formatting
                header_format = workbook.add_format({
                    'bold': True,
                    'align': 'center',
                    'valign': 'vcenter',
                    'fg_color': '#D9D9D9',
                    'border': 1
                })

                # Format unique files worksheet
                unique_worksheet = writer.sheets['Unique Files']
                unique_worksheet.autofilter(0, 0, len(unique_df), len(unique_df.columns) - 1)
                unique_worksheet.set_zoom(90)
                for idx, col in enumerate(unique_df.columns):
                    max_length = max(
                        len(str(col)),
                        unique_df[col].astype(str).str.len().max()
                    )
                    unique_worksheet.set_column(idx, idx, min(max_length + 2, 100))
                    unique_worksheet.write(0, idx, str(col), header_format)

                # Format duplicate files worksheet if it exists
                if not duplicate_df.empty:
                    duplicate_worksheet = writer.sheets['Duplicate Files']
                    duplicate_worksheet.autofilter(0, 0, len(duplicate_df), len(duplicate_df.columns) - 1)
                    duplicate_worksheet.set_zoom(90)
                    for idx, col in enumerate(duplicate_df.columns):
                        max_length = max(
                            len(str(col)),
                            duplicate_df[col].astype(str).str.len().max()
                        )
                        duplicate_worksheet.set_column(idx, idx, min(max_length + 2, 100))
                        duplicate_worksheet.write(0, idx, str(col), header_format)

                # Format error files worksheet if it exists
                if not error_df.empty:
                    error_worksheet = writer.sheets['Error Files']
                    error_worksheet.autofilter(0, 0, len(error_df), len(error_df.columns) - 1)
                    error_worksheet.set_zoom(90)
                    for idx, col in enumerate(error_df.columns):
                        max_length = max(
                            len(str(col)),
                            error_df[col].astype(str).str.len().max()
                        )
                        error_worksheet.set_column(idx, idx, min(max_length + 2, 100))
                        error_worksheet.write(0, idx, str(col), header_format)

            self.progress_queue.put((95, "Excel report created successfully"))
            log_message = "Excel report created successfully"
            logging.info(log_message)
            self.update_log_display(log_message)

        except Exception as e:
            error_message = f"Error creating Excel report: {str(e)}"
            logging.error(error_message)
            raise Exception(error_message)

    def start_processing(self):
        """Start the file processing in a separate thread"""
        if not self.input_directories:
            messagebox.showerror("Error", "Please select at least one input directory")
            return
        if not self.output_directory:
            messagebox.showerror("Error", "Please select an output directory")
            return

        self.start_btn.config(state='disabled')
        self.log_display.delete(1.0, tk.END)
        processing_thread = threading.Thread(target=self.process_files)
        processing_thread.start()

    def update_progress(self):
        """Update the progress bar and status label from the queue"""
        try:
            while True:
                progress, status = self.progress_queue.get_nowait()
                self.progress_var.set(progress)
                self.status_label.config(text=status)
                self.update()
        except queue.Empty:
            pass
        finally:
            self.after(100, self.update_progress)


def main():
    """Main entry point of the application"""
    try:
        # Install required packages
        install_required_packages()

        # Create and run the application
        app = VDRCreator()
        app.mainloop()
    except Exception as e:
        print(f"Fatal error: {str(e)}")
        input("Press Enter to exit...")


if __name__ == "__main__":
    main()