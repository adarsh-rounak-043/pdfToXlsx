import pdfplumber
import pandas as pd
import os
import multiprocessing
from concurrent.futures import ProcessPoolExecutor, as_completed
from tqdm import tqdm  # Import the progress bar library

# --- CONFIGURATION ---
INPUT_FOLDER = r'data'    # Root folder containing your PDFs
OUTPUT_FOLDER = r'output' # Root folder where Excel files will be mirrored
# ---------------------

def process_single_pdf(file_info):
    """
    Worker function to process a single PDF file.
    """
    pdf_path, input_root, output_root = file_info
    
    try:
        # 1. Calculate the mirror path
        relative_path = os.path.relpath(pdf_path, input_root)
        output_subpath = os.path.splitext(relative_path)[0] + '.xlsx'
        final_output_path = os.path.join(output_root, output_subpath)
        
        # Ensure the sub-directory exists
        os.makedirs(os.path.dirname(final_output_path), exist_ok=True)

        # 2. Extract Data
        all_rows = []
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                table = page.extract_table()
                if table:
                    # Clean data: Remove empty rows
                    cleaned_table = [row for row in table if any(row)]
                    all_rows.extend(cleaned_table)

        # 3. Save to Excel
        if all_rows:
            headers = all_rows[0]
            df = pd.DataFrame(all_rows[1:], columns=headers)

            # CLEANING: Remove repeated header rows
            if not df.empty and len(df.columns) > 0:
                df = df[df[df.columns[0]] != headers[0]]

            df.to_excel(final_output_path, index=False, engine='openpyxl')
            return {"status": "success", "file": relative_path}
        else:
            return {"status": "no_table", "file": relative_path}

    except Exception as e:
        return {"status": "error", "file": relative_path, "msg": str(e)}

def main():
    # 1. Collect all PDF files first
    pdf_files_to_process = []
    print(f"Scanning '{INPUT_FOLDER}' for PDFs...")
    
    for root, dirs, files in os.walk(INPUT_FOLDER):
        for filename in files:
            if filename.lower().endswith('.pdf'):
                full_path = os.path.join(root, filename)
                pdf_files_to_process.append((full_path, INPUT_FOLDER, OUTPUT_FOLDER))

    total_files = len(pdf_files_to_process)
    if total_files == 0:
        print("No PDF files found.")
        return

    # 2. Setup Multiprocessing
    num_cores = multiprocessing.cpu_count() - 1
    print(f"Found {total_files} files. Processing on {num_cores} cores with mirrored structure.\n")

    # We store results here to print errors at the end
    errors = []
    
    # 3. Execute with Progress Bar
    with ProcessPoolExecutor(max_workers=num_cores) as executor:
        # Submit all tasks
        futures = [executor.submit(process_single_pdf, item) for item in pdf_files_to_process]
        
        # Wrap futures in tqdm for the progress bar
        # as_completed yields futures as they finish, ensuring the bar updates smoothly
        for future in tqdm(as_completed(futures), total=total_files, unit="file"):
            result = future.result()
            
            # If there was an error, store it to report later
            if result['status'] == 'error':
                errors.append(f"❌ {result['file']}: {result['msg']}")

    # 4. Final Report
    print("\n" + "="*30)
    print("BATCH PROCESSING COMPLETE")
    print("="*30)
    
    if errors:
        print(f"\nEncountered {len(errors)} errors:")
        for err in errors:
            print(err)
    else:
        print("✔ All files processed successfully.")

if __name__ == '__main__':
    # Required for Windows multiprocessing
    multiprocessing.freeze_support() 
    main()