import os
import shutil
from pathlib import Path
import comtypes.client
from PyPDF2 import PdfReader, PdfWriter
from google.cloud import translate_v3 as translate
from google.cloud import storage

# ======= 🔧 SET THESE =======
PROJECT_ID = "" #Your google project id
BUCKET_NAME = "" #Your google bucket
SOURCE_ROOT = r"" #Local source folder
DEST_ROOT = r"" #Local Destinantion folder
LOCATION = "" #Match this to
SOURCE_LANG = "" #source language in the form 'en'
TARGET_LANG = "" #dest language in the form 'en' 
CREDENTIALS_PATH = r"" #Path to google credentials in json format
LOG_FILE = str(Path(DEST_ROOT) / "translation_errors.log")
# ============================

os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = CREDENTIALS_PATH

storage_client = storage.Client()
translate_client = translate.TranslationServiceClient()
bucket = storage_client.bucket(BUCKET_NAME)

# Keep track of errors here
error_log = []


def log_error(msg):
    print(msg)
    error_log.append(msg)


def convert_word_to_pdf(input_path, output_path):
    word = comtypes.client.CreateObject('Word.Application')
    word.Visible = False
    try:
        doc = word.Documents.Open(input_path)
        doc.SaveAs(output_path, FileFormat=17)  # 17 = wdFormatPDF
        doc.Close()
    except Exception as e:
        raise e
    finally:
        word.Quit()


def convert_excel_to_pdf(input_path, output_path):
    try:
        excel = comtypes.client.CreateObject('Excel.Application')
        excel.DisplayAlerts = False
        excel.Visible = False
        wb = excel.Workbooks.Open(input_path, ReadOnly=True)
        wb.ExportAsFixedFormat(0, output_path)  # 0 = PDF
        wb.Close(False)
    except Exception as e:
        raise e
    finally:
        excel.Quit()



def split_pdf(input_pdf_path, output_folder, max_pages=20):
    reader = PdfReader(input_pdf_path)
    total_pages = len(reader.pages)
    split_files = []

    for start in range(0, total_pages, max_pages):
        writer = PdfWriter()
        end = min(start + max_pages, total_pages)
        for page_num in range(start, end):
            writer.add_page(reader.pages[page_num])

        split_pdf_path = output_folder / f"{input_pdf_path.stem}_part{start // max_pages + 1}.pdf"
        with open(split_pdf_path, "wb") as f:
            writer.write(f)
        split_files.append(split_pdf_path)

    return split_files


def upload_to_gcs(local_path, gcs_path):
    blob = bucket.blob(gcs_path)
    blob.upload_from_filename(local_path)
    print(f"Uploaded {local_path} to gs://{BUCKET_NAME}/{gcs_path}")


def translate_document(gcs_input_path, gcs_output_prefix):
    parent = f"projects/{PROJECT_ID}/locations/{LOCATION}"

    document_input_config = {
        "gcs_source": {"input_uri": f"gs://{BUCKET_NAME}/{gcs_input_path}"},
        "mime_type": "application/pdf",
    }

    document_output_config = {
        "gcs_destination": {"output_uri_prefix": f"gs://{BUCKET_NAME}/{gcs_output_prefix}"}
    }

    request = {
        "parent": parent,
        "source_language_code": SOURCE_LANG,
        "target_language_code": TARGET_LANG,
        "document_input_config": document_input_config,
        "document_output_config": document_output_config,
    }

    print(f"Translating document gs://{BUCKET_NAME}/{gcs_input_path} ...")
    response = translate_client.translate_document(request=request)
    print("Translation completed.")


def download_translated_files(gcs_output_prefix, local_output_dir):
    blobs = list(bucket.list_blobs(prefix=gcs_output_prefix))
    if not blobs:
        raise RuntimeError(f"No output files found for prefix {gcs_output_prefix}")

    os.makedirs(local_output_dir, exist_ok=True)

    for blob in blobs:
        local_path = os.path.join(local_output_dir, os.path.basename(blob.name))
        blob.download_to_filename(local_path)
        print(f"Downloaded translated file to: {local_path}")


def process_file(file_path, relative_path):
    file_ext = file_path.suffix.lower()
    pdf_name = file_path.stem + ".pdf"

    dest_pdf_dir = Path(DEST_ROOT) / relative_path.parent
    dest_pdf_dir.mkdir(parents=True, exist_ok=True)
    pdf_local_path = dest_pdf_dir / pdf_name

    # Convert file to PDF
    try:
        if file_ext == ".docx":
            convert_word_to_pdf(str(file_path), str(pdf_local_path))
        elif file_ext == ".xlsx":
            convert_excel_to_pdf(str(file_path), str(pdf_local_path))
        else:
            log_error(f"Unsupported file type skipped: {file_path}")
            return
    except Exception as e:
        log_error(f"Skipping file due to error during conversion: {file_path}\nError: {e}")
        return

    # Split PDF into chunks of <= 20 pages
    split_folder = dest_pdf_dir / f"{file_path.stem}_split"
    split_folder.mkdir(exist_ok=True)

    try:
        pdf_chunks = split_pdf(pdf_local_path, split_folder, max_pages=20)
    except Exception as e:
        log_error(f"Failed to split PDF {pdf_local_path}. Skipping file.\nError: {e}")
        shutil.rmtree(split_folder, ignore_errors=True)
        return

    # Process each chunk: upload, translate, download
    for chunk_path in pdf_chunks:
        chunk_gcs_path = f"input/{relative_path.parent}/{chunk_path.name}".replace("\\", "/")
        try:
            upload_to_gcs(str(chunk_path), chunk_gcs_path)
            output_prefix = f"output/{relative_path.parent}/{chunk_path.stem}/"
            translate_document(chunk_gcs_path, output_prefix)
            download_translated_files(output_prefix, str(dest_pdf_dir))
        except Exception as e:
            log_error(f"Error processing chunk {chunk_path}. Skipping this chunk.\nError: {e}")
            continue

    # Clean up split folder after processing
    shutil.rmtree(split_folder, ignore_errors=True)


def main():
    for root, dirs, files in os.walk(SOURCE_ROOT):
        for file in files:
            if file.endswith((".docx", ".xlsx")):
                full_path = Path(root) / file
                relative_path = full_path.relative_to(SOURCE_ROOT)
                print(f"Processing {full_path} ...")
                process_file(full_path, relative_path)

    # After processing all files, save the error log
    if error_log:
        with open(LOG_FILE, "w", encoding="utf-8") as f:
            f.write("\n".join(error_log))
        print(f"\nFinished with errors. See log file at: {LOG_FILE}")
    else:
        print("\nAll files processed successfully without errors.")


if __name__ == "__main__":
    main()
