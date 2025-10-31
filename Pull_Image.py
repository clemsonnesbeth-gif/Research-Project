import os
import re
import tempfile
from PIL import Image
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage

from pydrive2.auth import GoogleAuth
from pydrive2.drive import GoogleDrive

import os
print("Current working directory:", os.getcwd())


# — CONFIGURATION —
# Insert your two folder URLs or folder IDs
FOLDER_URL_A = "https://drive.google.com/drive/folders/13WVRHBqGVV65eW-u-TNSjriVb2KAgiwB?usp=drive_link"  # Folder A link or ID
FOLDER_URL_B = "https://drive.google.com/drive/folders/1wZ3JV35FybJt3IfxfZQN7UOq8AE-spAk?usp=drive_link"  # Folder B link or ID

# Number of parts of the filename (split by underscore) to match
X = 2

# Where to save the temporary downloads and the final Excel
OUTPUT_DOWNLOAD_DIR = tempfile.mkdtemp(prefix="gdrive_images_")
OUTPUT_EXCEL_PATH = os.path.join(os.getcwd(), "matched_images.xlsx")

# — FUNCTIONS —

def extract_folder_id(url_or_id):
    """Extracts a Google Drive folder ID from a share URL or returns if it is already an ID."""
    # typical folder URL: https://drive.google.com/drive/folders/0BxxxYYYzzz
    m = re.search(r'/folders/([a-zA-Z0-9_-]+)', url_or_id)
    if m:
        return m.group(1)
    # maybe just ID given
    return url_or_id

def download_all_images_in_folder(drive, folder_id, target_dir):
    """Downloads all image files (jpg/png/jpeg) in the given Drive folder ID into target_dir.
    Returns dict: base_name -> local_filepath."""
    files = drive.ListFile({'q': f"'{folder_id}' in parents and trashed=false"}).GetList()
    result = {}
    for f in files:
        title = f['title']
        # check for image extension
        if title.lower().endswith(('.jpg', '.jpeg', '.png')):
            local_path = os.path.join(target_dir, title)
            print(f"Downloading {title} …")
            f.GetContentFile(local_path)
            base_name = "_".join(title.split("_")[:X])
            result[base_name] = local_path
    return result

# — MAIN SCRIPT —

def main():
    # Authenticate
    gauth = GoogleAuth()
    gauth.LocalWebserverAuth()  # opens a browser for OAuth
    drive = GoogleDrive(gauth)

    folder_id_A = extract_folder_id(FOLDER_URL_A)
    folder_id_B = extract_folder_id(FOLDER_URL_B)

    print("Downloading images from Folder A …")
    imagesA = download_all_images_in_folder(drive, folder_id_A, OUTPUT_DOWNLOAD_DIR)
    print("Downloading images from Folder B …")
    imagesB = download_all_images_in_folder(drive, folder_id_B, OUTPUT_DOWNLOAD_DIR)

    # Create Excel workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Paired Images"

    row = 1
    for base_name, pathA in imagesA.items():
        if base_name in imagesB:
            pathB = imagesB[base_name]

            imgA = XLImage(pathA)
            imgB = XLImage(pathB)
            # optional: resize
            imgA.width, imgA.height = 150, 150
            imgB.width, imgB.height = 150, 150

            cellA = f"A{row}"
            cellB = f"C{row}"
            ws.add_image(imgA, cellA)
            ws.add_image(imgB, cellB)

            ws[f"A{row+8}"] = base_name  # put the name a few rows down
            row += 10

    print(f"Saving Excel file to {OUTPUT_EXCEL_PATH}")
    wb.save(OUTPUT_EXCEL_PATH)
    print("Done.")

if __name__ == "__main__":
    main()
