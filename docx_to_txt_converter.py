import os
from docx import Document

# --- CONFIGURATION ---
# Path to the Word files
SOURCE_FOLDER = r"{absolute path of your .docx source folder}"

# Path where the text files should be saved
DESTINATION_FOLDER = r"{absolute path of your destination folder}"

def extract_headers(doc):
    """
    Extracts text from all headers in the document.
    Word documents can have multiple sections with different headers.
    """
    header_texts = []
    for section in doc.sections:
        header = section.header
        for paragraph in header.paragraphs:
            # Only add text if it is not empty
            if paragraph.text.strip():
                header_texts.append(paragraph.text)
    
    # Remove duplicates in case the same header is used in multiple sections
    return list(set(header_texts))


def convert_docx_to_txt(source, destination):
    # Ensure the destination folder exists
    if not os.path.exists(destination):
        os.makedirs(destination)
        print(f"📁 Destination folder created: {destination}")

    # Iterate through all files in the source folder
    files = os.listdir(source)
    docx_files = [f for f in files if f.lower().endswith('.docx')]

    if not docx_files:
        print("⚠️ No .docx files found in the source folder.")
        return

    print(f"🚀 Starting conversion of {len(docx_files)} files...")

    for filename in docx_files:
        try:
            docx_path = os.path.join(source, filename)
            
            # Load Word document
            doc = Document(docx_path)

            # NEW: Extract header texts
            headers = extract_headers(doc)
            
            # Extract text from all paragraphs and combine
            body_text = []
            for paragraph in doc.paragraphs:
                body_text.append(paragraph.text)
            
            # NEW: Place headers at the beginning of the content, separated by empty lines
            # We add the headers prominently before the actual content begins.
            if headers:
                header_content = "\n--- HEADER START ---\n" + "\n".join(headers) + "\n--- HEADER END ---\n\n"
            else:
                header_content = ""

            text_content = header_content + '\n'.join(body_text)

            # Create name for the new text file (replace .docx extension with .txt)
            txt_filename = os.path.splitext(filename)[0] + ".txt"
            txt_path = os.path.join(destination, txt_filename)

            # Write text file (UTF-8 is important for special characters/umlauts)
            with open(txt_path, 'w', encoding='utf-8') as f:
                f.write(text_content)
            
            print(f"✅ Converted: {filename} -> {txt_filename}")

        except Exception as e:
            print(f"❌ Error with file '{filename}': {e}")

    print("\n🎉 All files processed.")

if __name__ == "__main__":
    # Check if the source folder actually exists
    if os.path.exists(SOURCE_FOLDER):
        convert_docx_to_txt(SOURCE_FOLDER, DESTINATION_FOLDER)
    else:
        print(f"❌ Source folder not found: {SOURCE_FOLDER}")
