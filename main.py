from fastapi import FastAPI, File, UploadFile
from fastapi.responses import FileResponse
from pdf2docx import Converter
import os
import uuid

app = FastAPI()

@app.get("/")
def read_root():
    return {"message": "Hello, World!"}

@app.post("/cleanup")
def cleanup_output():
    """Clean up all files in the output directory"""
    try:
        output_dir = "output"
        if os.path.exists(output_dir):
            import shutil
            shutil.rmtree(output_dir)
            os.makedirs(output_dir)  # Recreate empty directory
            return {"message": "Output directory cleaned successfully"}
        else:
            return {"message": "Output directory does not exist"}
    except Exception as e:
        return {"error": f"Error cleaning output directory: {str(e)}"}

@app.post("/convert")
async def convert_file(from_format: str, to_format: str, file: UploadFile = File(...)):
    if from_format == "pdf" and to_format == "docx":
        try:
            # Create output directory if it doesn't exist
            output_dir = "output"
            if not os.path.exists(output_dir):
                os.makedirs(output_dir)
            
            # Read file content directly into memory
            file_content = await file.read()
            
            # Convert PDF to Word directly from memory
            word_file = os.path.join(output_dir, f"output_{file.filename.split('.')[0]}.docx")
            success = convert_pdf_to_word_from_memory(file_content, word_file)

            if success:
                # Return the converted Word file
                return FileResponse(
                    word_file, 
                    media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document", 
                    filename=f"{file.filename.split('.')[0]}.docx"
                )
            else:
                # Clean up output file on error
                if os.path.exists(word_file):
                    os.remove(word_file)
                return {"error": "Failed to convert PDF to Word"}
        except Exception as e:
            return {"error": f"Error processing file: {str(e)}"}
    else:
        return {"message": f"Conversion from {from_format} to {to_format} is not supported yet."}

def convert_pdf_to_word_from_memory(pdf_content: bytes, docx_path: str):
    try:
        print(f"Converting PDF from memory to {docx_path}")
        
        # Create a temporary file with unique name
        
        # Create temporary file with unique name
        temp_pdf = f"temp_{uuid.uuid4().hex}.pdf"
        
        try:
            # Write PDF content to temporary file
            with open(temp_pdf, "wb") as f:
                f.write(pdf_content)
            
            # Use pdf2docx for conversion
            cv = Converter(temp_pdf)
            cv.convert(docx_path, start=0, end=None)
            cv.close()
            
            print("Conversion completed successfully!")
            return True
            
        finally:
            # Always clean up temporary file
            if os.path.exists(temp_pdf):
                os.remove(temp_pdf)
                print(f"Cleaned up temporary file: {temp_pdf}")
        
    except Exception as e:
        print(f"Error converting PDF: {str(e)}")
        return False

def convert_pdf_to_word(pdf_path: str, docx_path: str):
    try:
        print(f"Converting {pdf_path} to {docx_path}")
        
        # Use pdf2docx for direct conversion
        cv = Converter(pdf_path)
        cv.convert(docx_path, start=0, end=None)
        cv.close()
        
        print("Conversion completed successfully!")
        return True
        
    except Exception as e:
        print(f"Error converting PDF: {str(e)}")
        return False
