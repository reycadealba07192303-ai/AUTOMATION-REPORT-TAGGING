from fastapi import FastAPI, UploadFile, File  # type: ignore
from fastapi.middleware.cors import CORSMiddleware  # type: ignore
from fastapi.responses import Response  # type: ignore
import uvicorn  # type: ignore
from automation_engine import run_automation  # type: ignore
import traceback

app = FastAPI(title="Excel Tagging Automation Backend")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/")
def read_root():
    return {"status": "ok", "message": "Backend is running!"}

@app.post("/api/process")
async def process_report(file: UploadFile = File(...)):
    try:
        content = await file.read()
        
        # Run the heavy pandas logic
        zip_bytes = run_automation(content)
        
        # Return the resulting zip file containing all three outputs
        return Response(
            content=zip_bytes,
            media_type="application/zip",
            headers={
                "Content-Disposition": f"attachment; filename=Processed_Reports.zip"
            }
        )
    except Exception as e:
        error_msg = traceback.format_exc()
        return {"error": str(e), "traceback": error_msg}

if __name__ == "__main__":
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
