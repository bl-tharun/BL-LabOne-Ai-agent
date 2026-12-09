from fastapi import FastAPI
from app.routes.team_import import router as team_import_router

app = FastAPI(
    title="BL-LabOne API",
    description="Employee, Project, Task and Resource Management System",
    version="1.0.0"
)


@app.get("/")
def home():
    return {
        "message": "Welcome to BL-LabOne API",
        "status": "Running"
    }
    
app.include_router(team_import_router)