# BL-LabOne-Ai-agent
# BL-LabOne – Backend

## 1. Project Overview

BL-LabOne is an internal application designed to manage employee information, organizational structure, project activities, and task tracking across BridgeLabz CoE Labs.

The backend provides REST APIs for the frontend to communicate with the database and perform application operations.

### Technology Stack

| Component | Technology |
|---|---|
| Backend Framework | FastAPI |
| Programming Language | Python 3.12 |
| Database | TiDB Cloud (MySQL compatible) |
| ORM | SQLAlchemy |
| Data Processing | Pandas |
| Excel Processing | OpenPyXL |
| API Documentation | Swagger UI |
| Database Driver | PyMySQL |

---

## 2. Project Structure

```text
BL-LabOne-Ai-agent/
│
├── app/
│   ├── main.py
│   │
│   ├── database/
│   │   └── database.py
│   │
│   ├── routes/
│   │   ├── check.py
│   │   └── team_import.py
│   │
│   ├── services/
│   │   └── team_import_service.py
│   │
│   ├── models/
│   ├── schemas/
│   └── core/
│
├── .env                  # Database configuration (not committed)
├── .gitignore
├── requirements.txt
└── README.md
```

---

## 3. Completed Backend Functionality

### Team Sheet Import API

**Status:** Completed

The Team Sheet Import API allows administrators to upload employee details using Excel or CSV files.

**Endpoint**

| Method | Endpoint |
|---|---|
| POST | `/team-import/upload` |

**Request Type:** `multipart/form-data`

**File Parameter:** `file`

**Supported File Formats:**
- `.xlsx`
- `.csv`

### Expected Excel / CSV Columns

The uploaded file should contain the following column names:

| Column | Description |
|---|---|
| `email` | Employee email address |
| `full_name` | Employee full name |
| `designation` | Employee designation |
| `location` | Employee location |
| `qualification` | Employee qualification |
| `branch` | Employee branch |
| `total_exp_months` | Total experience in months |
| `joined_on` | Employee joining date |

### Backend Processing

The API performs the following operations:

1. Accepts Excel and CSV file uploads.
2. Validates the uploaded file and file extension.
3. Checks mandatory fields and missing values.
4. Validates employee details.
5. Maps designation names to their corresponding designation codes.
6. Maps location names to location IDs.
7. Retrieves the associated CoE Lab ID and base code using the location mapping.
8. Processes valid employee records for database insertion.
9. Identifies invalid and rejected records.
10. Continues processing other valid records when individual rows contain errors.

---

## 4. Frontend Integration – Team Sheet Import

The frontend team can integrate the API using the following details.

### API Configuration

| Property | Value |
|---|---|
| HTTP Method | POST |
| API Endpoint | `/team-import/upload` |
| Local Base URL | `http://127.0.0.1:8000` |
| Content Type | `multipart/form-data` |
| Request Parameter | `file` |

**Complete Local API URL:**

```text
http://127.0.0.1:8000/team-import/upload
```

### Frontend Responsibilities

The frontend should:

1. Provide an option to select an Excel or CSV file.
2. Validate the selected file extension before uploading.
3. Send the selected file to the backend using `FormData`.
4. Display the upload and processing status.
5. Display the API response after processing.
6. Show successful, invalid, and rejected record details based on the actual API response.
7. Allow the user to correct invalid records and upload the updated file again.

### JavaScript Integration Example

```javascript
const formData = new FormData();

formData.append("file", selectedFile);

const response = await fetch(
    "http://127.0.0.1:8000/team-import/upload",
    {
        method: "POST",
        body: formData
    }
);

const result = await response.json();

console.log(result);
```

**Important:**
- Do not manually set the `Content-Type` header when using `FormData`. The browser automatically adds the required multipart boundary.
- `selectedFile` should contain the file selected by the user.
- The frontend should use the actual response structure returned by the backend API.
- The local API URL must be replaced with the deployed backend URL when the application is deployed.

### API Testing

The API can be tested independently using Swagger UI.

```text
http://127.0.0.1:8000/docs
```

Open the Team Import section, select the upload endpoint, choose an Excel or CSV file, and execute the request.

---

## 5. Database Configuration

The application uses TiDB Cloud as its database.

Database connection details are maintained in the root `.env` file.

### Environment Variables

Create a `.env` file in the project root:

```env
TIDB_HOST=
TIDB_PORT=4000
TIDB_USER=
TIDB_PASSWORD=
TIDB_DATABASE=labone_db
```

**Important:**
- Keep database credentials inside `.env`.
- Never commit `.env` to GitHub.
- The `.gitignore` file excludes environment files and virtual environments.

---

## 6. Local Development Setup

### Prerequisites

- Python 3.12
- Git
- VS Code
- TiDB Cloud database access

### Step 1: Clone the Repository

```cmd
git clone https://github.com/bl-tharun/BL-LabOne-Ai-agent
```

### Step 2: Navigate to the Project

```cmd
cd BL-LabOne-Ai-agent
```

### Step 3: Create a Virtual Environment

```cmd
python -m venv env
```

### Step 4: Activate the Virtual Environment

```cmd
env\Scripts\activate
```

### Step 5: Install Dependencies

```cmd
python -m pip install -r requirements.txt
```

### Step 6: Configure Environment Variables

Create the `.env` file in the project root and provide the required TiDB Cloud connection details.

### Step 7: Test Database Connection

```cmd
python -m app.test_db
```

### Step 8: Start the FastAPI Server

```cmd
python -m uvicorn app.main:app --reload
```

### Step 9: Open API Documentation

```text
http://127.0.0.1:800