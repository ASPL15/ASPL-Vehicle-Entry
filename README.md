# ASPL Vehicle Entry 🚛

A mobile-friendly vehicle entry management application designed to streamline truck and vehicle documentation at the security gate.

ASPL Vehicle Entry allows security personnel to record incoming vehicle details, capture photographs of trucks, upload challans or invoices, record videos, and submit driver information through a simple, guided interface.

## ✨ Features

### 1. Vehicle Entry Management
- Enter truck registration numbers.
- Automatically record receiving date and time.
- Track entry completion through a progress indicator.
- Generate a unique entry reference after successful submission.

### 2. Vehicle Photo Capture
Capture photographs of all five sides of a vehicle:
- Front
- Back
- Top
- Left
- Right

Additional capabilities:
- Live camera integration.
- Switch between front and rear cameras.
- Preview and retake photographs.
- Automatic image optimization and compression.
- Side-wise photo completion tracking.

### 3. Challan / Invoice Upload
- Capture challan or invoice photographs.
- Upload existing documents.
- Supports JPEG, WebP, and PDF files.
- Preview attached documents where supported.

### 4. Video Recording and Upload
- Record videos directly using a mobile device.
- Upload existing video files.
- Remove and replace uploaded videos.

### 5. Driver Information
Capture important driver details:
- Driver Name
- Driving License / Aadhar Number

### 6. Vehicle Description
Add additional information, including:
- Material details
- Quantity
- Remarks
- Other relevant information

### 7. Authentication and Access Control
- Microsoft Entra ID authentication.
- Company account sign-in.
- Optional access-code authentication for testing.
- User identification and sign-out functionality.

### 8. Backend Integration
- REST API integration.
- Secure authenticated API requests.
- File upload with progress tracking.
- Automatic retry for temporary network failures.
- Entry finalization after document uploads.

### 9. Mobile-Friendly Interface
- Responsive mobile-first design.
- Camera integration for mobile devices.
- Easy-to-use guided workflow.
- Option to add the application to a mobile device's home screen.

---

## 🛠️ Technology Stack

| Technology | Purpose |
|---|---|
| HTML5 | Application structure |
| CSS3 | Styling and responsive UI |
| JavaScript | Application functionality |
| Microsoft Authentication Library (MSAL) | Microsoft authentication |
| Microsoft Entra ID | Identity and access management |
| REST API | Backend communication |
| GitHub Pages | Frontend hosting |
| OneDrive | Intended document storage integration |

## 📂 Project Structure

```text
ASPL-Vehicle-Entry/
│
├── index.html
│   └── Main application interface
│
├── app.js
│   └── Application logic and API integration
│
├── config.js
│   └── Application configuration
│
├── vendor/
│   └── msal-browser.min.js
│
├── .nojekyll
│   └── GitHub Pages configuration
│
├── DEPLOY.txt
│   └── Deployment instructions
│
└── README.md
    └── Project documentation
```

**Note:** The backend is maintained separately from the frontend and must be running for entry submission and file uploads to work.

## ⚙️ Configuration

Before deploying, open `config.js` and update the following configuration values:

```javascript
window.APP_CONFIG = {
  API_BASE_URL: 'https://YOUR-BACKEND-URL',
  CLIENT_ID: 'YOUR-SIGN-IN-APP-CLIENT-ID',
  TENANT_ID: 'YOUR-TENANT-ID',
  ACCESS_CODE: '',
  REQUIRED_SLOTS: ['front', 'back', 'top', 'left', 'right']
};
```

### Configuration Parameters

| Parameter | Description |
|---|---|
| API_BASE_URL | Backend API URL |
| CLIENT_ID | Microsoft Entra application client ID |
| TENANT_ID | Microsoft Entra directory tenant ID |
| ACCESS_CODE | Optional access code for testing mode |
| REQUIRED_SLOTS | Documents and photographs required before submission |

The default configuration requires all five vehicle photographs. Additional requirements can be configured using `REQUIRED_SLOTS`.

## 🚀 Deployment

The frontend can be deployed using GitHub Pages without any build process.

### Step 1: Prepare the Repository
1. Create a new GitHub repository.
2. Upload all frontend files and folders.
3. Include the `vendor` folder.
4. Include the `.nojekyll` file.
5. Ensure `config.js` contains the correct configuration.

### Step 2: Enable GitHub Pages

1. Open your GitHub repository.
2. Navigate to **Settings → Pages**.
3. Under Build and deployment, select **Deploy from a branch**.
4. Select the `main` branch.
5. Select `/ (root)` as the deployment folder.
6. Click Save.

Your application will be available at:

```text
https://YOUR-ORG.github.io/YOUR-REPOSITORY/
```

### Step 3: Configure Microsoft Entra ID

In your Microsoft Entra application registration:

1. Open Authentication settings.
2. Add a platform configuration for **Single-page application**.
3. Add your GitHub Pages URL as the redirect URI.
4. Ensure the redirect URI includes the trailing slash.

Example:

```text
https://YOUR-ORG.github.io/YOUR-REPOSITORY/
```

### Step 4: Configure Backend CORS

Configure the backend's `ALLOWED_ORIGINS` environment variable with your GitHub Pages origin.

Example:

```text
ALLOWED_ORIGINS=https://YOUR-ORG.github.io
```

### Step 5: Start the Backend

Deploy and run the separate ASPL backend application (`aspl-backend.zip`).

Update `API_BASE_URL` in `config.js` to point to the running backend.

**Important:** GitHub Pages hosts only the frontend. The backend must be deployed separately for authentication checks, entry creation, document uploads, and final submission.

## 📱 Mobile Installation

The application can be accessed through a mobile browser.

For convenient access:

1. Open the deployed GitHub Pages URL on the guard's mobile phone.
2. Sign in using the configured authentication method.
3. Open the browser menu.
4. Select **Add to Home Screen**.

The application can then be accessed directly from the phone's home screen.

## 🔒 Security Considerations

- Use Microsoft Entra authentication for production deployment.
- Keep backend API authorization enabled.
- Configure CORS to allow only trusted frontend origins.
- Do not store confidential credentials or backend secrets in frontend JavaScript files.
- Use HTTPS for frontend and backend communication.
- Restrict access to sensitive driver information and uploaded documents.
- Ensure backend storage permissions are configured appropriately.

## 📋 Application Workflow

1. Security personnel sign in.
2. Upload or capture the challan/invoice.
3. Enter the truck registration number.
4. Receiving date and time are recorded automatically.
5. Capture photographs of all five vehicle sides.
6. Record or upload a vehicle video.
7. Enter driver information.
8. Add vehicle/material descriptions.
9. Review the side-wise completion checklist.
10. Submit the entry using **Save Entry**.
11. Receive a successful submission confirmation and entry reference.

## 🎯 Project Objective

The primary objective of ASPL Vehicle Entry is to digitize and simplify the vehicle entry process at the security gate.

The application replaces manual documentation with a structured digital workflow, helping improve documentation, vehicle identification, entry tracking, and operational efficiency.

---

## 👨‍💻 Development & Maintenance

**Project:** ASPL Vehicle Entry  
**Platform:** Web Application  
**Hosting:** GitHub Pages  
**Authentication:** Microsoft Entra ID  
**Architecture:** JavaScript Frontend + Separate REST API Backend

---

*Developed for streamlined and efficient vehicle entry management at ASPL.*
