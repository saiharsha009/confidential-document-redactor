# Confidential Document Redactor — Microsoft Word Add-in

## Overview
Confidential Document Redactor is a Microsoft Word Add-in designed to automatically identify and redact sensitive information within Word documents. The add-in replaces sensitive data with redaction markers, inserts a confidentiality header, and ensures all changes are tracked using Word’s Track Changes feature for audit and compliance purposes.

---

## Features
- Automatically detects and redacts:
  - Email addresses
  - Phone numbers
  - Social Security Numbers (SSNs)
- Inserts a **CONFIDENTIAL DOCUMENT** header at the top of the document
- Enables **Track Changes** to log all redactions and edits
- Interactive task pane UI for triggering redaction
- Compatible with Microsoft Word Desktop and Web

---

## Tech Stack
- TypeScript  
- Office.js (Microsoft Word API)  
- React  
- HTML / CSS  
- Node.js  

---

## Project Structure
confidential-document-redactor/
├── src/
│   ├── taskpane/          # React task pane UI for the Word Add-in
│   ├── utils/             # Redaction logic and helper functions
│   ├── components/        # Reusable React components
│   └── index.ts           # Application entry point
├── public/                # Static assets
├── manifest.xml           # Office Add-in manifest file
├── package.json           # Project dependencies and scripts
├── tsconfig.json          # TypeScript configuration
├── .gitignore             # Git ignore rules (excludes node_modules)
├── README.md              # Project documentation
└── Results.pdf             # Local execution and result screenshots


---

## Prerequisites
- Node.js (LTS recommended)
- Microsoft Word (Desktop or Web)
- Office Add-in development enabled

---

## Installation
```bash
npm install
