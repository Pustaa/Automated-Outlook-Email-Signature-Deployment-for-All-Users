# Automated-Outlook-Email-Signature-Deployment-for-All-Users
Designed and deployed an automated email signature system for all current across the organization. Built four HTML templates and implemented PowerShell automation to assign the correct signature based on the user’s Office attribute in Microsoft 365. The solution supports hybrid AD–Azure environments and deploys signatures to Outlook Desktop

Project Overview

This project automates the deployment of standardized HTML email signatures across **all users in an organization**, including newly onboarded employees. It ensures consistent branding, reduces manual work, and supports both **Outlook Desktop** and **OWA (cloud-stored signatures)**.

The solution is designed for **hybrid environments** integrating **on-premises Active Directory (AD)** with **Azure AD**.

---

Key Features

/ Deploys **four HTML signature templates** to all existing and new users.
/ Automates signature assignment based on Microsoft 365 attributes (e.g., `Office`, `Department`).
/ Supports **Outlook Desktop** via local file deployment and registry settings.
/ OWA automatically uses **cloud-stored signatures** (Monarch), requiring no local configuration.
/ Logging and error handling for safe re-runs and audit purposes.
/ Scalable and easy to update for future signature templates.

---

Technical Stack

/PowerShell – automation scripts for deployment and configuration.
/Microsoft 365 / Azure AD – retrieve user attributes, identity management.
/Hybrid Environment – integration of on-prem AD with Azure AD.
/Outlook Desktop – signature files (`.htm`, `.rtf`, `.txt`) and registry configuration.
/OWA – cloud-stored signatures for browser users.
/HTML/CSS** – design of professional email signatures.

---

--> Solution Workflow

1. Retrieve user attributes

   * First attempts Active Directory lookup (domain-joined machines).
   * Falls back to Microsoft Graph API for hybrid or cloud-only users.

2. Select signature template

   / Based on `Office` or other attributes.
   /Default template used if no match found.

3. Generate signature files

   /Creates `.htm`, `.rtf`, `.txt` in `%APPDATA%\Microsoft\Signatures`.
   /Copies logos to the signature folder if needed.

4. Set default signature for Outlook Desktop

   /Updates registry keys for New and Reply/Forward signatures.

5. Validation & Logging

   /Logs actions and errors for troubleshooting and auditing.

---

Deliverables

/ Four standardized **HTML email signature templates**.
/PowerShell automation script** for deployment.
/ End-to-end **deployment workflow** for existing and new users.
/Technical documentation** with setup instructions and usage guide.
/Fully tested solution for **Outlook Desktop** and **OWA** in a hybrid environment.

---

Skills Demonstrated

/ PowerShell scripting & automation
/ Microsoft 365 & Azure AD administration
/ Hybrid AD + Azure AD identity management
/ Outlook Desktop & OWA signature deployment
/ HTML/CSS email design
/ ITIL-based incident handling
/Troubleshooting and validation

---

Getting Started

1. Clone the repository.
2. Update configuration variables in the script:

   / Template paths
   / Logo path
   /Signature name
   /Optional mapping logic.
3. Run the script in user context (local machine or via logon script / Intune).
4. Verify Outlook Desktop signature and OWA appearance.

---


