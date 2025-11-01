A Python script that analyzes GCP projects within a specified folder, collecting ownership information and billing data. This is a READ-ONLY script that doesn't modify any cloud resources.
Features

Recursively lists all projects within a folder hierarchy
Retrieves IAM policies to identify project owners
Fetches billing information and last month's cost for each project
Outputs results to an Excel file
Safe, read-only operation - does not modify any cloud resources

Prerequisites

Python 3.6 or later
Google Cloud SDK installed and configured
Required Python packages:
google-cloud-resource-manager
google-cloud-billing
google-api-python-client
openpyxl
requests

Installation

1. Ensure you have the Google Cloud SDK installed and configured
2. Install the required Python packages:
   pip install google-cloud-resource-manager google-cloud-billing google-api-python-client openpyxl requests
3. Set up authentication:
gcloud auth login

The script is configured to use a specific folder ID by default. To run it:
python3 scriptname.py

To modify the folder ID, edit the script and change the following line at the bottom:
folder_id = "364278031796"  # Replace with your folder ID in which you want to search unused projects at line 169

Output
The script generates an Excel file named gcp_project_owners_and_last_month_cost_{folder_id}.xlsx with the following information:

Project ID
Project Owners (users with Owner IAM role)
Last Month's Cost

Permissions
The service account or user running the script needs the following permissions:

resourcemanager.projects.get
resourcemanager.projects.getIamPolicy
resourcemanager.folders.list
billing.accounts.list
billing.resourceCosts.get

API Enablement
Ensure the following APIs are enabled in the project where you're running the script:

Cloud Resource Manager API
Cloud Billing API

This script is designed to be READ-ONLY and does not alter any state of GCP projects or resources. It only performs safe, read-only operations and writes data locally to an Excel file.

