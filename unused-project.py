"""
This script is designed to be READ-ONLY and does not alter any state of GCP projects or resources.
It performs the following safe, read-only operations:
1. Lists projects and folders
2. Retrieves IAM policies
3. Fetches billing information and last month's cost
The script only writes data locally to an Excel file and does not modify any cloud resources.
"""

import warnings
import urllib3
import requests
from urllib3.exceptions import InsecureRequestWarning

# Suppress specific warnings
warnings.filterwarnings("ignore", "Your application has authenticated using end user credentials")
urllib3.disable_warnings(InsecureRequestWarning)
requests.packages.urllib3.disable_warnings(InsecureRequestWarning)

import subprocess
import json
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from google.cloud import resourcemanager_v3
from google.cloud import billing_v1
from googleapiclient import discovery
from openpyxl import Workbook
from openpyxl.styles import Font
import logging
from datetime import datetime, timedelta

# Configure logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

# Suppress oauth2client warnings
logging.getLogger('oauth2client').setLevel(logging.ERROR)

def get_access_token():
    try:
        result = subprocess.run(['gcloud', 'auth', 'print-access-token'], capture_output=True, text=True, check=True)
        return result.stdout.strip()
    except subprocess.CalledProcessError as e:
        logging.error(f"Error getting access token: {e}")
        raise

def get_credentials():
    access_token = get_access_token()
    return Credentials(access_token)

def get_projects_recursive(folder_id):
    credentials = get_credentials()
    folders_client = resourcemanager_v3.FoldersClient(credentials=credentials)
    projects_client = resourcemanager_v3.ProjectsClient(credentials=credentials)
    projects = []

    def traverse_folder(folder_id):
        folder_filter = f"parent.type:folder parent.id:{folder_id}"
        request = resourcemanager_v3.SearchProjectsRequest(query=folder_filter)
        for project in projects_client.search_projects(request=request):
            projects.append(project.project_id)

        subfolder_request = resourcemanager_v3.ListFoldersRequest(parent=f"folders/{folder_id}")
        for folder in folders_client.list_folders(request=subfolder_request):
            traverse_folder(folder.name.split('/')[-1])

    traverse_folder(folder_id)
    return projects

def get_project_owners(project_id):
    credentials = get_credentials()
    service = discovery.build('cloudresourcemanager', 'v1', credentials=credentials)
    try:
        policy = service.projects().getIamPolicy(resource=project_id, body={}).execute()
        owners = [member for binding in policy['bindings'] 
                  if binding['role'] == 'roles/owner' 
                  for member in binding['members']]
        return ', '.join(owners)
    except Exception as e:
        logging.error(f"Error getting IAM policy for project {project_id}: {e}")
        return "Error retrieving owners"

def get_project_cost_last_month(project_id):
    try:
        # Get the billing account for the project
        url = f"https://cloudbilling.googleapis.com/v1/projects/{project_id}/billingInfo"
        headers = {"Authorization": f"Bearer {get_access_token()}"}
        response = requests.get(url, headers=headers)
        response.raise_for_status()
        billing_info = response.json()
        
        if not billing_info.get('billingEnabled'):
            return "Billing not enabled"
        
        billing_account = billing_info['billingAccountName'].split('/')[-1]  # Extract the billing account ID
        
        # Calculate the date range for last month
        today = datetime.now()
        first_of_this_month = today.replace(day=1)
        last_of_last_month = first_of_this_month - timedelta(days=1)
        first_of_last_month = last_of_last_month.replace(day=1)
        
        # Construct the API URL for cost details
        url = f"https://cloudbilling.googleapis.com/v1beta/billingAccounts/{billing_account}/reports:generateDetailedCostReport"
        data = {
            "projectIds": [project_id],
            "dateRange": {
                "startDate": {
                    "year": first_of_last_month.year,
                    "month": first_of_last_month.month,
                    "day": first_of_last_month.day
                },
                "endDate": {
                    "year": last_of_last_month.year,
                    "month": last_of_last_month.month,
                    "day": last_of_last_month.day
                }
            }
        }
        
        response = requests.post(url, headers=headers, json=data)
        response.raise_for_status()
        cost_data = response.json()
        
        if 'rows' in cost_data:
            total_cost = sum(float(row['cost']['amount']) for row in cost_data['rows'])
            currency = cost_data['rows'][0]['cost']['currency'] if cost_data['rows'] else 'USD'
            return f"{total_cost:.2f} {currency}"
        else:
            return "$0.00 USD"
    except Exception as e:
        logging.error(f"Error getting cost for project {project_id}: {e}")
        return "Error retrieving cost"

def create_excel(project_data, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "Project Owners and Last Month Cost"

    headers = ["Project ID", "Owners", "Last Month Cost"]
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)

    for row, (project_id, owners, cost) in enumerate(project_data, start=2):
        ws.cell(row=row, column=1, value=project_id)
        ws.cell(row=row, column=2, value=owners)
        ws.cell(row=row, column=3, value=cost)

    wb.save(output_file)

def main(folder_id):
    logging.info(f"Starting script for folder {folder_id}")
    
    projects = get_projects_recursive(folder_id)
    logging.info(f"Found {len(projects)} projects")

    project_data = []
    for project_id in projects:
        owners = get_project_owners(project_id)
        cost = get_project_cost_last_month(project_id)
        project_data.append((project_id, owners, cost))
        logging.info(f"Processed project {project_id}")

    output_file = f"gcp_project_owners_and_last_month_cost_{folder_id}.xlsx"
    create_excel(project_data, output_file)
    logging.info(f"Excel file '{output_file}' has been created with {len(project_data)} projects.")

if __name__ == "__main__":
    folder_id = "xxxxxxx"  # Replace with your folder ID
    main(folder_id)